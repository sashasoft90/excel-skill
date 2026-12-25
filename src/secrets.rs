//! Keeps saved passwords and tokens out of the snapshot.
//!
//! A snapshot is committed and pushed, so when in doubt a value is hidden. Connection
//! strings are read setting by setting and only settings known to be harmless keep their
//! value. Free text and addresses are searched for names that announce a secret, and for
//! strings that look like a key.

use std::ops::Range;
use std::sync::LazyLock;

use regex::{Captures, Regex};

use crate::xml::decode_escapes;

/// Stands for a password or token that is saved in the workbook.
pub const SAVED: &str = "<saved, not shown>";
/// Stands for a value that may or may not be one.
pub const HIDDEN: &str = "<not shown>";

const SECRET_WORDS: &str = "password|passwd|passw[oö]rt|kennwort|passphrase|pwd|psw|secret|token|api[-_ ]?key|\
    access[-_ ]?key|account[-_ ]?key|shared[-_ ]?access|shared[-_ ]?key|private[-_ ]?key|\
    subscription[-_ ]?key|client[-_ ]?key|signature|credential|authorization|bearer|jwt|contrase[nñ]a|mot[ _]de[ _]passe|wachtwoord|has[lł]o|senha|parola";

static SECRET_NAME: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(&format!("(?i){SECRET_WORDS}")).expect("valid secret name regex"));
/// A name that announces a secret. Up to two words, or a remark, may stand between it and the
/// sign, as in `@password nvarchar(50) = 'x'` and `Password (old): x`.
static ANNOUNCED: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(&format!(
        r#"(?ix)(?:{}|\b(?:pass|pw|pin)\b)[\w.\-]*[\\"'\]]*
           (?:
             (?:\s*\([^()\r\n]{{0,40}}\)|\s+\w+(?:\([^()\r\n]{{0,20}}\))?|\s*/\*[^*]*\*/){{0,2}}
             \s*(?P<sign>=>|:=|<>|!=|=|:|%3D|%3A)
             |\s+(?P<word>BY|LIKE|IN|AS)\b
           )?\s*"#,
        SECRET_WORDS.replace(' ', r"\ ")
    ))
    .expect("valid announced secret regex")
});
/// `<Password>x`
static ELEMENT: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(&format!(
        r"(?i)(?P<tag><[^/<>][^<>]*(?:{SECRET_WORDS})[^<>]*>|<(?:{SECRET_WORDS})[^<>]*>)(?P<value>[^<]+)"
    ))
    .expect("valid element regex")
});
static BEARER: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(r"(?i)\b(bearer|basic)\s+[A-Za-z0-9+/=._~\-]{8,}").expect("valid bearer regex")
});
/// Functions that take a password as one of several literals.
static POSITIONAL: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"(?i)openrowset|opendatasource").expect("valid positional regex"));
/// Statements after which nothing is certain not to be the password.
static UP_TO_PASSWORD: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(
        r"(?is)(?P<start>identified\s+by|passphrase|sp_addlinkedsrvlogin|sp_setapprole|sp_addlogin|sp_password)(?P<rest>.+)",
    )
    .expect("valid statement regex")
});
static STRING_LITERAL: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(r#"'(?:[^']|'')*(?:'|$)|"(?:[^"]|"")*(?:"|$)"#).expect("valid literal regex")
});
/// `scheme://user:password@`. A password may hold any character, and then the address is no
/// longer valid but still saved.
static USER_INFO: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(
        r#"(?P<scheme>[A-Za-z][A-Za-z0-9+.\-]*:[/\\]{2})(?P<user>[^\s/\\?#"'<>:@]*)(?::(?P<password>[^"'<>\r\n]*))?@"#,
    )
    .expect("valid user info regex")
});
/// The start of `host:8080/path@x`, where no password is.
static PORT: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"^\d{1,5}[/\\?#]").expect("valid port regex"));
/// `user/password@database`, as Oracle writes it.
static ORACLE_LOGIN: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(r#"(?P<start>^|[\s=,;"'(])(?P<user>[\w$#]+)/(?P<password>[^\s/\\@"'][^\s@"']*)@"#)
        .expect("valid login regex")
});
static QUERY_SETTING: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(r#"(?P<start>[?&;#@])(?P<name>[^=&;#?\s"']+)=(?P<value>[^&;#\s"']*)"#)
        .expect("valid query regex")
});
/// In an address a slash separates; elsewhere it may be part of a key in Base64.
static KEY_LIKE_IN_ADDRESS: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"[A-Za-z0-9+=_\-]{16,}").expect("valid key regex"));
static KEY_LIKE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"[A-Za-z0-9+/=_\-]{16,}").expect("valid key regex"));

/// Names of a query setting that hold a key although no longer word says so.
const SHORT_SECRET_NAMES: [&str; 9] = [
    "key", "sig", "code", "auth", "pass", "pw", "k", "sid", "session",
];

/// Whether something of this name is a password or token.
pub fn names_a_secret(name: &str) -> bool {
    SECRET_NAME.is_match(name)
}

/// Whether source code holds a password or token as a literal. A name alone is no secret:
/// `Password = AskUser()` is how it should be.
pub fn is_written_into(code: &str) -> bool {
    let announced = find_announced(code).values.into_iter().any(|place| {
        let value = &code[place];
        value
            .trim_start_matches(['N', 'n'])
            .starts_with(['"', '\''])
            && !is_blank(value)
    });
    announced
        || BEARER.is_match(code)
        || USER_INFO
            .captures_iter(code)
            .any(|part| has_password(&part))
}

/// Of an address with a user in it.
fn has_password(part: &Captures) -> bool {
    part.name("password")
        .is_some_and(|password| !password.is_empty() && !PORT.is_match(password.as_str()))
}

#[derive(Default)]
struct Announced {
    /// Where the secrets are, quotes included.
    values: Vec<Range<usize>>,
    /// A name without a value in a form that is known.
    is_unclear: bool,
}

/// Finds the secrets that have a name before them. Where one ends is not always clear;
/// then it is all the rest of the line.
fn find_announced(text: &str) -> Announced {
    let mut announced = Announced::default();
    let mut position = 0;
    while let Some(part) = ANNOUNCED.captures_at(text, position) {
        let whole = part.get_match();
        let start = whole.end();
        let rest = &text[start..];
        position = start;
        let is_literal = rest
            .trim_start_matches(['N', 'n'])
            .starts_with(['"', '\'', '(']);
        if part.name("sign").is_none() && !(is_literal || rest.starts_with(SAVED)) {
            announced.is_unclear = true;
            continue;
        }
        if rest.starts_with(SAVED) {
            position += SAVED.len();
            continue;
        }
        // In an address the next setting follows after `&`.
        let before = text[..whole.start()].trim_end_matches(|character: char| {
            character.is_alphanumeric() || matches!(character, '_' | '-' | '.')
        });
        let end = start + secret_length(rest, before.ends_with(['?', '&']));
        announced.values.push(start..end);
        position = end;
    }
    announced
}

fn secret_length(rest: &str, is_in_address: bool) -> usize {
    let line = rest.find(['\r', '\n']).unwrap_or(rest.len());
    let quoted = rest.trim_start_matches(['N', 'n']);
    if let Some(quote @ ('"' | '\'')) = quoted.chars().next() {
        let start = rest.len() - quoted.len() + 1;
        let mut position = start;
        // A doubled quote stands for one.
        while let Some(found) = rest[position..].find(quote) {
            position += found + 1;
            if rest[position..].starts_with(quote) {
                position += 1;
                continue;
            }
            let is_followed = rest[position..].starts_with(char::is_alphanumeric);
            let is_escaped = rest[start..position].contains('\\');
            return match is_followed || is_escaped {
                true => position.max(line),
                false => position,
            };
        }
        return rest.len();
    }
    if is_in_address {
        let ends = |character: char| {
            character.is_whitespace() || matches!(character, '&' | '#' | '"' | '\'')
        };
        return rest.find(ends).unwrap_or(rest.len());
    }
    line
}

/// Text in which secrets were replaced, and whether there was one.
#[derive(Debug, PartialEq)]
pub struct Cleaned {
    pub text: String,
    /// A saved password or token was found. Not set for what is hidden to be safe.
    pub found: bool,
}

/// Cleans text of any kind: a command, a description, a path or an address.
pub fn clean_text(text: &str) -> Cleaned {
    clean(text, false)
}

/// Cleans the address of a link. Something that only looks like a key is often the id of a
/// document there, so a short checksum shows when it changes.
pub fn clean_address(text: &str) -> Cleaned {
    clean(text, true)
}

fn clean(text: &str, with_checksum: bool) -> Cleaned {
    // First of all, so that no name or quote is missed. Until nothing is left to decode,
    // because the text is decoded again when it is written.
    let mut text = text.to_string();
    for _ in 0..5 {
        let decoded = decode_escapes(&text);
        if decoded == text {
            break;
        }
        text = decoded;
    }

    let mut cleaned = clean_once(&text, with_checksum);
    // `password%3Dx` and `&quot;password&quot;` say the same as without the encoding. The
    // text stays as it is unless that brings something to light.
    let mut decoded = cleaned.text.clone();
    for _ in 0..3 {
        let next = decode_web(&decoded);
        if next == decoded {
            break;
        }
        decoded = next;
        let again = clean_once(&decoded, with_checksum);
        if again.found {
            decoded = again.text.clone();
            cleaned = again;
        }
    }
    cleaned
}

/// Percent signs of an address and entities of HTML.
fn decode_web(text: &str) -> String {
    let mut bytes = Vec::with_capacity(text.len());
    let mut rest = text;
    while let Some(first) = rest.bytes().next() {
        let code = rest
            .get(1..3)
            .filter(|code| first == b'%' && code.bytes().all(|byte| byte.is_ascii_hexdigit()));
        if let Some(byte) = code.and_then(|code| u8::from_str_radix(code, 16).ok()) {
            bytes.push(byte);
            rest = &rest[3..];
            continue;
        }
        let entity = rest.strip_prefix('&').and_then(|entity| {
            let (name, after) = entity.split_once(';')?;
            let character = match name {
                "quot" => '"',
                "apos" => '\'',
                "amp" => '&',
                "lt" => '<',
                "gt" => '>',
                _ => {
                    let number = name.strip_prefix('#')?;
                    let number = match number.strip_prefix(['x', 'X']) {
                        Some(number) => u32::from_str_radix(number, 16).ok()?,
                        None => number.parse().ok()?,
                    };
                    char::from_u32(number)?
                }
            };
            Some((character, after))
        });
        if let Some((character, after)) = entity {
            bytes.extend(character.to_string().bytes());
            rest = after;
            continue;
        }
        let length = rest.chars().next().map_or(1, char::len_utf8);
        bytes.extend(&rest.as_bytes()[..length]);
        rest = &rest[length..];
    }
    String::from_utf8_lossy(&bytes).into_owned()
}

fn clean_once(text: &str, with_checksum: bool) -> Cleaned {
    let mut found = false;
    let mut text = text.to_string();

    if POSITIONAL.is_match(&text) {
        text = STRING_LITERAL
            .replace_all(&text, |_: &Captures| {
                found = true;
                format!("'{SAVED}'")
            })
            .into_owned();
    }
    text = UP_TO_PASSWORD
        .replace(&text, |part: &Captures| {
            let rest = part["rest"].trim();
            if is_blank(rest) || rest == SAVED {
                return part[0].to_string();
            }
            found = true;
            format!("{} {SAVED}", &part["start"])
        })
        .into_owned();
    text = USER_INFO
        .replace_all(&text, |part: &Captures| {
            let user = &part["user"];
            if has_password(part) && &part["password"] != SAVED {
                found = true;
                return format!("{}{user}:{SAVED}@", &part["scheme"]);
            }
            // A token may stand in place of the user.
            if part.name("password").is_none() && looks_like_a_key(user) {
                found = true;
                return format!("{}{SAVED}@", &part["scheme"]);
            }
            part[0].to_string()
        })
        .into_owned();
    text = ORACLE_LOGIN
        .replace_all(&text, |part: &Captures| {
            found = true;
            format!("{}{}/{SAVED}@", &part["start"], &part["user"])
        })
        .into_owned();
    text = ELEMENT
        .replace_all(&text, |part: &Captures| {
            if is_blank(&part["value"]) {
                return part[0].to_string();
            }
            found = true;
            format!("{}{SAVED}", &part["tag"])
        })
        .into_owned();
    text = BEARER
        .replace_all(&text, |part: &Captures| {
            found = true;
            format!("{} {SAVED}", &part[1])
        })
        .into_owned();
    let announced = find_announced(&text);
    let mut shown = String::with_capacity(text.len());
    let mut position = 0;
    for place in announced.values {
        let value = &text[place.clone()];
        if is_blank(value) || is_hidden_already(value) {
            continue;
        }
        found = true;
        shown.push_str(&text[position..place.start]);
        shown.push_str(SAVED);
        position = place.end;
    }
    shown.push_str(&text[position..]);
    text = shown;
    if announced.is_unclear {
        // `'x' = password` and the like: any literal may be it.
        text = STRING_LITERAL
            .replace_all(&text, |part: &Captures| {
                match is_blank(&part[0]) || part[0].contains(SAVED) {
                    true => part[0].to_string(),
                    false => format!("'{HIDDEN}'"),
                }
            })
            .into_owned();
    }
    text = QUERY_SETTING
        .replace_all(&text, |part: &Captures| {
            let name = part["name"].to_ascii_lowercase();
            if !SHORT_SECRET_NAMES.contains(&name.as_str()) || part["value"].is_empty() {
                return part[0].to_string();
            }
            found = true;
            format!("{}{}={SAVED}", &part["start"], &part["name"])
        })
        .into_owned();
    let key_like = match with_checksum {
        true => &KEY_LIKE_IN_ADDRESS,
        false => &KEY_LIKE,
    };
    text = key_like
        .replace_all(&text, |part: &Captures| {
            let candidate = &part[0];
            match looks_like_a_key(candidate) {
                false => candidate.to_string(),
                true if with_checksum => format!("<not shown, {:08x}>", checksum(candidate)),
                true => HIDDEN.to_string(),
            }
        })
        .into_owned();
    Cleaned { text, found }
}

fn is_blank(value: &str) -> bool {
    value
        .trim_start_matches(['N', 'n'])
        .chars()
        .all(|character| matches!(character, '\'' | '"' | '*') || character.is_whitespace())
}

/// Whether an earlier step replaced all of it, as in `Bearer <saved, not shown>`.
fn is_hidden_already(value: &str) -> bool {
    let rest = value.replacen(SAVED, "", 1).to_ascii_lowercase();
    let rest = rest.trim_matches(|character: char| {
        matches!(character, '\'' | '"' | '}') || character.is_whitespace()
    });
    value.contains(SAVED) && matches!(rest, "" | "bearer" | "basic")
}

/// Whether a string is too irregular for a word or a name: it switches between lower case,
/// upper case and digits all the time.
fn looks_like_a_key(text: &str) -> bool {
    text.split(|character: char| !character.is_ascii_alphanumeric())
        .any(|run| {
            if run.len() < 16 || !run.bytes().any(|byte| byte.is_ascii_digit()) {
                return false;
            }
            let switches = run
                .as_bytes()
                .windows(2)
                .filter(|pair| {
                    pair[0].is_ascii_digit() != pair[1].is_ascii_digit()
                        || pair[0].is_ascii_lowercase() && pair[1].is_ascii_uppercase()
                })
                .count();
            switches * 5 >= run.len()
        })
}

/// FNV-1a. Only used on long irregular strings, which 32 bits do not give away.
fn checksum(text: &str) -> u32 {
    text.bytes().fold(0x811C_9DC5, |hash, byte| {
        (hash ^ u32::from(byte)).wrapping_mul(0x0100_0193)
    })
}

/// Settings of a connection string whose value may be shown, without spaces, `_` and `-`.
const HARMLESS_SETTINGS: &[&str] = &[
    "address",
    "addr",
    "app",
    "applicationintent",
    "applicationname",
    "authentication",
    "autotranslate",
    "catalog",
    "characterset",
    "charset",
    "collatingsequence",
    "commandtimeout",
    "connecttimeout",
    "connectiontimeout",
    "cube",
    "database",
    "databasename",
    "datasource",
    "datatypecompatibility",
    "dbq",
    "defaultdir",
    "deleted",
    "description",
    "driver",
    "driverid",
    "dsn",
    "encrypt",
    "exclusive",
    "extensions",
    "failoverpartner",
    "fil",
    "filedsn",
    "fmt",
    "hdr",
    "host",
    "hostname",
    "imex",
    "impersonationlevel",
    "initialcatalog",
    "integratedsecurity",
    "jetoledb:compactwithoutreplicarepair",
    "jetoledb:createsystemdatabase",
    "jetoledb:databaselockingmode",
    "jetoledb:don'tcopylocaleoncompact",
    "jetoledb:encryptdatabase",
    "jetoledb:enginetype",
    "jetoledb:globalbulktransactions",
    "jetoledb:globalpartialbulkops",
    "jetoledb:registrypath",
    "jetoledb:sfp",
    "jetoledb:supportcomplexdata",
    "jetoledb:systemdatabase",
    "jetoledb:bypassuserinfovalidation",
    "jetoledb:limiteddbcaching",
    "jetoledb:bypasschoicefieldvalidation",
    "language",
    "localeidentifier",
    "location",
    "maxbuffersize",
    "maxreceivedmessagesize",
    "maxscanrows",
    "mdxcompatibility",
    "mdxmissingmembermode",
    "mode",
    "multipleactiveresultsets",
    "namespacestoinclude",
    "network",
    "networkaddress",
    "networklibrary",
    "null",
    "oledbservices",
    "option",
    "packetsize",
    "pagetimeout",
    "persistsecurityinfo",
    "port",
    "protectionlevel",
    "protocol",
    "provider",
    "readonly",
    "safetransactions",
    "safetyoptions",
    "server",
    "servername",
    "servicename",
    "sourcedb",
    "sourcetype",
    "sslmode",
    "statistics",
    "tagwithcolumncollationwhenpossible",
    "threads",
    "timeout",
    "trustservercertificate",
    "trustedconnection",
    "uid",
    "updateisolationlevel",
    "url",
    "useencryptionfordata",
    "user",
    "userid",
    "username",
    "usercommitsync",
    "useprocedureforprepare",
];
/// Excel fills in the name of the computer; it would change with every person who saves.
const COMPUTER_NAME_SETTINGS: [&str; 2] = ["wsid", "workstationid"];
/// Parts of a connection string that are a word of their own.
static HARMLESS_WORD: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(r"(?i)^(odbc|oledb|url|text|htm|html|html import|dbase [\d.iv]+|excel \d+\.\d+( xml| macro)?)$")
        .expect("valid word regex")
});

/// The settings of a connection string, one text for each, so that a change is one line.
pub fn clean_connection_string(text: &str) -> (Vec<String>, bool) {
    let mut settings = Vec::new();
    let found = clean_settings(&decode_escapes(text), &mut settings, 0);
    (settings, found)
}

fn clean_settings(text: &str, output: &mut Vec<String>, depth: usize) -> bool {
    let mut found = false;
    // After a password nothing unknown is named: it may be the rest of that password.
    let mut after_secret = false;
    let mut rest = text;

    while !rest.trim().is_empty() {
        let end = rest.find(['=', ';']).unwrap_or(rest.len());
        let name = rest[..end].trim();
        if !rest[end..].starts_with('=') {
            rest = rest.get(end + 1..).unwrap_or("");
            if HARMLESS_WORD.is_match(name) {
                output.push(name.to_string());
            } else if !name.is_empty() {
                output.push(HIDDEN.to_string());
            }
            continue;
        }
        let Some((value, after)) = take_value(&rest[end + 1..]) else {
            // Where the value ends is unclear, so nothing of the rest may be shown.
            output.push(HIDDEN.to_string());
            return found || names_a_secret(rest);
        };
        rest = after;

        let key: String = name
            .to_lowercase()
            .chars()
            .filter(|character| !matches!(character, ' ' | '_' | '-'))
            .collect();
        if names_a_secret(name) || key == "pass" || key == "key" {
            let blank = is_blank(&value);
            found |= !blank;
            after_secret = true;
            let shown = if blank { "" } else { SAVED };
            output.push(format!("{}={shown}", plain_name(name)));
        } else if key == "extendedproperties" && depth < 3 {
            let mut inner = Vec::new();
            found |= clean_settings(&value, &mut inner, depth + 1);
            output.push(format!("{name}={}", inner.join(";")));
        } else if COMPUTER_NAME_SETTINGS.contains(&key.as_str()) {
            output.push(format!("{name}=<name of a computer>"));
        } else if HARMLESS_SETTINGS.contains(&key.as_str()) {
            let mut cleaned = clean_text(&value);
            // Oracle takes `user/password` as the user.
            if matches!(key.as_str(), "uid" | "user" | "userid" | "username")
                && let Some((user, password)) = value.split_once('/')
                && !password.is_empty()
            {
                cleaned = Cleaned {
                    text: format!("{}/{SAVED}", clean_text(user).text),
                    found: true,
                };
            }
            found |= cleaned.found;
            output.push(format!("{name}={}", cleaned.text));
        } else if after_secret || plain_name(name) != name {
            output.push(HIDDEN.to_string());
        } else {
            output.push(format!("{name}={HIDDEN}"));
        }
    }
    found
}

/// The name of a setting, unless it is something else: then even the name stays hidden.
fn plain_name(name: &str) -> &str {
    let is_plain = name.len() <= 40
        && !looks_like_a_key(name)
        && name
            .chars()
            .all(|character| character.is_alphanumeric() || " _-:.".contains(character));
    if is_plain { name } else { HIDDEN }
}

/// The value at the start of `text` and what follows it, or `None` when a quote is not
/// closed or text follows a closed one.
fn take_value(text: &str) -> Option<(String, &str)> {
    let start = text.trim_start();
    let close = match start.chars().next() {
        Some(quote @ ('"' | '\'')) => quote,
        Some('{') => '}',
        _ => {
            let end = text.find(';').unwrap_or(text.len());
            return Some((
                text[..end].trim().to_string(),
                text.get(end + 1..).unwrap_or(""),
            ));
        }
    };
    let mut value = String::new();
    let mut characters = start.char_indices().skip(1).peekable();
    while let Some((position, character)) = characters.next() {
        if character != close {
            value.push(character);
            continue;
        }
        // A doubled quote stands for one.
        if characters.next_if(|(_, next)| *next == close).is_some() {
            value.push(close);
            continue;
        }
        let after = start[position + close.len_utf8()..].trim_start();
        return match after.strip_prefix(';') {
            Some(after) => Some((value, after)),
            None if after.is_empty() => Some((value, "")),
            None => None,
        };
    }
    None
}

#[cfg(test)]
mod tests {
    use super::{
        HIDDEN, SAVED, clean_address, clean_connection_string, clean_text, is_written_into,
        looks_like_a_key,
    };

    /// Made up, and different enough from everything else to be searched for.
    const PASSWORD: &str = "Zq7-Hafen";

    fn settings(text: &str) -> Vec<String> {
        clean_connection_string(text).0
    }

    #[test]
    fn a_connection_string_is_shown_without_its_password() {
        let text = format!(
            "ODBC;DRIVER={{SQL Server}};SERVER=db1;UID=reader;PWD={PASSWORD};WSID=PC-0815;APP=Microsoft Office"
        );
        let (shown, found) = clean_connection_string(&text);
        assert!(found);
        assert_eq!(
            shown,
            [
                "ODBC",
                "DRIVER=SQL Server",
                "SERVER=db1",
                "UID=reader",
                &format!("PWD={SAVED}"),
                "WSID=<name of a computer>",
                "APP=Microsoft Office"
            ]
        );
    }

    #[test]
    fn no_form_of_a_connection_string_gives_a_password_away() {
        for text in [
            "Password={}",
            "password = {} ;Data Source=x",
            "Jet OLEDB:Database Password=\"{}\";Data Source=C:\\a.accdb",
            "Pwd='a;{}';Server=x",
            "Pwd=\"a\"\"{}\"",
            "Pwd={a}}{}};Server=x",
            "Pwd=a;{};Server=x",
            "Pwd=a;{}=b;Server=x",
            "Pwd=\"{}",
            "Pwd='a'{};Server=x",
            "Server=\"x;Pwd={}",
            "Provider=x;Extended Properties=\"UID=u;PWD={}\"",
            "Provider=x;Extended Properties='DSN=a;Extended Properties=\"PWD={}\"'",
            "Provider=x;Mashup={}",
            "Provider=x;Made Up Setting={}",
            "Data Source=https://user:{}@host/feed;Namespaces to Include=*",
            "Data Source=https://host/feed?a=1&api_key={}",
            "AccessToken={}",
            "SharedAccessSignature={}",
            "Server=x;Pass_x0077_ord={}",
            "{}",
            "OLEDB;{}",
            "Provider=OraOLEDB;User ID=scott/{}",
            "DSN=x;UID=scott/{}@orcl",
            "Data Source=scott/{}@//h:1521/s",
            "Location=\"x;Pwd=a;{}\"",
        ] {
            let text = text.replace("{}", PASSWORD);
            let shown = settings(&text).join("\n");
            assert!(
                !shown.contains("Zq7") && !shown.contains("Hafen"),
                "{text} -> {shown}"
            );
        }
    }

    #[test]
    fn harmless_connection_strings_stay_readable() {
        let text = "Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source=C:\\Daten\\Preise.xlsx;Mode=Share Deny Write;Extended Properties=\"Excel 12.0 Xml;HDR=YES;IMEX=1\";Jet OLEDB:Database Password=\"\"";
        let (shown, found) = clean_connection_string(text);
        assert!(!found);
        assert_eq!(
            shown,
            [
                "Provider=Microsoft.ACE.OLEDB.12.0",
                "User ID=Admin",
                "Data Source=C:\\Daten\\Preise.xlsx",
                "Mode=Share Deny Write",
                "Extended Properties=Excel 12.0 Xml;HDR=YES;IMEX=1",
                "Jet OLEDB:Database Password="
            ]
        );
        assert_eq!(settings("Foo Bar=1"), [format!("Foo Bar={HIDDEN}")]);
    }

    #[test]
    fn text_loses_every_announced_secret() {
        for text in [
            "EXEC x @password = '{}'",
            "EXEC x @Password=N'{}', @y=1",
            "{\"password\": \"{}\"}",
            "SELECT * FROM OPENROWSET('SQLNCLI','srv';'sa';'{}','SELECT 1')",
            "CREATE USER a IDENTIFIED BY \"{}\"",
            "OPEN SYMMETRIC KEY k DECRYPTION BY PASSWORD '{}'",
            "OPEN MASTER KEY WITH PASSWORD = \"{}\"",
            "Authorization: Bearer {}xxxxxx",
            "https://user:{}@host/x",
            "https://host/x?a=b&access_token={}&c=d",
            "https://host/x?key={}",
            "user=me&password={}",
            "Kennwort: {}",
            "[Client Secret]={}",
            "EXEC p @password_x000d__x000a_='{}'",
            "<Password>{}</Password>",
            "<ns:dbPassword a=\"1\">{}</ns:dbPassword>",
            r#"{\"password\":\"{}\"}"#,
            "x?q=%7B%22Password%22%3A%22{}%22",
            "x?pass%77ord={}",
            "&quot;password&quot;:&quot;{}&quot;",
            "DECLARE @password nvarchar(50) = '{}'",
            "password/**/='{}'",
            "WHERE password <> '{}'",
            "WHERE password LIKE '{}'",
            "WHERE password IN ('a', '{}')",
            "EXEC p @pass='{}'",
            "EXEC p @pw='{}'",
            "EXEC p @pin='{}'",
            "hasło={}",
            "Password (old) = {}",
            "Passwörter: {}",
            "mot de passe: {}",
            "contraseña={}",
            "wachtwoord={}",
            "https://host/x?psw={}",
            r#"{"password":"a\"{}"}"#,
            "Kennwort: a&{}",
            "password=a;{}",
            "EXEC sp_setapprole 'r', {}",
            "CREATE USER a IDENTIFIED BY {}",
            "https://u:a/{}@host",
            "https://u:a?{}@host",
            "https://u:a#{}@host",
            "https://u:a {}@host",
            "scott/{}@orcl",
            "pass_x005F_x0077_ord={}",
        ] {
            let text = text.replace("{}", PASSWORD);
            let cleaned = clean_text(&text);
            assert!(cleaned.found, "{text}");
            assert!(
                !cleaned.text.contains("Zq7") && !cleaned.text.contains("Hafen"),
                "{text} -> {}",
                cleaned.text
            );
        }
        // No sign says that this is one, so it is hidden without a warning.
        let cleaned = clean_text("SELECT 1 WHERE 'Zq7' = password");
        assert_eq!(
            cleaned.text,
            format!("SELECT 1 WHERE '{HIDDEN}' = password")
        );
        // What follows a clear end stays.
        assert_eq!(
            clean_text("EXEC x @Password=N'Zq7', @y=1").text,
            format!("EXEC x @Password={SAVED}, @y=1")
        );
        assert_eq!(
            clean_text("https://host/x?token=Zq7&c=d").text,
            format!("https://host/x?token={SAVED}&c=d")
        );
        // A second pass finds nothing new.
        let once = clean_text("a password=x y").text;
        assert_eq!(
            clean_text(&once),
            super::Cleaned {
                text: once.clone(),
                found: false
            }
        );
    }

    #[test]
    fn ordinary_text_is_not_touched() {
        for text in [
            "SELECT * FROM [Tabelle1] WHERE Umsatzauswertung2024 > 5",
            "SELECT KundenUmsatzAuswertungHamburg2024 FROM dbo.tblKunden_2024_Umsatz_Q1",
            "https://example.com/reports/2024/overview.html?sheet=2&view=full",
            "file:///C:\\Daten\\Bericht 2024-12-25.xlsx",
            "mailto:someone@example.com",
            "https://host:8080/a?user=b@example.com",
            "https://example.com/100%25/a%20b",
            "SELECT token FROM t WHERE id = 5",
            "\\\\server\\share\\Preise.xlsx",
        ] {
            assert_eq!(
                clean_text(text),
                super::Cleaned {
                    text: text.to_string(),
                    found: false
                }
            );
        }
    }

    #[test]
    fn a_literal_in_code_is_told_from_a_name() {
        assert!(is_written_into(
            "[Headers=[Authorization=\"Bearer abcdefgh12\"]]"
        ));
        assert!(is_written_into("Web.Contents(u, [#\"api_key\" = \"x1\"])"));
        assert!(!is_written_into(
            "Password = AskUser(), Token = \"\", x = \"password\""
        ));
    }

    #[test]
    fn what_looks_like_a_key_is_hidden() {
        assert!(looks_like_a_key("9f86d081884c7d659a2feaa0c55ad015"));
        assert!(looks_like_a_key("AIzaSyD4x8Kq1Zb7Yw3Lm9Np2Rt6Vu5"));
        let address = |id: &str| clean_address(&format!("https://host/d/{id}/edit")).text;
        let first = address("1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upms");
        assert!(first.starts_with("https://host/d/<not shown, ") && first.ends_with(">/edit"));
        assert_ne!(
            first,
            address("1BxiMVs0XRA5nFMdKvBdBZjgmUUqptlbs74OgvE2upmt")
        );
    }
}
