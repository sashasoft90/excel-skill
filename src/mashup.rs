//! Reads Power Query sources out of the workbook file, per MS-QDEFF.
//!
//! Excel keeps every query of a workbook in one custom XML part: a `DataMashup` element
//! holding base64, which holds a zip, which holds `Formulas/Section1.m` — an M section
//! document with one `shared` member per query.

use std::io::Cursor;

use anyhow::{Context, Result, bail, ensure};
use base64::Engine;
use base64::engine::general_purpose::STANDARD;
use encoding_rs::{UTF_8, UTF_16BE, UTF_16LE};
use quick_xml::Reader;
use quick_xml::events::Event;
use zip::ZipArchive;

use crate::package::read_limited;

/// For the queries of all parts together.
pub const QUERY_LIMIT: u64 = 256 << 20;
const SECTION_PATH: &str = "Formulas/Section1.m";

#[derive(Debug, PartialEq)]
pub struct Query {
    pub name: String,
    /// The M expression, with LF newlines.
    pub formula: String,
}

/// The queries in one custom XML part, or `None` when it is some other kind of part. What
/// they take is deducted from `remaining`.
pub fn read_custom_xml(part: &[u8], remaining: &mut u64) -> Result<Option<Vec<Query>>> {
    // Excel writes this part as UTF-16; decoding honours a byte order mark.
    let encoding = match part {
        [b'<', 0, ..] => UTF_16LE,
        [0, b'<', ..] => UTF_16BE,
        _ => UTF_8,
    };
    let (xml, _, _) = encoding.decode(part);

    let Some(encoded) = data_mashup_text(&xml)? else {
        return Ok(None);
    };
    let encoded: String = encoded.split_ascii_whitespace().collect();
    let data = STANDARD.decode(encoded).context("invalid base64")?;

    // A version, then the length of the zip package that follows.
    let length = data.get(4..8).context("unexpected end of data")?;
    let length = u32::from_le_bytes(length.try_into()?) as usize;
    let package = data[8..].get(..length).context("unexpected end of data")?;
    let mut package = ZipArchive::new(Cursor::new(package)).context("invalid inner package")?;

    let section = package
        .by_name(SECTION_PATH)
        .with_context(|| format!("no {SECTION_PATH}"))?;
    let section = read_limited(section, remaining).context("the queries are damaged")?;
    let section = String::from_utf8(section).context("the queries are not valid UTF-8")?;

    parse_section(section.trim_start_matches('\u{FEFF}')).map(Some)
}

/// The text of the root element, if that is a `DataMashup`.
fn data_mashup_text(xml: &str) -> Result<Option<String>> {
    let mut reader = Reader::from_str(xml);
    let mut text: Option<String> = None;

    loop {
        // Other custom XML is none of our business, so a fault in it is not either.
        let event = match reader.read_event() {
            Ok(event) => event,
            Err(_) if text.is_none() => return Ok(None),
            Err(error) => return Err(error.into()),
        };
        match event {
            Event::Start(element) if text.is_none() => {
                if element.local_name().as_ref() != b"DataMashup" {
                    return Ok(None);
                }
                text = Some(String::new());
            }
            Event::Text(content) => {
                if let Some(text) = text.as_mut() {
                    text.push_str(&content.unescape()?);
                }
            }
            Event::End(_) => return Ok(text),
            Event::Eof if text.is_some() => bail!("unexpected end of XML"),
            Event::Empty(_) | Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// Splits a section document into its members.
///
/// `;` ends a member and occurs nowhere else in M outside literals and comments, so
/// finding the boundaries takes a scanner for those, not a parser for the language.
fn parse_section(document: &str) -> Result<Vec<Query>> {
    let mut scanner = Scanner { rest: document };

    // `section Section1;`, optionally preceded by an attribute record.
    let header = scanner.until(b';')?.context("no section header")?;
    let mut header = Scanner { rest: header };
    let mut skipped_comment = header.skip_attributes()?;
    ensure!(header.rest.starts_with("section"), "no section header");

    let mut queries = Vec::new();
    while let Some(member) = scanner.until(b';')? {
        queries.push(parse_member(member, &mut skipped_comment)?);
    }
    skipped_comment |= scanner.skip_blank()?;
    if skipped_comment {
        eprintln!(
            "warning: comments outside the Power Query queries belong to no query and are not in the snapshot."
        );
    }
    ensure!(scanner.rest.is_empty(), "the last query is incomplete");
    Ok(queries)
}

/// Parses `[ Description = "..." ] shared Name = expression`.
fn parse_member(member: &str, skipped_comment: &mut bool) -> Result<Query> {
    let mut scanner = Scanner { rest: member };
    *skipped_comment |= scanner.skip_attributes()?;
    if let Some(rest) = scanner.rest.strip_prefix("shared")
        && rest.starts_with(|next: char| next.is_whitespace() || matches!(next, '#' | '/'))
    {
        scanner.rest = rest;
        *skipped_comment |= scanner.skip_blank()?;
    }

    let name = if scanner.rest.starts_with("#\"") {
        let literal = scanner.token()?;
        unescape(&literal[2..literal.len() - 1])?
    } else {
        let end = scanner
            .rest
            .find(|next: char| next.is_whitespace() || matches!(next, '=' | '/'))
            .context("a query has no expression")?;
        let (name, rest) = scanner.rest.split_at(end);
        scanner.rest = rest;
        name.to_string()
    };
    ensure!(!name.is_empty(), "a query has no name");

    *skipped_comment |= scanner.skip_blank()?;
    let formula = scanner
        .rest
        .strip_prefix('=')
        .with_context(|| format!("query '{name}' has no expression"))?;
    Ok(Query {
        name,
        formula: formula.trim().replace("\r\n", "\n"),
    })
}

struct Scanner<'a> {
    rest: &'a str,
}

impl<'a> Scanner<'a> {
    /// Takes one literal, comment or single character.
    fn token(&mut self) -> Result<&'a str> {
        let rest = self.rest;
        let length = if rest.starts_with("//") {
            rest.find(['\r', '\n']).unwrap_or(rest.len())
        } else if let Some(comment) = rest.strip_prefix("/*") {
            comment.find("*/").context("unterminated comment")? + 4
        } else if rest.starts_with('"') || rest.starts_with("#\"") {
            let open = rest.find('"').unwrap_or(0) + 1;
            open + text_length(&rest[open..])?
        } else {
            rest.chars().next().map_or(0, char::len_utf8)
        };
        let (token, rest) = rest.split_at(length);
        self.rest = rest;
        Ok(token)
    }

    /// Everything before the next `end`, which is consumed. `None` when there is none.
    fn until(&mut self, end: u8) -> Result<Option<&'a str>> {
        let start = self.rest;
        while !self.rest.is_empty() {
            if self.rest.as_bytes()[0] == end {
                let taken = &start[..start.len() - self.rest.len()];
                self.rest = &self.rest[1..];
                return Ok(Some(taken));
            }
            self.token()?;
        }
        self.rest = start;
        Ok(None)
    }

    /// Skips blanks and comments; says whether there was a comment.
    fn skip_blank(&mut self) -> Result<bool> {
        let mut comment = false;
        loop {
            self.rest = self.rest.trim_start();
            if !self.rest.starts_with("//") && !self.rest.starts_with("/*") {
                return Ok(comment);
            }
            comment = true;
            self.token()?;
        }
    }

    /// Skips blanks and an attribute record; says whether there was a comment.
    fn skip_attributes(&mut self) -> Result<bool> {
        let mut comment = self.skip_blank()?;
        if self.rest.starts_with('[') {
            comment |= self.skip_record()?;
            comment |= self.skip_blank()?;
        }
        Ok(comment)
    }

    /// Skips a bracketed record, which may nest; says whether there was a comment.
    fn skip_record(&mut self) -> Result<bool> {
        let mut comment = false;
        let mut depth = 0usize;
        loop {
            match self.token()? {
                "" => bail!("unterminated attribute record"),
                "[" => depth += 1,
                "]" => depth = depth.saturating_sub(1),
                token => comment |= token.starts_with("//") || token.starts_with("/*"),
            }
            if depth == 0 {
                return Ok(comment);
            }
        }
    }
}

/// Length of a text literal's body and its closing quote; `""` is an escaped quote.
fn text_length(body: &str) -> Result<usize> {
    let mut position = 0;
    loop {
        position += body[position..].find('"').context("unterminated text")? + 1;
        if !body[position..].starts_with('"') {
            return Ok(position);
        }
        position += 1;
    }
}

/// Resolves the escapes of a quoted identifier: `""`, `#(lf)`, `#(#)`, `#(00E4)`. A
/// character beyond 16 bits may come as two escapes, so UTF-16 units are collected.
fn unescape(body: &str) -> Result<String> {
    let body = body.replace("\"\"", "\"");
    let mut units: Vec<u16> = Vec::new();
    let mut rest = body.as_str();

    while let Some(position) = rest.find("#(") {
        units.extend(rest[..position].encode_utf16());
        let escape = &rest[position + 2..];
        let end = escape.find(')').context("unterminated escape")?;
        for code in escape[..end].split(',') {
            let character = match code.trim() {
                "cr" => '\r',
                "lf" => '\n',
                "tab" => '\t',
                "#" => '#',
                hex => {
                    let value = u32::from_str_radix(hex, 16).ok();
                    if let Some(unit) = value.and_then(|value| u16::try_from(value).ok()) {
                        units.push(unit);
                        continue;
                    }
                    value
                        .and_then(char::from_u32)
                        .with_context(|| format!("unknown escape #({hex})"))?
                }
            };
            units.extend(character.encode_utf16(&mut [0; 2]).iter());
        }
        rest = &escape[end + 1..];
    }
    units.extend(rest.encode_utf16());
    String::from_utf16(&units).context("a query name is not valid UTF-16")
}

#[cfg(test)]
mod tests {
    use super::{QUERY_LIMIT, Query, parse_section};

    fn read_custom_xml(part: &[u8]) -> anyhow::Result<Option<Vec<Query>>> {
        super::read_custom_xml(part, &mut QUERY_LIMIT.clone())
    }

    fn query(name: &str, formula: &str) -> Query {
        Query {
            name: name.to_string(),
            formula: formula.to_string(),
        }
    }

    #[test]
    fn splits_a_section_into_queries() {
        let document = "section Section1;\r\n\r\nshared Plain = let\r\n    a = 1\r\nin\r\n    a;\r\n\r\n\
            shared #\"My \"\"best\"\" query; #(00E4)#(#)\" = \"semi;colon \"\" here\" /* ; */ & #\"a;b\" // ;\r\n;\r\n\
            [ Description = \"one; ]two\", X = [ Y = 1 ] ]\r\nshared Described = 1;\r\nshared #\"Empty\" = ;";
        assert_eq!(
            parse_section(document).unwrap(),
            [
                query("Plain", "let\n    a = 1\nin\n    a"),
                query(
                    "My \"best\" query; ä#",
                    "\"semi;colon \"\" here\" /* ; */ & #\"a;b\" // ;"
                ),
                query("Described", "1"),
                query("Empty", ""),
            ]
        );
        assert_eq!(parse_section("section Section1;").unwrap(), []);
        assert_eq!(
            parse_section("section S; shared #\"#(D83D)#(DE00) #(0001F600)\" = 1;").unwrap(),
            [query("😀 😀", "1")]
        );
    }

    #[test]
    fn a_damaged_section_is_an_error() {
        for bad in [
            "",
            "shared A = 1;",
            "section S; shared A = 1",
            "section S; shared A = \"open;",
            "section S; shared A;",
            "section S; shared = 1;",
            "section S; [ a = 1 shared A = 1;",
            "section S; ] shared A = 1;",
            "section S; shared #\"#(nope)\" = 1;",
            "section S; shared #\"#(D83D)\" = 1;",
        ] {
            assert!(parse_section(bad).is_err(), "{bad:?}");
        }
    }

    #[test]
    fn the_limit_is_for_all_parts_together() {
        let workbook = std::io::Cursor::new(include_bytes!("../tests/fixture.xlsm"));
        let mut workbook = zip::ZipArchive::new(workbook).unwrap();
        let part = workbook.by_name("customXml/item1.xml").unwrap();
        let part = crate::package::read_limited(part, &mut 100_000).unwrap();

        // The section of the fixture takes 264 bytes.
        let mut remaining = 400;
        assert!(super::read_custom_xml(&part, &mut remaining).is_ok());
        assert!(super::read_custom_xml(&part, &mut remaining).is_err());
    }

    #[test]
    fn other_custom_xml_is_not_a_mashup() {
        assert_eq!(read_custom_xml(b"<other>AAAA</other>").unwrap(), None);
        assert_eq!(read_custom_xml(b"<other/>").unwrap(), None);
        assert_eq!(read_custom_xml(b"not xml").unwrap(), None);
        assert_eq!(read_custom_xml(b"").unwrap(), None);
        assert!(read_custom_xml(b"<DataMashup>AAAA</DataMashup>").is_err());
        assert!(read_custom_xml(b"<DataMashup>!</DataMashup>").is_err());
        assert!(read_custom_xml(b"<DataMashup>AAAA").is_err());
    }
}
