//! A small element tree for the parts of a workbook whose elements refer to each other.
//!
//! Names are local names, because the prefix is the writer's choice. The input may be
//! damaged or hostile: it ends in an error, never in a panic.

use anyhow::{Context, Result, anyhow, bail};
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};

/// Far deeper than any workbook goes. Without a limit a small file could exhaust the stack.
const MAX_DEPTH: usize = 200;

#[derive(Default, Debug)]
pub struct Node {
    pub name: String,
    /// With their prefix, which tells `id` from `r:id`.
    attributes: Vec<(String, String)>,
    pub children: Vec<Node>,
    /// The text directly inside this element.
    pub text: String,
}

impl Node {
    pub fn attr(&self, name: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|(key, _)| key == name)
            .map(|(_, value)| value.as_str())
    }

    /// The value of `r:id` or `r:embed`, whatever the prefix is.
    pub fn relation(&self, name: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|(key, _)| key.split_once(':').is_some_and(|(_, local)| local == name))
            .map(|(_, value)| value.as_str())
    }

    /// An attribute that is not empty.
    pub fn filled(&self, name: &str) -> Option<&str> {
        self.attr(name).filter(|value| !value.is_empty())
    }

    pub fn number(&self, name: &str) -> Option<usize> {
        self.attr(name)?.trim().parse().ok()
    }

    /// A boolean attribute; `None` when it is absent and its default applies.
    pub fn flag(&self, name: &str) -> Option<bool> {
        self.attr(name).map(is_true)
    }

    pub fn is_set(&self, name: &str) -> bool {
        self.flag(name).unwrap_or(false)
    }

    pub fn child(&self, name: &str) -> Option<&Node> {
        self.children.iter().find(|child| child.name == name)
    }

    pub fn all<'a>(&'a self, name: &'a str) -> impl Iterator<Item = &'a Node> {
        self.children.iter().filter(move |child| child.name == name)
    }

    /// Follows a path of first children.
    pub fn path(&self, names: &[&str]) -> Option<&Node> {
        names.iter().try_fold(self, |node, name| node.child(name))
    }

    /// Every element of this name below this one, in document order.
    pub fn descendants<'a>(&'a self, name: &str) -> Vec<&'a Node> {
        let mut found = Vec::new();
        let mut pending: Vec<&Node> = self.children.iter().rev().collect();
        while let Some(node) = pending.pop() {
            if node.name == name {
                found.push(node);
            }
            pending.extend(node.children.iter().rev());
        }
        found
    }
}

pub fn is_true(value: &str) -> bool {
    matches!(value.trim(), "1" | "true" | "on" | "t" | "True")
}

/// Undoes `_x000a_`, which is how Excel writes characters XML has no place for. Control
/// characters other than line ends stay as they are: `_x0000_s1025` is the name of a shape.
pub fn decode_escapes(text: &str) -> String {
    let mut decoded = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(position) = rest.find("_x") {
        decoded.push_str(&rest[..position]);
        rest = &rest[position..];
        let character = rest
            .get(2..6)
            .filter(|_| rest.as_bytes().get(6) == Some(&b'_'))
            .filter(|digits| digits.bytes().all(|digit| digit.is_ascii_hexdigit()))
            .and_then(|digits| u32::from_str_radix(digits, 16).ok())
            .and_then(char::from_u32)
            .filter(|character| matches!(character, '\t' | '\n' | '\r' | ' '..));
        match character {
            Some(character) => {
                decoded.push(character);
                rest = &rest[7..];
            }
            None => {
                decoded.push_str("_x");
                rest = &rest[2..];
            }
        }
    }
    decoded.push_str(rest);
    decoded.replace("\r\n", "\n").replace('\r', "\n")
}

/// Parses a part. `skip` names elements that are left out with everything in them.
pub fn parse(xml: &str, skip: &[&str]) -> Result<Node> {
    parse_with(xml, skip, false)
}

/// For VML, which Excel does not always write well-formed: it may hold an open `<br>`.
pub fn parse_lenient(xml: &str) -> Result<Node> {
    parse_with(xml, &[], true)
}

fn parse_with(xml: &str, skip: &[&str], lenient: bool) -> Result<Node> {
    parse_tree(xml, skip, lenient).map_err(without_content)
}

/// The XML parser quotes what it stumbles over, and that may be part of a password. Only
/// messages from here are passed on.
pub fn without_content(error: anyhow::Error) -> anyhow::Error {
    match error.is::<&'static str>() {
        true => error,
        false => anyhow!("it is not well-formed XML"),
    }
}

fn parse_tree(xml: &str, skip: &[&str], lenient: bool) -> Result<Node> {
    let mut reader = Reader::from_str(xml);
    let config = reader.config_mut();
    config.expand_empty_elements = true;
    config.check_end_names = !lenient;
    config.allow_unmatched_ends = lenient;
    // The first entry stands for the document.
    let mut open = vec![Node::default()];

    loop {
        match reader.read_event()? {
            Event::Start(element) => {
                let name = local_name(&element);
                if skip.contains(&name.as_str()) {
                    reader.read_to_end(element.name())?;
                    continue;
                }
                if open.len() > MAX_DEPTH {
                    bail!("the elements are nested too deeply");
                }
                open.push(Node {
                    name,
                    attributes: attributes(&element, lenient)?,
                    ..Default::default()
                });
            }
            Event::End(element) => {
                if lenient {
                    let name = element.local_name();
                    let is_open = |node: &Node| node.name.as_bytes() == name.as_ref();
                    if !open[1..].iter().any(is_open) {
                        continue;
                    }
                    while !open.last().is_some_and(is_open) {
                        close(&mut open);
                    }
                }
                close(&mut open);
            }
            Event::Text(text) => {
                if let Some(node) = open.last_mut() {
                    match text.unescape() {
                        Ok(text) => node.text.push_str(&text),
                        Err(_) if lenient => {
                            node.text.push_str(&String::from_utf8_lossy(&text));
                        }
                        Err(error) => return Err(error.into()),
                    }
                }
            }
            Event::CData(data) => {
                if let Some(node) = open.last_mut() {
                    node.text.push_str(&String::from_utf8_lossy(&data));
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    if !lenient && open.len() > 1 {
        bail!("it ends in the middle");
    }
    while open.len() > 1 {
        close(&mut open);
    }
    let document = open.pop().context("no document")?;
    document
        .children
        .into_iter()
        .next()
        .context("it holds no element")
}

/// Moves a finished element into its parent. Of `mc:AlternateContent` only the variant for
/// current Excel remains, in place of the wrapper: the other one says the same again.
fn close(open: &mut Vec<Node>) {
    if open.len() < 2 {
        return;
    }
    let Some(node) = open.pop() else { return };
    let Some(parent) = open.last_mut() else {
        return;
    };
    if node.name != "AlternateContent" {
        parent.children.push(node);
        return;
    }
    let mut variants = node.children;
    let chosen = variants
        .iter()
        .position(|variant| variant.name == "Choice")
        .or_else(|| (!variants.is_empty()).then_some(0));
    if let Some(index) = chosen {
        parent.children.append(&mut variants[index].children);
    }
}

fn local_name(element: &BytesStart) -> String {
    String::from_utf8_lossy(element.local_name().as_ref()).into_owned()
}

fn attributes(element: &BytesStart, lenient: bool) -> Result<Vec<(String, String)>> {
    let mut found = Vec::new();
    for attribute in element.attributes() {
        let attribute = match attribute {
            Ok(attribute) => attribute,
            Err(_) if lenient => continue,
            Err(error) => return Err(error.into()),
        };
        let value = match attribute.unescape_value() {
            Ok(value) => value.into_owned(),
            Err(_) if lenient => String::from_utf8_lossy(&attribute.value).into_owned(),
            Err(error) => return Err(error.into()),
        };
        let key = String::from_utf8_lossy(attribute.key.as_ref()).into_owned();
        found.push((key, value));
    }
    Ok(found)
}

#[cfg(test)]
mod tests {
    use super::{decode_escapes, parse, parse_lenient};

    #[test]
    fn escaped_characters_are_decoded() {
        assert_eq!(decode_escapes("a_x000d__x000a_b\r\nc"), "a\nb\nc");
        assert_eq!(decode_escapes("_x005F_x0041_"), "_x0041_");
        for text in ["_x0000_s1025", "tbl_x", "_x00", "_x00ä1_", "_xD800_"] {
            assert_eq!(decode_escapes(text), text);
        }
    }

    #[test]
    fn elements_and_attributes_are_found() {
        let xml = r#"<a:x><b id="1" r:id="rId7" on="true">t&amp;<![CDATA[<u>]]></b><b id="2"/><s><b id="3"/></s></a:x>"#;
        let root = parse(xml, &["s"]).unwrap();
        assert_eq!(root.name, "x");
        let first = root.child("b").unwrap();
        assert_eq!(
            (first.attr("id"), first.relation("id")),
            (Some("1"), Some("rId7"))
        );
        assert_eq!(first.text, "t&<u>");
        assert!(first.is_set("on") && !first.is_set("off"));
        assert_eq!(root.descendants("b").len(), 2);
    }

    #[test]
    fn only_one_variant_of_alternate_content_remains() {
        let xml = "<x><mc:AlternateContent><mc:Choice><a/></mc:Choice><mc:Fallback><b/></mc:Fallback></mc:AlternateContent></x>";
        let root = parse(xml, &[]).unwrap();
        assert!(root.child("a").is_some() && root.child("b").is_none());
    }

    #[test]
    fn damage_is_an_error_and_never_a_panic() {
        for bad in [
            "",
            "<a>",
            "<a></b>",
            "</a>",
            "<a b='1' b='2'/>",
            "<a>&nope;</a>",
        ] {
            assert!(parse(bad, &[]).is_err(), "{bad}");
        }
        let deep = "<a>".repeat(100_000);
        assert!(
            parse(&deep, &[])
                .unwrap_err()
                .to_string()
                .contains("deeply")
        );
    }

    #[test]
    fn an_error_does_not_quote_the_file() {
        for bad in [
            "<a b='x&Zq7Hafen;'/>",
            "<a>&Zq7Hafen;</a>",
            "<a></Zq7Hafen>",
            "<a Zq7Hafen>",
        ] {
            let error = format!("{:?}", parse(bad, &[]).unwrap_err());
            assert!(!error.contains("Zq7"), "{error}");
        }
    }

    #[test]
    fn vml_may_be_sloppy() {
        let root = parse_lenient("<xml><div>a<br>b&nbsp;</div></p><i k=1 id='7'/></xml>").unwrap();
        assert_eq!(root.children.len(), 2);
        assert_eq!(root.children[1].attr("id"), Some("7"));
        assert!(parse_lenient("</a></b>").is_err());
    }
}
