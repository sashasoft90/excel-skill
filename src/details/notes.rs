//! `links.json` and `comments.json` of a sheet.

use std::collections::{BTreeMap, HashMap};

use anyhow::{Context, Result};
use serde_json::Value;

use super::fields::Fields;
use super::sheet::Sheet;
use crate::package::{Package, WORKBOOK_PART};
use crate::ranges::start_of;
use crate::secrets;
use crate::xml::{self, Node};

/// Every link of the sheet, and whether one holds a password or token.
pub fn read_links(sheet: &Sheet) -> (Vec<Value>, bool) {
    let mut found = false;
    let mut links: Vec<_> = sheet
        .root
        .child("hyperlinks")
        .iter()
        .flat_map(|links| links.all("hyperlink"))
        .map(|link| {
            let cell = link.attr("ref").unwrap_or_default();
            let target = sheet
                .relationship(link.relation("id"))
                .map(|relationship| relationship.target.as_str());
            let mut fields = Fields::default();
            fields.set("cell", cell);
            for (key, value) in [
                ("target", target),
                ("place", link.attr("location")),
                ("text", link.attr("display")),
                ("tooltip", link.attr("tooltip")),
            ] {
                if let Some(value) = value {
                    let cleaned = secrets::clean_address(value);
                    found |= cleaned.found;
                    fields.text(key, Some(&cleaned.text));
                }
            }
            (start_of(cell), Value::from(fields))
        })
        .collect();
    links.sort_by_key(|(position, _)| *position);
    (links.into_iter().map(|(_, link)| link).collect(), found)
}

/// Display names of the people who take part in threaded comments, by id.
pub fn read_people(package: &mut Package) -> Result<HashMap<String, String>> {
    let mut people = HashMap::new();
    for relationship in package.relationships(WORKBOOK_PART)? {
        if relationship.kind != "person" || relationship.is_external {
            continue;
        }
        let part = relationship.target;
        let Some(text) = package.text(&part)? else {
            continue;
        };
        let root = xml::parse(&text, &[]).with_context(|| format!("{part} is damaged"))?;
        for person in root.all("person") {
            if let (Some(id), Some(name)) = (person.attr("id"), person.attr("displayName")) {
                people.insert(id.to_string(), name.to_string());
            }
        }
    }
    Ok(people)
}

pub fn read_comments(
    package: &mut Package,
    sheet: &Sheet,
    people: &HashMap<String, String>,
) -> Result<Vec<Value>> {
    let mut threads: BTreeMap<String, Thread> = BTreeMap::new();
    for part in sheet.parts("threadedComment") {
        let Some(text) = package.text(&part)? else {
            continue;
        };
        let root = xml::parse(&text, &[]).with_context(|| format!("{part} is damaged"))?;
        for comment in root.all("threadedComment") {
            let cell = comment.attr("ref").unwrap_or_default().to_string();
            let thread = threads.entry(cell).or_default();
            thread.resolved |= comment.is_set("done");
            let mut fields = Fields::default();
            let author = comment.attr("personId").and_then(|id| people.get(id));
            fields.text("author", author.map(String::as_str));
            fields.set(
                "text",
                comment
                    .child("text")
                    .map_or(String::new(), |text| xml::decode_escapes(text.text.trim())),
            );
            thread.replies.push(fields.into());
        }
    }

    let mut comments = Vec::new();
    for part in sheet.parts("comments") {
        let Some(text) = package.text(&part)? else {
            continue;
        };
        let root = xml::parse(&text, &[]).with_context(|| format!("{part} is damaged"))?;
        let authors: Vec<&str> = root
            .child("authors")
            .iter()
            .flat_map(|authors| authors.all("author"))
            .map(|author| author.text.as_str())
            .collect();
        for comment in root.descendants("comment") {
            let cell = comment.attr("ref").unwrap_or_default();
            // For older versions of Excel a thread is there a second time, as a note.
            if threads.contains_key(cell) {
                continue;
            }
            let mut fields = Fields::default();
            fields.set("cell", cell);
            let author = comment.number("authorId").and_then(|id| authors.get(id));
            fields.text("author", author.copied());
            let text = comment.child("text").map(rich_text).unwrap_or_default();
            fields.set("text", xml::decode_escapes(&text).trim());
            comments.push((start_of(cell), Value::from(fields)));
        }
    }
    for (cell, thread) in threads {
        let mut fields = Fields::default();
        fields.set("cell", cell.as_str());
        fields.flag("resolved", thread.resolved.then_some(true));
        fields.set("thread", thread.replies);
        comments.push((start_of(&cell), fields.into()));
    }
    comments.sort_by_key(|(position, _)| *position);
    Ok(comments.into_iter().map(|(_, comment)| comment).collect())
}

#[derive(Default)]
struct Thread {
    resolved: bool,
    replies: Vec<Value>,
}

/// The text of a string item, without the reading aid of Japanese text.
fn rich_text(node: &Node) -> String {
    node.children
        .iter()
        .map(|child| match child.name.as_str() {
            "t" => child.text.clone(),
            "r" => child
                .child("t")
                .map_or(String::new(), |text| text.text.clone()),
            _ => String::new(),
        })
        .collect()
}
