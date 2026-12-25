//! `connections.json`: where a workbook gets its data, from `xl/connections.xml` and the
//! links to other workbooks. Every value passes `secrets` on its way out.

use std::collections::BTreeMap;

use anyhow::{Context, Result};
use serde_json::Value;

use super::fields::Fields;
use crate::package::{Package, WORKBOOK_PART};
use crate::secrets::{self, SAVED};
use crate::xml::{self, Node};

#[derive(Default)]
pub struct Connections {
    pub entries: Vec<Value>,
    /// The names of those that hold a saved password or token.
    pub with_secret: Vec<String>,
    /// Names by id, for the pivot tables that use them.
    pub names: BTreeMap<usize, String>,
}

pub fn read(package: &mut Package) -> Result<Connections> {
    let mut connections = Connections::default();
    let parts: Vec<String> = package
        .relationships(WORKBOOK_PART)?
        .into_iter()
        .filter(|relationship| relationship.kind == "connections" && !relationship.is_external)
        .map(|relationship| relationship.target)
        .collect();

    for part in parts {
        let Some(text) = package.text(&part)? else {
            continue;
        };
        let root = xml::parse(&text, &[]).with_context(|| format!("{part} is damaged"))?;
        for connection in root.all("connection") {
            let mut reader = ConnectionReader::default();
            let entry = reader.read(connection);
            let name = secrets::clean_text(connection.attr("name").unwrap_or_default()).text;
            if reader.found {
                connections.with_secret.push(name.clone());
            }
            if let Some(id) = connection.number("id") {
                connections.names.insert(id, name);
            }
            connections.entries.push(entry);
        }
    }
    Ok(connections)
}

/// The other workbooks and programs that formulas refer to as `[1]`, `[2]` and so on.
pub fn read_external_links(package: &mut Package) -> Result<(Vec<Value>, bool)> {
    let mut links = Vec::new();
    let mut found = false;
    let book = package.text(WORKBOOK_PART)?.unwrap_or_default();
    let book = xml::parse(&book, &[]).context("xl/workbook.xml is damaged")?;
    let relationships = package.relationships(WORKBOOK_PART)?;

    for reference in book.descendants("externalReference") {
        let part = relationships
            .iter()
            .find(|relationship| Some(relationship.id.as_str()) == reference.relation("id"))
            .map(|relationship| relationship.target.as_str());
        // A missing one keeps its place, because formulas count.
        let mut fields = Fields::default();
        fields.set("index", links.len() + 1);
        if let Some(part) = part
            && let Some(text) = package.text(part)?
        {
            let link =
                xml::parse(&text, &["sheetData"]).with_context(|| format!("{part} is damaged"))?;
            if let Some(kind) = link.children.iter().find(|child| child.name != "extLst") {
                fields.set(
                    "type",
                    match kind.name.as_str() {
                        "externalBook" => "workbook",
                        "ddeLink" => "DDE",
                        "oleLink" => "OLE",
                        other => other,
                    },
                );
                // DDE names a program and a topic instead of a file.
                for (key, attribute) in [("program", "ddeService"), ("topic", "ddeTopic")] {
                    if let Some(value) = kind.filled(attribute) {
                        let cleaned = secrets::clean_text(value);
                        found |= cleaned.found;
                        fields.set(key, cleaned.text);
                    }
                }
                let target = package
                    .relationships(part)?
                    .into_iter()
                    .find(|relationship| Some(relationship.id.as_str()) == kind.relation("id"));
                if let Some(target) = target {
                    let cleaned = secrets::clean_address(&target.target);
                    found |= cleaned.found;
                    fields.set("target", cleaned.text);
                }
            }
        }
        links.push(fields.into());
    }
    Ok((links, found))
}

#[derive(Default)]
struct ConnectionReader {
    found: bool,
}

impl ConnectionReader {
    fn clean(&mut self, text: &str) -> String {
        let cleaned = secrets::clean_text(text);
        self.found |= cleaned.found;
        cleaned.text
    }

    /// A command may be a page of SQL, so each line is a line in the diff.
    fn command(&mut self, fields: &mut Fields, key: &str, node: &Node, attribute: &str) {
        if let Some(command) = node.filled(attribute) {
            let command = self.clean(command);
            fields.set(key, command.lines().map(str::trim_end).collect::<Vec<_>>());
        }
    }

    fn text(&mut self, fields: &mut Fields, key: &str, node: &Node, attribute: &str) {
        if let Some(value) = node.filled(attribute) {
            let value = self.clean(value);
            fields.set(key, value);
        }
    }

    fn connection_string(&mut self, fields: &mut Fields, key: &str, text: Option<&str>) {
        let Some(text) = text.filter(|text| !text.is_empty()) else {
            return;
        };
        let (settings, found) = secrets::clean_connection_string(text);
        self.found |= found;
        fields.set(key, settings);
    }

    fn read(&mut self, connection: &Node) -> Value {
        let mut fields = Fields::default();
        self.text(&mut fields, "name", connection, "name");
        self.text(&mut fields, "description", connection, "description");
        fields.text("type", connection.attr("type").map(connection_type));

        for node in connection.children.iter().flat_map(|child| {
            // Kinds newer than Excel 2007 are in an extension.
            let extension = child.name == "extLst";
            let inner = match extension {
                true => child.descendants("connection"),
                false => Vec::new(),
            };
            let inner = inner.into_iter().flat_map(|node| &node.children);
            inner.chain((!extension).then_some(child))
        }) {
            self.read_source(&mut fields, node);
        }

        self.text(&mut fields, "source_file", connection, "sourceFile");
        self.text(&mut fields, "connection_file", connection, "odcFile");
        fields.flag(
            "only_use_connection_file",
            connection.flag("onlyUseConnectionFile"),
        );
        fields.flag("save_password", connection.flag("savePassword"));
        fields.text(
            "credentials",
            connection
                .attr("credentials")
                .filter(|value| matches!(*value, "integrated" | "none" | "stored" | "prompt")),
        );
        if connection.filled("singleSignOnId").is_some() {
            fields.set("single_sign_on", true);
        }
        fields.flag("refresh_on_open", connection.flag("refreshOnLoad"));
        fields.number(
            "refresh_every_minutes",
            connection.number("interval").filter(|n| *n > 0),
        );
        fields.flag("refresh_in_background", connection.flag("background"));
        fields.flag("keep_alive", connection.flag("keepAlive"));
        fields.flag("save_data", connection.flag("saveData"));
        fields.flag("deleted", connection.flag("deleted"));
        fields.into()
    }

    fn read_source(&mut self, fields: &mut Fields, node: &Node) {
        match node.name.as_str() {
            "dbPr" | "oledbPr" | "dataFeedPr" => {
                self.connection_string(fields, "connection", node.attr("connection"));
                self.command(fields, "command", node, "command");
                self.command(fields, "server_command", node, "serverCommand");
                fields.text("command_type", node.attr("commandType").map(command_type));
                if let Some(command) = node.child("dbCommand") {
                    self.command(fields, "command", command, "text");
                }
                let tables: Vec<String> = node
                    .descendants("dbTable")
                    .iter()
                    .filter_map(|table| table.attr("name"))
                    .map(|name| self.clean(name))
                    .collect();
                fields.list("tables", tables);
            }
            "olapPr" => {
                fields.flag("local_cube", node.flag("local"));
                let local = node.attr("localConnection");
                self.connection_string(fields, "local_connection", local);
                fields.number("drill_through_rows", node.number("rowDrillCount"));
            }
            "webPr" => {
                self.text(fields, "url", node, "url");
                self.text(fields, "post", node, "post");
                self.text(fields, "edit_page", node, "editPage");
                fields.flag("xml", node.flag("xml"));
                fields.flag("source_data", node.flag("sourceData"));
                fields.text("html_format", node.attr("htmlFormat"));
                let tables: Vec<String> = node
                    .child("tables")
                    .iter()
                    .flat_map(|tables| &tables.children)
                    .filter_map(|table| table.attr("v"))
                    .map(|table| self.clean(table))
                    .collect();
                fields.list("tables", tables);
            }
            "textPr" | "modelTextPr" => {
                self.text(fields, "source_file", node, "sourceFile");
                for (key, attribute) in [
                    ("file_type", "fileType"),
                    ("code_page", "codePage"),
                    ("first_row", "firstRow"),
                    ("delimiter", "delimiter"),
                    ("decimal", "decimal"),
                    ("thousands", "thousands"),
                    ("qualifier", "qualifier"),
                ] {
                    fields.text(key, node.attr(attribute));
                }
                for attribute in [
                    "tab",
                    "space",
                    "comma",
                    "semicolon",
                    "consecutive",
                    "delimited",
                ] {
                    fields.flag(attribute, node.flag(attribute));
                }
                let columns: Vec<&str> = node
                    .descendants("textField")
                    .iter()
                    .map(|field| field.attr("type").unwrap_or("general"))
                    .collect();
                if !columns.is_empty() {
                    fields.set("columns", columns);
                }
            }
            "rangePr" => self.text(fields, "range", node, "sourceName"),
            "parameters" => {
                let parameters: Vec<Value> = node
                    .all("parameter")
                    .map(|parameter| self.read_parameter(parameter))
                    .collect();
                fields.set("parameters", parameters);
            }
            _ => {}
        }
    }

    fn read_parameter(&mut self, parameter: &Node) -> Value {
        let mut fields = Fields::default();
        self.text(&mut fields, "name", parameter, "name");
        self.text(&mut fields, "prompt", parameter, "prompt");
        fields.text("type", parameter.attr("parameterType"));
        fields.text("cell", parameter.attr("cell"));
        fields.flag("refresh_on_change", parameter.flag("refreshOnChange"));
        let is_secret = ["name", "prompt"]
            .iter()
            .filter_map(|key| parameter.attr(key))
            .any(secrets::names_a_secret);
        for attribute in ["boolean", "double", "integer", "string"] {
            match parameter.filled(attribute) {
                Some(_) if is_secret => {
                    self.found = true;
                    fields.set("value", SAVED);
                }
                Some(_) => self.text(&mut fields, "value", parameter, attribute),
                None => {}
            }
        }
        fields.into()
    }
}

fn connection_type(code: &str) -> &str {
    match code {
        "1" => "ODBC",
        "2" => "DAO",
        "3" => "file",
        "4" => "web",
        "5" => "OLE DB",
        "6" => "text",
        "7" => "ADO",
        "8" => "DSP",
        "100" => "data model",
        "101" => "data feed",
        "102" => "range",
        "103" => "text in the data model",
        other => other,
    }
}

fn command_type(code: &str) -> &str {
    match code {
        "1" => "cube",
        "2" => "SQL",
        "3" => "table",
        "4" => "default",
        "5" => "list",
        other => other,
    }
}

/// The whole file, or `None` when the workbook gets its data from nowhere else.
pub fn document(connections: Vec<Value>, external_links: Vec<Value>) -> Option<Value> {
    let mut document = Fields::default();
    if !connections.is_empty() {
        document.set("connections", connections);
    }
    if !external_links.is_empty() {
        document.set("external_links", external_links);
    }
    document.into_option()
}
