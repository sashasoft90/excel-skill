//! `shapes.json`: pictures, shapes, buttons and other controls, with the macro behind them.
//! `charts.json`: the charts, which a drawing holds as well.
//!
//! One button is described in up to four places: the drawing, the `controls` of the sheet,
//! a `ctrlProp` part and the VML drawing for older versions. They share a shape id.

use anyhow::{Context, Result};
use serde_json::Value;

use super::charts;
use super::fields::Fields;
use super::sheet::{Sheet, find_relationship};
use crate::coordinate_from_numbers;
use crate::package::{Package, Relationship};
use crate::secrets;
use crate::xml::{self, Node};

#[derive(Default)]
struct Shape {
    id: Option<usize>,
    name: String,
    kind: String,
    cells: Option<String>,
    text: String,
    macro_name: String,
    alternative_text: String,
    hidden: bool,
    is_control: bool,
    /// What only some kinds have, in the order of the file.
    more: Vec<(&'static str, Value)>,
    children: Vec<Shape>,
}

impl Shape {
    fn add(&mut self, key: &'static str, value: Option<&str>) {
        if let Some(value) = value.map(str::trim).filter(|value| !value.is_empty())
            && !self.more.iter().any(|(known, _)| *known == key)
        {
            self.more.push((key, value.into()));
        }
    }

    fn set_macro(&mut self, name: Option<&str>) {
        if let Some(name) = name.map(str::trim).filter(|name| !name.is_empty()) {
            // [0] is the workbook itself.
            self.macro_name = name.strip_prefix("[0]!").unwrap_or(name).to_string();
        }
    }

    fn find(shapes: &mut [Shape], id: usize) -> Option<&mut Shape> {
        for shape in shapes {
            if shape.id == Some(id) {
                return Some(shape);
            }
            if let Some(found) = Self::find(&mut shape.children, id) {
                return Some(found);
            }
        }
        None
    }

    /// The shape with this id, added when no other place described it.
    fn find_or_add(shapes: &mut Vec<Shape>, id: usize) -> Option<&mut Shape> {
        if Self::find(shapes, id).is_none() {
            shapes.push(Shape {
                id: Some(id),
                ..Default::default()
            });
        }
        Self::find(shapes, id)
    }

    fn into_fields(self) -> Fields {
        let mut fields = Fields::default();
        fields.text("name", Some(&self.name));
        fields.text("type", Some(&self.kind));
        fields.text("cells", self.cells.as_deref());
        fields.text("text", Some(&self.text));
        fields.text("macro", Some(&self.macro_name));
        fields.text("alternative_text", Some(&self.alternative_text));
        // Excel marks every form control as hidden in the drawing.
        fields.flag("hidden", (self.hidden && !self.is_control).then_some(true));
        for (key, value) in self.more {
            fields.set(key, value);
        }
        if !self.children.is_empty() {
            let children: Vec<Value> = self
                .children
                .into_iter()
                .map(|child| child.into_fields().into())
                .collect();
            fields.set("shapes", children);
        }
        fields
    }
}

#[derive(Default)]
pub struct Drawings {
    pub shapes: Vec<Value>,
    pub charts: Vec<Value>,
    pub has_secret: bool,
}

pub fn read(package: &mut Package, sheet: &Sheet) -> Result<Drawings> {
    let mut drawings = Drawings::default();
    let mut shapes = Vec::new();

    for part in sheet.parts("drawing") {
        let Some(text) = package.text(&part)? else {
            continue;
        };
        let root = xml::parse(&text, &[]).with_context(|| format!("{part} is damaged"))?;
        let mut reader = DrawingReader {
            relationships: package.relationships(&part)?,
            package,
            charts: Vec::new(),
            has_secret: false,
        };
        for anchor in &root.children {
            let cells = anchored_cells(anchor);
            for node in &anchor.children {
                if let Some(shape) = reader.read_shape(node, cells.as_deref())? {
                    shapes.push(shape);
                }
            }
        }
        drawings.charts.append(&mut reader.charts);
        drawings.has_secret |= reader.has_secret;
    }
    drawings.has_secret |= read_controls(package, sheet, &mut shapes)?;
    read_vml(package, sheet, &mut shapes)?;

    drawings.shapes = shapes
        .into_iter()
        .map(|shape| shape.into_fields().into())
        .collect();
    Ok(drawings)
}

struct DrawingReader<'a> {
    package: &'a mut Package,
    relationships: Vec<Relationship>,
    charts: Vec<Value>,
    has_secret: bool,
}

impl DrawingReader<'_> {
    fn read_shape(&mut self, node: &Node, cells: Option<&str>) -> Result<Option<Shape>> {
        let kind = match node.name.as_str() {
            "sp" => {
                let is_text_box = node
                    .path(&["nvSpPr", "cNvSpPr"])
                    .is_some_and(|properties| properties.is_set("txBox"));
                match node.path(&["spPr", "prstGeom"]) {
                    _ if is_text_box => "text box",
                    Some(geometry) => geometry.attr("prst").unwrap_or("shape"),
                    None => "shape",
                }
            }
            "cxnSp" => "line",
            "pic" => "picture",
            "grpSp" => "group",
            "graphicFrame" => match node.path(&["graphic", "graphicData"]) {
                Some(data) => data
                    .attr("uri")
                    .and_then(|uri| uri.rsplit('/').next())
                    .unwrap_or("graphic"),
                None => "graphic",
            },
            _ => return Ok(None),
        };
        let mut shape = Shape {
            kind: kind.to_string(),
            cells: cells.map(str::to_string),
            ..Default::default()
        };
        shape.set_macro(node.attr("macro"));

        let properties = node
            .children
            .iter()
            .filter(|child| child.name.starts_with("nv"))
            .find_map(|child| child.child("cNvPr"));
        if let Some(properties) = properties {
            shape.id = properties.number("id");
            shape.name = properties.attr("name").unwrap_or_default().to_string();
            shape.hidden = properties.is_set("hidden");
            let text = properties.attr("descr").unwrap_or_default();
            shape.alternative_text = self.clean(text);
            let link = properties
                .child("hlinkClick")
                .and_then(|link| find_relationship(&self.relationships, link.relation("id")))
                .map(|relationship| relationship.target.clone());
            if let Some(link) = link {
                let link = self.clean(&link);
                shape.add("link", Some(&link));
            }
        }
        if let Some(body) = node.child("txBody") {
            shape.text = paragraphs(body);
        }
        shape.add("text_from", node.attr("textlink"));
        if let Some(image) = node.path(&["blipFill", "blip"]) {
            let part = find_relationship(&self.relationships, image.relation("embed")).or(
                find_relationship(&self.relationships, image.relation("link")),
            );
            if let Some(part) = part {
                let target = part.target.clone();
                if part.is_external {
                    let target = self.clean(&target);
                    shape.add("image_file", Some(&target));
                } else if let Some(checksum) = self.package.checksum(&target) {
                    // The names of images change with every save, their content does not.
                    shape.add("image_crc32", Some(&format!("{checksum:08x}")));
                }
            }
        }
        let chart = node
            .path(&["graphic", "graphicData", "chart"])
            .and_then(|chart| find_relationship(&self.relationships, chart.relation("id")))
            .map(|relationship| relationship.target.clone());
        if let Some(part) = chart
            && let Some(text) = self.package.text(&part)?
        {
            let chart = xml::parse(&text, &["strCache", "numCache", "multiLvlStrCache", "lvl"])
                .with_context(|| format!("{part} is damaged"))?;
            shape.kind.clear();
            let mut fields = shape.into_fields();
            charts::describe(&mut fields, &chart);
            self.charts.push(fields.into());
            return Ok(None);
        }
        if node.name == "grpSp" {
            for child in &node.children {
                if let Some(child) = self.read_shape(child, cells)? {
                    // The cells are those of the whole group.
                    shape.children.push(Shape {
                        cells: None,
                        ..child
                    });
                }
            }
        }
        Ok(Some(shape))
    }

    fn clean(&mut self, text: &str) -> String {
        let cleaned = secrets::clean_address(text);
        self.has_secret |= cleaned.found;
        cleaned.text
    }
}

/// The text of a DrawingML body, one line for each paragraph.
pub fn paragraphs(body: &Node) -> String {
    let lines: Vec<String> = body
        .all("p")
        .map(|paragraph| {
            paragraph
                .children
                .iter()
                .map(|run| match run.name.as_str() {
                    "br" => "\n",
                    _ => run.child("t").map_or("", |text| text.text.as_str()),
                })
                .collect()
        })
        .collect();
    lines.join("\n").trim_end().to_string()
}

/// `B2:D5`, or only the first cell when the size does not follow the cells.
fn anchored_cells(anchor: &Node) -> Option<String> {
    let from = marker(anchor.child("from")?)?;
    match anchor.child("to").and_then(marker) {
        Some(to) if to != from => Some(format!("{from}:{to}")),
        _ => Some(from),
    }
}

fn marker(node: &Node) -> Option<String> {
    let number = |name| -> Option<u32> { node.child(name)?.text.trim().parse().ok() };
    cell_name(number("col")?, number("row")?)
}

/// From a column and row that count from zero.
fn cell_name(column: u32, row: u32) -> Option<String> {
    (column < 16_384 && row < 1_048_576).then(|| coordinate_from_numbers(column + 1, row + 1))
}

/// Form controls and ActiveX controls, from the sheet itself.
fn read_controls(package: &mut Package, sheet: &Sheet, shapes: &mut Vec<Shape>) -> Result<bool> {
    let mut has_secret = false;
    for control in sheet.root.descendants("control") {
        let Some(id) = control.number("shapeId") else {
            continue;
        };
        let details = sheet
            .relationship(control.relation("id"))
            .map(|relationship| relationship.target.clone());
        let details = match &details {
            Some(part) => match package.text(part)? {
                Some(text) => {
                    Some(xml::parse(&text, &[]).with_context(|| format!("{part} is damaged"))?)
                }
                None => None,
            },
            None => None,
        };
        let Some(shape) = Shape::find_or_add(shapes, id) else {
            continue;
        };
        shape.is_control = true;
        if let Some(name) = control.filled("name") {
            shape.name = name.to_string();
        }
        if let Some(properties) = control.child("controlPr") {
            shape.set_macro(properties.attr("macro"));
            shape.add("linked_cell", properties.attr("linkedCell"));
            shape.add("items_from", properties.attr("listFillRange"));
            if let Some(text) = properties.filled("altText") {
                let cleaned = secrets::clean_address(text);
                has_secret |= cleaned.found;
                shape.alternative_text = cleaned.text;
            }
            if let Some(cells) = properties.child("anchor").and_then(anchored_cells) {
                shape.cells = Some(cells);
            }
        }
        if let Some(details) = details {
            match details.name.as_str() {
                "formControlPr" => {
                    shape.kind = control_kind(details.attr("objectType").unwrap_or_default());
                    shape.set_macro(details.attr("fmlaMacro"));
                    shape.add("linked_cell", details.attr("fmlaLink"));
                    shape.add("items_from", details.attr("fmlaRange"));
                    for (key, attribute) in [
                        ("minimum", "min"),
                        ("maximum", "max"),
                        ("step", "inc"),
                        ("page", "page"),
                    ] {
                        shape.add(key, details.attr(attribute));
                    }
                }
                _ => {
                    let class = details
                        .attr("ax:classid")
                        .or(details.relation("classid"))
                        .unwrap_or_default();
                    shape.kind = format!("ActiveX {}", activex_kind(class));
                }
            }
        }
    }
    Ok(has_secret)
}

fn control_kind(object_type: &str) -> String {
    match object_type {
        "Button" => "button",
        "Checkbox" | "CheckBox" => "check box",
        "Drop" => "drop-down",
        "Edit" | "EditBox" => "edit box",
        "GBox" => "group box",
        "Label" => "label",
        "List" => "list box",
        "Pict" => "picture",
        "Radio" => "option button",
        "Scroll" => "scroll bar",
        "Spin" => "spin button",
        "" => "control",
        other => return other.to_lowercase(),
    }
    .to_string()
}

fn activex_kind(class: &str) -> &str {
    let class = class.trim_matches(['{', '}']);
    let known = [
        ("D7053240-CE69-11CD-A777-00DD01143C57", "button"),
        ("8BD21D10-EC42-11CE-9E0D-00AA006002F3", "text box"),
        ("8BD21D20-EC42-11CE-9E0D-00AA006002F3", "list box"),
        ("8BD21D30-EC42-11CE-9E0D-00AA006002F3", "combo box"),
        ("8BD21D40-EC42-11CE-9E0D-00AA006002F3", "check box"),
        ("8BD21D50-EC42-11CE-9E0D-00AA006002F3", "option button"),
        ("8BD21D60-EC42-11CE-9E0D-00AA006002F3", "toggle button"),
        ("978C9E23-D4B0-11CE-BF2D-00AA003F40D0", "label"),
        ("4C599241-6926-101B-9992-00000B65C6F9", "image"),
        ("79176FB0-B7F2-11CE-97EF-00AA006D2776", "spin button"),
        ("DFD181E0-5E2F-11CE-A449-00AA004A803D", "scroll bar"),
    ];
    known
        .iter()
        .find(|(id, _)| id.eq_ignore_ascii_case(class))
        .map_or(class, |(_, name)| name)
}

/// The drawing for older versions of Excel. Some programs write only this one.
fn read_vml(package: &mut Package, sheet: &Sheet, shapes: &mut Vec<Shape>) -> Result<()> {
    let part = sheet
        .root
        .child("legacyDrawing")
        .and_then(|drawing| sheet.relationship(drawing.relation("id")))
        .filter(|relationship| !relationship.is_external)
        .map(|relationship| relationship.target.clone());
    let Some(part) = part else { return Ok(()) };
    let Some(text) = package.text(&part)? else {
        return Ok(());
    };
    let root = xml::parse_lenient(&text).with_context(|| format!("{part} is damaged"))?;

    for node in root
        .children
        .iter()
        .flat_map(|child| match child.name.as_str() {
            "group" => child.children.iter().collect(),
            _ => vec![child],
        })
    {
        let Some(data) = node.child("ClientData") else {
            continue;
        };
        let object_type = data.attr("ObjectType").unwrap_or_default();
        // The box around a comment.
        if object_type == "Note" {
            continue;
        }
        let id = [node.attr("o:spid"), node.attr("id")]
            .into_iter()
            .flatten()
            .find_map(|id| id.rsplit_once("_s")?.1.parse().ok());
        let Some(id) = id else { continue };
        let Some(shape) = Shape::find_or_add(shapes, id) else {
            continue;
        };
        let value = |name| data.child(name).map(|child| child.text.as_str());

        shape.is_control = true;
        if shape.name.is_empty() {
            let name = node.attr("id").filter(|name| !name.starts_with("_x0000_s"));
            shape.name = name.unwrap_or_default().replace("_x0020_", " ");
        }
        // Pict is any control that is drawn as a picture; the sheet knows more about it.
        if shape.kind.is_empty() || !object_type.eq("Pict") && !shape.kind.contains("ActiveX") {
            shape.kind = control_kind(object_type);
        }
        if shape.macro_name.is_empty() {
            shape.set_macro(value("FmlaMacro"));
        }
        if shape.text.is_empty()
            && let Some(text_box) = node.child("textbox")
        {
            shape.text = visible_text(text_box);
        }
        if shape.cells.is_none() {
            shape.cells = value("Anchor").and_then(vml_cells);
        }
        for (key, name) in [
            ("linked_cell", "FmlaLink"),
            ("items_from", "FmlaRange"),
            ("minimum", "Min"),
            ("maximum", "Max"),
            ("step", "Inc"),
            ("page", "Page"),
        ] {
            shape.add(key, value(name));
        }
    }
    Ok(())
}

/// Text in HTML, where a line break in the file is only layout.
fn visible_text(node: &Node) -> String {
    fn collect(node: &Node, words: &mut Vec<String>) {
        words.extend(node.text.split_whitespace().map(str::to_string));
        for child in &node.children {
            collect(child, words);
        }
    }
    let mut words = Vec::new();
    collect(node, &mut words);
    words.join(" ")
}

/// `column, offset, row, offset` of the first corner, then of the second.
fn vml_cells(anchor: &str) -> Option<String> {
    let numbers: Vec<u32> = anchor
        .split(',')
        .map(|number| number.trim().parse())
        .collect::<Result<_, _>>()
        .ok()?;
    let [left, _, top, _, right, _, bottom, _] = numbers[..] else {
        return None;
    };
    let (from, to) = (cell_name(left, top)?, cell_name(right, bottom)?);
    Some(if from == to {
        from
    } else {
        format!("{from}:{to}")
    })
}
