//! What `xl/styles.xml` says about the cells and rules that refer to it.

use std::collections::HashMap;

use anyhow::{Context, Result};
use serde_json::Value;

use super::fields::Fields;
use crate::package::{Package, WORKBOOK_PART};
use crate::xml::{self, Node};

pub const GENERAL: &str = "General";

#[derive(Default)]
pub struct Styles {
    /// By the number a cell gives as its style.
    formats: Vec<CellFormat>,
    /// By the number a conditional format gives.
    differences: Vec<Option<Value>>,
    #[allow(dead_code)]
    custom: HashMap<usize, String>,
}

struct CellFormat {
    /// The cell can be edited while its sheet is protected.
    unlocked: bool,
    number_format: String,
}

impl Styles {
    pub fn read(package: &mut Package) -> Result<Self> {
        let part = package
            .relationships(WORKBOOK_PART)?
            .into_iter()
            .find(|relationship| relationship.kind == "styles" && !relationship.is_external);
        let Some(part) = part.map(|relationship| relationship.target) else {
            return Ok(Self::default());
        };
        let Some(text) = package.text(&part)? else {
            return Ok(Self::default());
        };
        let root = xml::parse(&text, &[]).with_context(|| format!("{part} is damaged"))?;
        Ok(Self::from_root(&root))
    }

    fn from_root(root: &Node) -> Self {
        let custom: HashMap<usize, String> = root
            .child("numFmts")
            .iter()
            .flat_map(|formats| formats.all("numFmt"))
            .filter_map(|format| {
                let code = xml::decode_escapes(format.attr("formatCode")?);
                Some((format.number("numFmtId")?, code))
            })
            .collect();
        let formats = root
            .child("cellXfs")
            .iter()
            .flat_map(|formats| formats.all("xf"))
            .map(|format| CellFormat {
                unlocked: format
                    .child("protection")
                    .and_then(|protection| protection.flag("locked"))
                    == Some(false),
                number_format: number_format(&custom, format.number("numFmtId").unwrap_or(0)),
            })
            .collect();
        let differences = root
            .child("dxfs")
            .iter()
            .flat_map(|formats| formats.all("dxf"))
            .map(describe_difference)
            .collect();
        Self {
            formats,
            differences,
            custom,
        }
    }

    pub fn is_unlocked(&self, style: usize) -> bool {
        self.formats
            .get(style)
            .is_some_and(|format| format.unlocked)
    }

    pub fn number_format(&self, style: usize) -> &str {
        self.formats
            .get(style)
            .map_or(GENERAL, |format| format.number_format.as_str())
    }

    /// A number format by its own id, as pivot tables give it.
    #[allow(dead_code)]
    pub fn number_format_by_id(&self, id: usize) -> String {
        number_format(&self.custom, id)
    }

    pub fn difference(&self, index: usize) -> Option<Value> {
        self.differences.get(index).cloned().flatten()
    }
}

fn number_format(custom: &HashMap<usize, String>, id: usize) -> String {
    if let Some(code) = custom.get(&id) {
        return code.clone();
    }
    let code = match id {
        0 => GENERAL,
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "mm-dd-yy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yy h:mm",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@",
        // What it looks like depends on the language of Excel.
        other => return format!("built-in {other}"),
    };
    code.to_string()
}

/// What a conditional format changes, in words. `None` when it changes nothing.
pub fn describe_difference(format: &Node) -> Option<Value> {
    let mut fields = Fields::default();
    if let Some(font) = format.child("font") {
        for (key, element) in [("bold", "b"), ("italic", "i"), ("strikethrough", "strike")] {
            if let Some(node) = font.child(element) {
                fields.set(key, node.flag("val").unwrap_or(true));
            }
        }
        if let Some(underline) = font.child("u") {
            fields.set("underline", underline.attr("val").unwrap_or("single"));
        }
        fields.text("font_color", font.child("color").map(color).as_deref());
    }
    if let Some(number_format) = format.child("numFmt") {
        fields.text("number_format", number_format.attr("formatCode"));
    }
    if let Some(fill) = format.child("fill") {
        if let Some(pattern) = fill.child("patternFill") {
            let kind = pattern.attr("patternType").filter(|kind| *kind != "solid");
            fields.text("pattern", kind);
            fields.text("fill", pattern.child("bgColor").map(color).as_deref());
            // Without a pattern Excel only shows the background.
            if kind.is_some() {
                fields.text(
                    "pattern_color",
                    pattern.child("fgColor").map(color).as_deref(),
                );
            }
        }
        let gradient: Vec<String> = fill
            .descendants("stop")
            .iter()
            .filter_map(|stop| stop.child("color"))
            .map(color)
            .collect();
        fields.list("gradient", gradient);
    }
    if let Some(border) = format.child("border") {
        let sides: Vec<String> = border
            .children
            .iter()
            .filter_map(|side| {
                let style = side.attr("style")?;
                let color = side.child("color").map(color).unwrap_or_default();
                Some(
                    format!("{} {style} {color}", side.name)
                        .trim_end()
                        .to_string(),
                )
            })
            .collect();
        fields.list("border", sides);
    }
    fields.into_option()
}

/// `#FFEB9C`, or the place in the theme with its brightness.
pub fn color(node: &Node) -> String {
    if let Some(rgb) = node.filled("rgb") {
        return match rgb.len() {
            8 if rgb.is_ascii() => match &rgb[..2] {
                "FF" | "ff" | "00" => format!("#{}", rgb[2..].to_uppercase()),
                _ => format!("#{} alpha {}", rgb[2..].to_uppercase(), &rgb[..2]),
            },
            _ => rgb.to_string(),
        };
    }
    if let Some(theme) = node.filled("theme") {
        let tint = node.attr("tint").and_then(|tint| tint.parse::<f64>().ok());
        return match tint {
            Some(tint) if tint != 0.0 => format!("theme {theme} {:+.0}%", tint * 100.0),
            _ => format!("theme {theme}"),
        };
    }
    match node.filled("indexed") {
        Some(index) => format!("indexed {index}"),
        None => "automatic".to_string(),
    }
}
