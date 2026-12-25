//! `conditional_formats.json` and `validations.json` of a sheet.

use serde_json::Value;

use super::fields::Fields;
use super::layout::comparison;
use super::styles::{Styles, color, describe_difference};
use crate::xml::{Node, decode_escapes};

/// The rules in the order Excel applies them. Their numbers are left out, because a new
/// rule renumbers all others.
pub fn read_conditional_formats(root: &Node, styles: &Styles) -> Vec<Value> {
    let mut rules: Vec<(i64, Option<String>, Fields)> = Vec::new();
    let mut extensions: Vec<(String, Value)> = Vec::new();

    for (group, rule) in root
        .descendants("conditionalFormatting")
        .into_iter()
        .flat_map(|group| group.all("cfRule").map(move |rule| (group, rule)))
    {
        // What Excel 2010 added is either a rule of its own, with a priority, or more about
        // an older rule, with the id that one names.
        let id = rule.attr("id").map(str::to_string);
        if rule.attr("priority").is_none()
            && let Some(id) = id
        {
            if let Some(more) = describe_rule(group, rule, styles, true).into_option() {
                extensions.push((id, more));
            }
            continue;
        }
        let priority = rule.attr("priority").and_then(|text| text.parse().ok());
        let extended_by = rule
            .descendants("id")
            .first()
            .map(|id| id.text.trim().to_string());
        rules.push((
            priority.unwrap_or(i64::MAX),
            extended_by,
            describe_rule(group, rule, styles, false),
        ));
    }

    rules.sort_by_key(|(priority, _, _)| *priority);
    rules
        .into_iter()
        .map(|(_, extended_by, mut fields)| {
            let more = extensions
                .iter()
                .find(|(id, _)| Some(id) == extended_by.as_ref());
            if let Some((_, more)) = more {
                fields.set("since_excel_2010", more.clone());
            }
            fields.into()
        })
        .collect()
}

fn describe_rule(group: &Node, rule: &Node, styles: &Styles, is_extension: bool) -> Fields {
    let mut fields = Fields::default();
    if !is_extension {
        fields.text("range", range_of(group));
        fields.text("type", rule.attr("type"));
    }
    fields.text("operator", rule.attr("operator").map(comparison));
    fields.list("formulas", formulas(rule, &["formula", "f"]));
    fields.text("text", rule.attr("text"));
    fields.text("period", rule.attr("timePeriod"));
    fields.number("rank", rule.number("rank"));
    for (key, attribute) in [
        ("percent", "percent"),
        ("bottom", "bottom"),
        ("above_average", "aboveAverage"),
        ("or_equal_to_average", "equalAverage"),
        ("stop_if_true", "stopIfTrue"),
    ] {
        fields.flag(key, rule.flag(attribute));
    }
    fields.number("standard_deviations", rule.number("stdDev"));

    if let Some(scale) = rule.child("colorScale") {
        let thresholds = scale.all("cfvo").map(threshold);
        let colors = scale.all("color").map(color);
        let steps = thresholds
            .zip(colors)
            .map(|(threshold, color)| format!("{threshold}: {color}"));
        fields.list("color_scale", steps.collect());
    }
    if let Some(bar) = rule.child("dataBar") {
        let mut described = Fields::default();
        described.list("from_to", bar.all("cfvo").map(threshold).collect());
        for (key, element) in [
            ("color", "color"),
            ("fill", "fillColor"),
            ("border", "borderColor"),
            ("negative_fill", "negativeFillColor"),
            ("negative_border", "negativeBorderColor"),
            ("axis", "axisColor"),
        ] {
            described.text(key, bar.child(element).map(color).as_deref());
        }
        described.flag("show_value", bar.flag("showValue"));
        described.flag("gradient", bar.flag("gradient"));
        described.text("direction", bar.attr("direction"));
        described.text("axis_position", bar.attr("axisPosition"));
        described.number("minimum_length", bar.number("minLength"));
        described.number("maximum_length", bar.number("maxLength"));
        fields.set("data_bar", Value::from(described));
    }
    if let Some(set) = rule.child("iconSet") {
        let mut described = Fields::default();
        described.set("icons", set.attr("iconSet").unwrap_or("3TrafficLights1"));
        described.list("from", set.all("cfvo").map(threshold).collect());
        let own_icons = set.all("cfIcon").map(|icon| {
            let part = |name| icon.attr(name).unwrap_or_default();
            format!("{} {}", part("iconSet"), part("iconId"))
        });
        described.list("own_icons", own_icons.collect());
        described.flag("reversed", set.flag("reverse"));
        described.flag("show_value", set.flag("showValue"));
        fields.set("icon_set", Value::from(described));
    }

    let format = match rule.child("dxf") {
        Some(format) => describe_difference(format),
        None => rule
            .number("dxfId")
            .and_then(|index| styles.difference(index)),
    };
    if let Some(format) = format {
        fields.set("format", format);
    }
    fields
}

/// `percent 33`, `min`, `formula $A$1`.
fn threshold(node: &Node) -> String {
    let value = match node.child("f") {
        Some(formula) => formula.text.as_str(),
        None => node.attr("val").unwrap_or_default(),
    };
    let kind = node.attr("type").unwrap_or_default();
    let sign = match node.flag("gte") {
        Some(false) => "> ",
        _ => "",
    };
    // For the smallest and largest value Excel keeps a number that means nothing.
    match kind {
        "min" | "max" | "autoMin" | "autoMax" => kind.to_string(),
        _ => format!("{sign}{kind} {value}").trim_end().to_string(),
    }
}

/// The cells a rule applies to: an attribute, in extensions an element.
fn range_of(node: &Node) -> Option<&str> {
    node.attr("sqref")
        .or_else(|| node.child("sqref").map(|range| range.text.trim()))
}

/// The formulas in elements of these names. An extension wraps each in one more element.
fn formulas(node: &Node, names: &[&str]) -> Vec<String> {
    node.children
        .iter()
        .filter(|child| names.contains(&child.name.as_str()))
        .map(|child| child.child("f").map_or(&child.text, |inner| &inner.text))
        .map(|text| decode_escapes(text.trim()))
        .filter(|text| !text.is_empty())
        .collect()
}

pub fn read_validations(root: &Node) -> Vec<Value> {
    root.descendants("dataValidation")
        .into_iter()
        .map(|rule| {
            let mut fields = Fields::default();
            let kind = rule.attr("type").unwrap_or("none");
            fields.text("range", range_of(rule));
            fields.text("type", Some(kind));
            if !matches!(kind, "none" | "list" | "custom") {
                let operator = rule.attr("operator").unwrap_or("between");
                fields.text("operator", Some(comparison(operator)));
            }
            fields.list("values", formulas(rule, &["formula1", "formula2"]));
            fields.set("allow_blank", rule.is_set("allowBlank"));
            // The attribute means the opposite of its name.
            if kind == "list" {
                fields.set("drop_down", !rule.is_set("showDropDown"));
            }
            // Without this the rule accepts everything.
            fields.set("reports_errors", rule.is_set("showErrorMessage"));
            fields.text("error_style", rule.attr("errorStyle"));
            fields.text("error_title", rule.attr("errorTitle"));
            fields.text("error", rule.attr("error"));
            if rule.filled("prompt").is_some() || rule.filled("promptTitle").is_some() {
                fields.set("shows_prompt", rule.is_set("showInputMessage"));
            }
            fields.text("prompt_title", rule.attr("promptTitle"));
            fields.text("prompt", rule.attr("prompt"));
            fields.into()
        })
        .collect()
}
