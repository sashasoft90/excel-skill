//! What a chart shows: its type, its series with their cells, its titles and axes. Not how
//! it looks, and not the numbers, which it repeats from the cells.

use serde_json::Value;

use super::drawings::paragraphs;
use super::fields::Fields;
use crate::xml::Node;

/// Adds a chart part to what the drawing says about it.
pub fn describe(fields: &mut Fields, part: &Node) {
    let Some(chart) = part.child("chart") else {
        return;
    };
    if let Some(source) = part.path(&["pivotSource", "name"]) {
        // [Book.xlsx]Sheet!PivotTable1, and the name of the workbook can change.
        let name = source.text.trim();
        let name = name.rsplit_once(']').map_or(name, |(_, name)| name);
        fields.text("pivot_table", Some(name));
    }
    match chart.child("title") {
        Some(title) => describe_text(fields, "title", title),
        None => {
            let is_deleted = chart
                .child("autoTitleDeleted")
                .is_some_and(|node| node.flag("val").unwrap_or(true));
            if !is_deleted && chart.descendants("ser").len() == 1 {
                // Excel then shows the name of the series.
                fields.set("title", "(name of the series)");
            }
        }
    }
    if let Some(area) = chart.child("plotArea") {
        let (groups, axes) = match area.child("plotAreaRegion") {
            Some(region) => describe_new_plot(part, region, area),
            None => describe_plot(area),
        };
        fields.set("plots", groups);
        if !axes.is_empty() {
            fields.set("axes", axes);
        }
    }
    let legend = chart.child("legend").map(|legend| {
        let position = legend.child("legendPos").and_then(|node| node.attr("val"));
        match position.or(legend.attr("pos")).unwrap_or("r") {
            "r" => "right",
            "l" => "left",
            "t" => "top",
            "b" => "bottom",
            "tr" => "top right",
            other => other,
        }
        .to_string()
    });
    fields.text("legend", legend.as_deref());
}

/// A title is either text or the content of a cell.
fn describe_text(fields: &mut Fields, key: &str, node: &Node) {
    let Some(text) = node.child("tx") else {
        fields.set(key, "(automatic)");
        return;
    };
    if let Some(formula) = text.descendants("f").first() {
        fields.text(&format!("{key}_from"), Some(formula.text.trim()));
    } else if let Some(rich) = text.child("rich") {
        fields.text(key, Some(&paragraphs(rich)));
    } else if let Some(value) = text.descendants("v").first() {
        fields.text(key, Some(value.text.trim()));
    }
}

fn describe_plot(area: &Node) -> (Vec<Value>, Vec<Value>) {
    let axes: Vec<&Node> = area
        .children
        .iter()
        .filter(|child| matches!(child.name.as_str(), "catAx" | "valAx" | "dateAx" | "serAx"))
        .collect();
    let value_axes: Vec<Option<&str>> = axes
        .iter()
        .filter(|axis| axis.name == "valAx")
        .map(|axis| value_of(axis, "axId"))
        .collect();

    let plots = area
        .children
        .iter()
        .filter(|child| child.name.ends_with("Chart"))
        .map(|plot| {
            let mut fields = Fields::default();
            fields.text("type", plot.name.strip_suffix("Chart"));
            for (key, child) in [
                ("direction", "barDir"),
                ("grouping", "grouping"),
                ("style", "scatterStyle"),
                ("style", "radarStyle"),
                ("parts", "ofPieType"),
            ] {
                fields.text(key, value_of(plot, child));
            }
            // An XY chart has two value axes of its own; further ones are the second pair.
            let first_pair = if plot.name == "scatterChart" || plot.name == "bubbleChart" {
                2
            } else {
                1
            };
            let is_secondary = plot.all("axId").any(|axis| {
                let index = value_axes.iter().position(|id| *id == axis.attr("val"));
                index.is_some_and(|index| index >= first_pair)
            });
            fields.flag("secondary_axis", is_secondary.then_some(true));
            let series: Vec<Value> = plot.all("ser").map(describe_series).collect();
            fields.set("series", series);
            fields.into()
        })
        .collect();

    let axes = axes
        .into_iter()
        .map(|axis| {
            let mut fields = Fields::default();
            fields.set(
                "type",
                match axis.name.as_str() {
                    "catAx" => "category",
                    "dateAx" => "date",
                    "serAx" => "series",
                    _ => "value",
                },
            );
            if let Some(title) = axis.child("title") {
                describe_text(&mut fields, "title", title);
            }
            if let Some(scale) = axis.child("scaling") {
                fields.text("minimum", value_of(scale, "min"));
                fields.text("maximum", value_of(scale, "max"));
                fields.text("logarithm_base", value_of(scale, "logBase"));
                let reversed = value_of(scale, "orientation") == Some("maxMin");
                fields.flag("reversed", reversed.then_some(true));
            }
            let format = axis.child("numFmt");
            let own_format = format.filter(|format| !format.is_set("sourceLinked"));
            fields.text(
                "number_format",
                own_format.and_then(|format| format.attr("formatCode")),
            );
            let hidden = axis.child("delete").is_some_and(|node| node.is_set("val"));
            fields.flag("hidden", hidden.then_some(true));
            fields.into()
        })
        .collect();
    (plots, axes)
}

fn describe_series(series: &Node) -> Value {
    let mut fields = Fields::default();
    if series.child("tx").is_some() {
        describe_text(&mut fields, "name", series);
    }
    for (key, child) in [
        ("categories", "cat"),
        ("categories", "xVal"),
        ("values", "val"),
        ("values", "yVal"),
        ("bubble_sizes", "bubbleSize"),
    ] {
        if let Some(data) = series.child(child) {
            fields.text(key, Some(&data_source(data)));
        }
    }
    let trendlines = series.all("trendline").map(|line| {
        value_of(line, "trendlineType")
            .unwrap_or("linear")
            .to_string()
    });
    fields.list("trendlines", trendlines.collect());
    let errors = series.all("errBars").map(|bars| {
        value_of(bars, "errValType")
            .unwrap_or("fixedVal")
            .to_string()
    });
    fields.list("error_bars", errors.collect());
    let labels: Vec<String> = series
        .child("dLbls")
        .iter()
        .flat_map(|labels| &labels.children)
        .filter(|label| label.name.starts_with("show") && label.is_set("val"))
        .filter(|label| label.name != "showLeaderLines")
        .map(|label| match label.name.as_str() {
            "showVal" => "value".to_string(),
            "showCatName" => "category".to_string(),
            "showSerName" => "series".to_string(),
            "showPercent" => "percent".to_string(),
            "showLegendKey" => "legend key".to_string(),
            "showBubbleSize" => "bubble size".to_string(),
            other => other.to_string(),
        })
        .collect();
    fields.list("data_labels", labels);
    fields.into()
}

/// The cells, or the numbers where they are typed into the chart.
fn data_source(data: &Node) -> String {
    if let Some(formula) = data.descendants("f").first() {
        return formula.text.trim().to_string();
    }
    let values: Vec<&str> = data
        .descendants("v")
        .iter()
        .map(|value| value.text.as_str())
        .collect();
    format!("{{{}}}", values.join(","))
}

/// Types since Excel 2016, such as waterfall and histogram, have a format of their own.
fn describe_new_plot(part: &Node, region: &Node, area: &Node) -> (Vec<Value>, Vec<Value>) {
    let data: Vec<&Node> = part
        .child("chartData")
        .iter()
        .flat_map(|data| data.all("data"))
        .collect();
    let plots = region
        .all("series")
        .map(|series| {
            let mut described = Fields::default();
            if series.child("tx").is_some() {
                describe_text(&mut described, "name", series);
            }
            let id = value_of(series, "dataId");
            let source = data.iter().find(|data| data.attr("id") == id);
            for (key, child) in [("categories", "strDim"), ("values", "numDim")] {
                let dimension = source.and_then(|source| source.child(child));
                fields_from(&mut described, key, dimension);
            }
            let mut fields = Fields::default();
            fields.text("type", series.attr("layoutId"));
            fields.flag("hidden", series.is_set("hidden").then_some(true));
            fields.set("series", vec![Value::from(described)]);
            fields.into()
        })
        .collect();
    let axes = area
        .all("axis")
        .map(|axis| {
            let mut fields = Fields::default();
            let is_category = axis.child("catScaling").is_some();
            fields.set("type", if is_category { "category" } else { "value" });
            if let Some(title) = axis.child("title") {
                describe_text(&mut fields, "title", title);
            }
            if let Some(scale) = axis.child("valScaling") {
                fields.text(
                    "minimum",
                    scale.attr("min").filter(|value| *value != "auto"),
                );
                fields.text(
                    "maximum",
                    scale.attr("max").filter(|value| *value != "auto"),
                );
            }
            fields.flag("hidden", axis.is_set("hidden").then_some(true));
            fields.into()
        })
        .collect();
    (plots, axes)
}

fn fields_from(fields: &mut Fields, key: &str, dimension: Option<&Node>) {
    let formula = dimension.and_then(|dimension| dimension.child("f"));
    fields.text(key, formula.map(|formula| formula.text.trim()));
}

fn value_of<'a>(node: &'a Node, child: &str) -> Option<&'a str> {
    node.child(child)?.attr("val")
}

#[cfg(test)]
mod tests {
    use serde_json::{Value, json};

    use super::{Fields, describe};
    use crate::xml::parse;

    fn described(xml: &str) -> Value {
        let mut fields = Fields::default();
        describe(&mut fields, &parse(xml, &[]).unwrap());
        fields.into()
    }

    #[test]
    fn a_chart_since_excel_2016_is_described() {
        let xml = r#"<cx:chartSpace><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f>S!$A$2:$A$5</cx:f></cx:strDim>
            <cx:numDim type="val"><cx:f>S!$B$2:$B$5</cx:f></cx:numDim></cx:data></cx:chartData>
            <cx:chart><cx:title pos="t"><cx:tx><cx:txData><cx:v>Steps</cx:v></cx:txData></cx:tx></cx:title>
            <cx:plotArea><cx:plotAreaRegion><cx:series layoutId="waterfall"><cx:tx><cx:txData><cx:f>S!$B$1</cx:f><cx:v>x</cx:v></cx:txData></cx:tx>
            <cx:dataId val="0"/></cx:series></cx:plotAreaRegion><cx:axis id="0"><cx:catScaling/></cx:axis><cx:axis id="1" hidden="1"><cx:valScaling max="9" min="auto"/></cx:axis></cx:plotArea>
            <cx:legend pos="t"/></cx:chart></cx:chartSpace>"#;
        assert_eq!(
            described(xml),
            json!({
                "title": "Steps",
                "plots": [{"type": "waterfall", "series": [
                    {"name_from": "S!$B$1", "categories": "S!$A$2:$A$5", "values": "S!$B$2:$B$5"}]}],
                "axes": [{"type": "category"}, {"type": "value", "maximum": "9", "hidden": true}],
                "legend": "top"
            })
        );
    }

    #[test]
    fn a_chart_without_cells_and_of_a_pivot_table_is_described() {
        let xml = r#"<chartSpace><pivotSource><name>[Book 1.xlsx]Pivot!PivotTable1</name></pivotSource><chart>
            <autoTitleDeleted val="1"/><plotArea><pieChart><ser><tx><v>Share</v></tx><val><numLit><pt><v>1</v></pt><pt><v>2</v></pt></numLit></val></ser></pieChart></plotArea>
            </chart></chartSpace>"#;
        assert_eq!(
            described(xml),
            json!({
                "pivot_table": "Pivot!PivotTable1",
                "plots": [{"type": "pie", "series": [{"name": "Share", "values": "{1,2}"}]}]
            })
        );
        assert_eq!(described("<chartSpace/>"), json!({}));
    }
}
