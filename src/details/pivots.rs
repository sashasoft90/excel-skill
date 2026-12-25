//! `pivot_tables.json`: how a pivot table is built. Its values are not part of it; they
//! are in `data.json` like all others.

use std::collections::BTreeMap;

use anyhow::{Context, Result};
use serde_json::{Map, Value};

use super::fields::Fields;
use super::layout::{comparison, filter_conditions};
use super::sheet::Sheet;
use super::styles::Styles;
use crate::package::Package;
use crate::secrets;
use crate::xml::{self, Node, decode_escapes};

/// Stands for the values themselves where fields are arranged.
const VALUES: &str = "(values)";

pub fn read(
    package: &mut Package,
    sheet: &Sheet,
    styles: &Styles,
    connections: &BTreeMap<usize, String>,
) -> Result<Vec<Value>> {
    let mut tables = Vec::new();
    for part in sheet.parts("pivotTable") {
        let Some(text) = package.text(&part)? else {
            continue;
        };
        let skip = ["rowItems", "colItems", "formats"];
        let table = xml::parse(&text, &skip).with_context(|| format!("{part} is damaged"))?;
        let cache_part = package
            .relationships(&part)?
            .into_iter()
            .find(|relationship| relationship.kind == "pivotCacheDefinition");
        let cache = match cache_part {
            Some(cache) => match package.text(&cache.target)? {
                Some(text) => xml::parse(&text, &[])
                    .with_context(|| format!("{} is damaged", cache.target))?,
                None => Node::default(),
            },
            None => Node::default(),
        };
        tables.push(describe(&table, &cache, styles, connections));
    }
    Ok(tables)
}

struct CacheField {
    name: String,
    /// The values a field can have, as far as the table refers to them.
    items: Vec<String>,
}

fn describe(
    table: &Node,
    cache: &Node,
    styles: &Styles,
    connections: &BTreeMap<usize, String>,
) -> Value {
    let fields: Vec<CacheField> = cache
        .child("cacheFields")
        .iter()
        .flat_map(|fields| fields.all("cacheField"))
        .map(|field| {
            // The names of groups take the place of the values they are made of.
            let items = field
                .path(&["fieldGroup", "groupItems"])
                .or(field.child("sharedItems"));
            CacheField {
                name: decode_escapes(field.attr("name").unwrap_or_default()),
                items: items
                    .iter()
                    .flat_map(|items| &items.children)
                    .map(item_text)
                    .collect(),
            }
        })
        .collect();
    let field_name = |index: i64| match usize::try_from(index) {
        Ok(index) => match fields.get(index) {
            Some(field) => field.name.clone(),
            None => format!("field {index}"),
        },
        Err(_) => VALUES.to_string(),
    };
    let item_name = |field: usize, item: &Node| -> String {
        // A caption somebody typed over the value.
        if let Some(caption) = item.filled("n") {
            return decode_escapes(caption);
        }
        let shared = item
            .number("x")
            .and_then(|x| fields.get(field)?.items.get(x));
        shared.cloned().unwrap_or_else(|| "?".to_string())
    };

    let mut described = Fields::default();
    described.text("name", table.attr("name"));
    described.text(
        "range",
        table
            .child("location")
            .and_then(|location| location.attr("ref")),
    );
    if let Some(source) = cache.child("cacheSource") {
        described.set("source", describe_source(source, connections));
    }
    described.flag(
        "refresh_on_open",
        cache.is_set("refreshOnLoad").then_some(true),
    );

    for (key, list) in [("rows", "rowFields"), ("columns", "colFields")] {
        let names = table
            .child(list)
            .iter()
            .flat_map(|list| list.all("field"))
            .map(|field| field_name(signed(field, "x").unwrap_or(0)))
            .collect();
        described.list(key, names);
    }

    let pivot_fields: Vec<&Node> = table
        .child("pivotFields")
        .iter()
        .flat_map(|fields| fields.all("pivotField"))
        .collect();
    let filters: Vec<Value> = table
        .child("pageFields")
        .iter()
        .flat_map(|filters| filters.all("pageField"))
        .map(|filter| {
            let index = signed(filter, "fld").unwrap_or(0);
            let mut described = Fields::default();
            described.set("field", field_name(index));
            let selected = usize::try_from(index).ok().and_then(|index| {
                let items = pivot_fields.get(index)?.child("items")?;
                let item = items.children.get(filter.number("item")?)?;
                Some(item_name(index, item))
            });
            // The data model names the selected item itself.
            let selected = selected.or(filter.filled("name").map(decode_escapes));
            described.text("selected", selected.as_deref());
            described.into()
        })
        .collect();
    if !filters.is_empty() {
        described.set("filters", filters);
    }

    let values: Vec<Value> = table
        .child("dataFields")
        .iter()
        .flat_map(|values| values.all("dataField"))
        .map(|value| {
            let mut described = Fields::default();
            described.text("name", value.attr("name"));
            described.set("field", field_name(signed(value, "fld").unwrap_or(0)));
            described.set("function", value.attr("subtotal").unwrap_or("sum"));
            if let Some(shown) = value.filled("showDataAs").filter(|kind| *kind != "normal") {
                described.set("show_as", shown);
                described.set(
                    "base_field",
                    field_name(signed(value, "baseField").unwrap_or(0)),
                );
            } else if let Some(shown) = value
                .descendants("dataField")
                .first()
                .and_then(|extension| extension.filled("pivotShowAs"))
            {
                described.set("show_as", shown);
            }
            if let Some(format) = value.number("numFmtId") {
                described.set("number_format", styles.number_format_by_id(format));
            }
            described.into()
        })
        .collect();
    if !values.is_empty() {
        described.set("values", values);
    }

    describe_fields(&mut described, &pivot_fields, &field_name, &item_name);

    let conditions: Vec<Value> = table
        .child("filters")
        .iter()
        .flat_map(|filters| filters.all("filter"))
        .map(|filter| describe_condition(filter, &field_name))
        .collect();
    if !conditions.is_empty() {
        described.set("conditions", conditions);
    }

    let mut formulas = Map::new();
    let mut groups = Map::new();
    for (index, field) in cache.descendants("cacheField").into_iter().enumerate() {
        if let Some(formula) = field.filled("formula") {
            formulas.insert(field_name(index as i64), decode_escapes(formula).into());
        }
        if let Some(group) = field.path(&["fieldGroup", "rangePr"]) {
            let by = group.attr("groupBy").unwrap_or("range");
            let step = group.filled("groupInterval").map(|step| format!(" {step}"));
            groups.insert(
                field_name(index as i64),
                format!("{by}{}", step.unwrap_or_default()).into(),
            );
        }
    }
    for item in cache.descendants("calculatedItem") {
        if let Some(formula) = item.filled("formula") {
            let field = field_name(signed(item, "field").unwrap_or(0));
            let name = format!("item {} of {field}", formulas.len() + 1);
            formulas.insert(name, decode_escapes(formula).into());
        }
    }
    if !formulas.is_empty() {
        described.set("calculated", formulas);
    }
    if !groups.is_empty() {
        described.set("grouped_by", groups);
    }

    described.text(
        "layout",
        Some(match (table.flag("compact"), table.flag("outline")) {
            (Some(false), Some(true)) => "outline",
            (Some(false), _) => "tabular",
            _ => "compact",
        }),
    );
    for (key, attribute) in [
        ("grand_totals_for_rows", "rowGrandTotals"),
        ("grand_totals_for_columns", "colGrandTotals"),
    ] {
        described.flag(key, table.flag(attribute).filter(|shown| !shown));
    }
    let style = table.child("pivotTableStyleInfo");
    described.text("style", style.and_then(|style| style.attr("name")));
    described.into()
}

/// What is set for single fields: hidden items, order, captions, subtotals.
fn describe_fields(
    described: &mut Fields,
    pivot_fields: &[&Node],
    field_name: &dyn Fn(i64) -> String,
    item_name: &dyn Fn(usize, &Node) -> String,
) {
    let mut hidden = Map::new();
    let mut captions = Map::new();
    let mut sorted = Map::new();
    let mut without_subtotals = Vec::new();

    for (index, field) in pivot_fields.iter().enumerate() {
        let name = field_name(index as i64);
        let items: Vec<String> = field
            .child("items")
            .iter()
            .flat_map(|items| items.all("item"))
            .filter(|item| item.is_set("h"))
            .map(|item| item_name(index, item))
            .collect();
        if !items.is_empty() {
            hidden.insert(name.clone(), items.into());
        }
        if let Some(caption) = field.filled("name") {
            captions.insert(name.clone(), decode_escapes(caption).into());
        }
        if let Some(order) = field.filled("sortType").filter(|order| *order != "manual") {
            // By one of the values instead of by its own.
            let by_value = field.child("autoSortScope").is_some();
            let suffix = if by_value { " by value" } else { "" };
            sorted.insert(name.clone(), format!("{order}{suffix}").into());
        }
        if matches!(field.attr("axis"), Some("axisRow" | "axisCol"))
            && field.flag("defaultSubtotal") == Some(false)
        {
            without_subtotals.push(name);
        }
    }
    for (key, map) in [
        ("hidden_items", hidden),
        ("captions", captions),
        ("sorted", sorted),
    ] {
        if !map.is_empty() {
            described.set(key, map);
        }
    }
    described.list("without_subtotals", without_subtotals);
}

fn describe_source(source: &Node, connections: &BTreeMap<usize, String>) -> Value {
    let mut fields = Fields::default();
    fields.text("type", source.attr("type"));
    if let Some(id) = source.number("connectionId") {
        let name = connections.get(&id).cloned();
        fields.set(
            "connection",
            name.unwrap_or_else(|| format!("connection {id}")),
        );
    }
    for range in source
        .descendants("worksheetSource")
        .into_iter()
        .chain(source.descendants("rangeSet"))
    {
        let mut part = Fields::default();
        part.text("name", range.attr("name"));
        part.text("sheet", range.attr("sheet"));
        part.text("range", range.attr("ref"));
        // Of a consolidation there are several.
        match source.child("consolidation") {
            None => fields.append(part),
            Some(_) => fields.push("ranges", part.into()),
        }
    }
    fields.into()
}

fn describe_condition(filter: &Node, field_name: &dyn Fn(i64) -> String) -> Value {
    let mut fields = Fields::default();
    fields.set("field", field_name(signed(filter, "fld").unwrap_or(0)));
    let kind = filter.attr("type").unwrap_or_default();
    fields.text("type", Some(comparison(kind)));
    let texts: Vec<String> = ["stringValue1", "stringValue2"]
        .iter()
        .filter_map(|name| filter.filled(name))
        .map(|text| secrets::clean_text(text).text)
        .collect();
    // The same again in the form of a filter on a sheet; the only one for numbers and dates.
    let conditions = filter
        .descendants("filterColumn")
        .into_iter()
        .flat_map(filter_conditions)
        .collect();
    fields.list("values", if texts.is_empty() { conditions } else { texts });
    fields.into()
}

fn item_text(item: &Node) -> String {
    match item.name.as_str() {
        "m" => "(blank)".to_string(),
        "b" => if item.is_set("v") { "TRUE" } else { "FALSE" }.to_string(),
        _ => decode_escapes(item.attr("v").unwrap_or_default()),
    }
}

fn signed(node: &Node, name: &str) -> Option<i64> {
    node.attr(name)?.trim().parse().ok()
}

#[cfg(test)]
mod tests {
    use super::{Styles, describe};
    use crate::xml::parse;

    #[test]
    fn everything_a_person_arranges_is_described() {
        let table = r#"<pivotTableDefinition name="P" compact="0" rowGrandTotals="0"><location ref="A3:C9"/>
            <pivotFields><pivotField axis="axisRow" sortType="descending" defaultSubtotal="0"><items>
                <item x="1"/><item h="1" x="0"/><item h="1" n="None" x="2"/><item h="1" x="9"/><item t="default"/></items>
                <autoSortScope/></pivotField>
              <pivotField axis="axisPage" name="Year of sale"><items><item x="1"/><item x="0"/></items></pivotField>
              <pivotField dataField="1"/><pivotField dataField="1"/></pivotFields>
            <rowFields><field x="0"/></rowFields><colFields><field x="-2"/></colFields>
            <pageFields><pageField fld="1" item="0"/><pageField fld="77" name="[All]"/></pageFields>
            <dataFields><dataField name="Share" fld="2" subtotal="average" showDataAs="percentOfTotal" baseField="0" numFmtId="10"/>
              <dataField name="Margin" fld="3"/></dataFields>
            <filters><filter fld="0" type="captionBeginsWith" stringValue1="A"><autoFilter><filterColumn colId="0"/></autoFilter></filter>
              <filter fld="0" type="count"><autoFilter><filterColumn colId="0"><top10 val="5"/></filterColumn></autoFilter></filter></filters>
            </pivotTableDefinition>"#;
        let cache = r#"<pivotCacheDefinition refreshedBy="somebody"><cacheSource type="external" connectionId="3"/><cacheFields>
            <cacheField name="Region"><sharedItems><s v="North"/><s v="South"/><m/></sharedItems></cacheField>
            <cacheField name="Date"><sharedItems><d v="2026-01-01T00:00:00"/></sharedItems>
              <fieldGroup><rangePr groupBy="years"/><groupItems><s v="2025"/><s v="2026"/></groupItems></fieldGroup></cacheField>
            <cacheField name="Sales"/><cacheField name="Margin" formula="Sales*0.1"/></cacheFields></pivotCacheDefinition>"#;
        let described = describe(
            &parse(table, &[]).unwrap(),
            &parse(cache, &[]).unwrap(),
            &Styles::default(),
            &[(3, "Shop".to_string())].into(),
        );
        assert_eq!(
            described,
            serde_json::json!({
                "name": "P",
                "range": "A3:C9",
                "source": {"type": "external", "connection": "Shop"},
                "rows": ["Region"],
                "columns": ["(values)"],
                "filters": [{"field": "Date", "selected": "2026"}, {"field": "field 77", "selected": "[All]"}],
                "values": [
                    {"name": "Share", "field": "Sales", "function": "average", "show_as": "percentOfTotal",
                     "base_field": "Region", "number_format": "0.00%"},
                    {"name": "Margin", "field": "Margin", "function": "sum"}
                ],
                "hidden_items": {"Region": ["North", "None", "?"]},
                "captions": {"Date": "Year of sale"},
                "sorted": {"Region": "descending by value"},
                "without_subtotals": ["Region"],
                "conditions": [
                    {"field": "Region", "type": "captionBeginsWith", "values": ["A"]},
                    {"field": "Region", "type": "count", "values": ["top 5"]}
                ],
                "calculated": {"Margin": "Sales*0.1"},
                "grouped_by": {"Date": "years"},
                "layout": "tabular",
                "grand_totals_for_rows": false
            })
        );
    }
}
