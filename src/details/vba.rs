//! `vba_project.json`, and the code of UserForms in `forms\`.
//!
//! A form is code and a binary `.frx`, which only Excel can write. So its code is here as
//! text to read, on both systems, and `import-vba` knows nothing of it: it is not in the
//! manifest and has another suffix than a form.

use std::collections::HashSet;
use std::path::Path;

use anyhow::Result;
use serde_json::Value;

use super::fields::Fields;
use crate::components::FORM;
use crate::ovba::Project;
use crate::{make_safe_filename, uniquify_filename, write_json, write_text};

pub fn export(project: &Project, output_dir: &Path) -> Result<()> {
    let mut document = Fields::default();
    document.text("name", Some(&project.text(&project.name)));
    document.text("description", Some(&project.text(&project.description)));
    let constants = project.text(&project.constants);
    document.text("compile_constants", Some(&constants));
    let references: Vec<Value> = project
        .references
        .iter()
        .map(|reference| {
            let name = project.text(&reference.name);
            describe_reference(&name, &project.text(&reference.library))
        })
        .collect();
    document.set("references", references);

    let mut forms = Vec::new();
    let mut seen_files = HashSet::new();
    for module in &project.modules {
        if module.component_type != FORM {
            continue;
        }
        let file_name =
            uniquify_filename(make_safe_filename(&module.name, ".vba"), &mut seen_files);
        let code = project.text(module.source());
        write_text(
            &output_dir.join("forms").join(&file_name),
            &without_attributes(&code),
        )?;
        let mut form = Fields::default();
        form.set("name", module.name.as_str());
        form.set("code", format!("forms/{file_name}"));
        if let Some(properties) = form_properties(&project.text(&module.designer)) {
            form.set("properties", properties);
        }
        forms.push(Value::from(form));
    }
    if !forms.is_empty() {
        document.set("forms", forms);
    }
    write_json(&output_dir.join("vba_project.json"), &Value::from(document))
}

/// `*\G{id}#1.0#0#C:\Windows\scrrun.dll#Microsoft Scripting Runtime`, or the path of
/// another project after `*\C`. Paths differ from computer to computer and are left out.
fn describe_reference(name: &str, library: &str) -> Value {
    let mut fields = Fields::default();
    fields.text("name", Some(name));
    let content = library.get(3..).unwrap_or_default();
    if !content.starts_with('{') {
        let file = content.rsplit(['\\', '/']).next();
        fields.text("project", file);
        return fields.into();
    }
    let parts: Vec<&str> = content.splitn(5, '#').collect();
    fields.text("description", parts.get(4).copied());
    fields.text("id", parts.first().copied());
    let version = parts.get(1).and_then(|version| {
        // Written in hexadecimal.
        let (major, minor) = version.split_once('.')?;
        let number = |digits| u32::from_str_radix(digits, 16).ok();
        Some(format!("{}.{}", number(major)?, number(minor)?))
    });
    fields.text("version", version.as_deref());
    fields.into()
}

/// The code as the editor shows it.
fn without_attributes(source: &str) -> String {
    let source = source.replace("\r\n", "\n");
    let code: Vec<&str> = source
        .lines()
        .skip_while(|line| line.starts_with("Attribute VB_"))
        .collect();
    code.join("\n")
}

/// The properties of the form itself, from the text a `.frm` starts with.
fn form_properties(designer: &str) -> Option<Value> {
    let mut properties = Fields::default();
    for line in designer.lines() {
        let Some((name, value)) = line.split_once('=') else {
            continue;
        };
        let value = value.trim();
        let value = match value.strip_prefix('"') {
            Some(text) => text.strip_suffix('"').unwrap_or(text).replace("\"\"", "\""),
            // 0   'False
            None => value
                .rsplit('\'')
                .next()
                .unwrap_or(value)
                .trim()
                .to_string(),
        };
        properties.text(name.trim(), Some(&value));
    }
    properties.into_option()
}

#[cfg(test)]
mod tests {
    use serde_json::json;

    use super::{describe_reference, form_properties, without_attributes};

    #[test]
    fn a_reference_is_shown_without_its_path() {
        let library = r"*\G{420B2830-E718-11CF-893D-00A0C9054228}#1.A#0#C:\Windows\System32\scrrun.dll#Microsoft Scripting Runtime";
        assert_eq!(
            describe_reference("Scripting", library),
            json!({"name": "Scripting", "description": "Microsoft Scripting Runtime",
                "id": "{420B2830-E718-11CF-893D-00A0C9054228}", "version": "1.10"})
        );
        assert_eq!(
            describe_reference("Tools", r"*\CC:\Users\somebody\Tools.xlam"),
            json!({"name": "Tools", "project": "Tools.xlam"})
        );
        for odd in ["", "*", "*\\G{", "ä€", "*\\G{x}#y"] {
            describe_reference("x", odd);
        }
    }

    #[test]
    fn a_form_is_read_without_its_header() {
        assert_eq!(
            without_attributes(
                "Attribute VB_Name = \"F\"\r\nOption Explicit\r\n\r\nAttribute VB_x\r\n"
            ),
            "Option Explicit\n\nAttribute VB_x"
        );
        let designer = "VERSION 5.00\r\nBegin {C} F \r\n   Caption         =   \"Say \"\"hi\"\"\"\r\n   ShowModal       =   0   'False\r\n   ClientTop  =  390\r\nEnd\r\n";
        assert_eq!(
            form_properties(designer).unwrap(),
            json!({"Caption": "Say \"hi\"", "ShowModal": "False", "ClientTop": "390"})
        );
    }
}
