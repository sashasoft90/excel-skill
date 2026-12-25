//! Builds one JSON object that names only what is there.

use serde_json::{Map, Value};

use crate::xml::decode_escapes;

/// The keys keep the order in which they are set, and that order is part of the format.
#[derive(Default)]
pub struct Fields(Map<String, Value>);

impl Fields {
    pub fn set(&mut self, key: &str, value: impl Into<Value>) {
        self.0.insert(key.to_string(), value.into());
    }

    /// Leaves out an absent or empty text.
    pub fn text(&mut self, key: &str, value: Option<&str>) {
        if let Some(value) = value.filter(|value| !value.is_empty()) {
            self.set(key, decode_escapes(value));
        }
    }

    pub fn number(&mut self, key: &str, value: Option<usize>) {
        if let Some(value) = value {
            self.set(key, value);
        }
    }

    pub fn flag(&mut self, key: &str, value: Option<bool>) {
        if let Some(value) = value {
            self.set(key, value);
        }
    }

    /// Leaves out an empty list.
    pub fn list(&mut self, key: &str, values: Vec<String>) {
        if !values.is_empty() {
            self.set(key, values);
        }
    }

    pub fn into_option(self) -> Option<Value> {
        (!self.0.is_empty()).then_some(Value::Object(self.0))
    }
}

impl From<Fields> for Value {
    fn from(fields: Fields) -> Self {
        Value::Object(fields.0)
    }
}
