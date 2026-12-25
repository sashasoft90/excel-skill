//! What `xl/styles.xml` says about the cells that refer to it.

use anyhow::{Context, Result};

use crate::package::{Package, WORKBOOK_PART};
use crate::xml;

#[derive(Default)]
pub struct Styles {
    formats: Vec<CellFormat>,
}

#[derive(Clone, Default)]
pub struct CellFormat {
    /// The cell can be edited while its sheet is protected.
    pub unlocked: bool,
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

        let formats = root
            .child("cellXfs")
            .iter()
            .flat_map(|formats| formats.all("xf"))
            .map(|format| CellFormat {
                unlocked: format
                    .child("protection")
                    .and_then(|protection| protection.flag("locked"))
                    == Some(false),
            })
            .collect();
        Ok(Self { formats })
    }

    pub fn is_unlocked(&self, style: usize) -> bool {
        self.formats
            .get(style)
            .is_some_and(|format| format.unlocked)
    }
}
