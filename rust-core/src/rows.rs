//! Row spans stay relative to the original XML while edits are pending.
use crate::{XlsxEditor, data, patch_row_xml, shared::Bytes, xml};
use anyhow::{Context, Result, ensure};
use std::{collections::BTreeMap, ops::Range};

#[derive(Clone)]
pub(crate) struct RowIndex {
    offsets: Vec<(u32, Range<usize>)>,
    context: xml::RootContext,
}

#[derive(Clone, Default)]
pub(crate) struct RowEdits(BTreeMap<usize, (usize, Bytes)>);

impl RowIndex {
    fn build(bytes: &[u8]) -> Result<Self> {
        let data = xml::require(bytes, "sheetData")?;
        let mut offsets = Vec::new();
        let mut previous = 0;
        for row in data.children() {
            let row = row?;
            ensure!(
                row.is("row", xml::SHEET_NS),
                "Unexpected element in sheetData"
            );
            let number: u32 = row.attr("r")?.context("Row number missing")?.parse()?;
            ensure!(
                number > previous && number <= data::MAX_ROWS,
                "Invalid XLSX row order"
            );
            previous = number;
            offsets.push((number, row.full));
        }
        Ok(Self {
            offsets,
            context: data.context(),
        })
    }

    pub(crate) fn range(&self, first: u32, last: u32) -> &[(u32, Range<usize>)] {
        let start = self.offsets.partition_point(|(number, _)| *number < first);
        let end = self.offsets.partition_point(|(number, _)| *number <= last);
        &self.offsets[start..end]
    }

    pub(crate) fn row<'a>(
        &self,
        source: &'a [u8],
        edits: &'a RowEdits,
        span: &Range<usize>,
    ) -> Result<xml::Element<'a>> {
        let bytes = edits
            .0
            .get(&span.start)
            .map_or_else(|| &source[span.clone()], |(_, row)| row.as_slice());
        xml::root_in_root_context(bytes, &self.context)
    }
}

impl RowEdits {
    pub(crate) fn replace(&mut self, span: Range<usize>, row: Vec<u8>) {
        self.0.insert(span.start, (span.end, row.into()));
    }
}

impl XlsxEditor {
    pub(crate) fn ensure_row_index(&mut self) -> Result<&RowIndex> {
        if self.row_index.is_none() {
            self.row_index = Some(RowIndex::build(&self.sheet_xml)?.into());
        }
        Ok(self.row_index.as_deref().unwrap())
    }

    pub(crate) fn current_sheet_xml(&self) -> Bytes {
        if self.row_edits.0.is_empty() {
            return self.sheet_xml.clone();
        }
        let length = self
            .row_edits
            .0
            .iter()
            .fold(self.sheet_xml.len(), |length, (start, (end, row))| {
                length - (end - start) + row.len()
            });
        let mut xml = Vec::with_capacity(length);
        let mut cursor = 0;
        for (&start, (end, row)) in &self.row_edits.0 {
            xml.extend_from_slice(&self.sheet_xml[cursor..start]);
            xml.extend_from_slice(row);
            cursor = *end;
        }
        xml.extend_from_slice(&self.sheet_xml[cursor..]);
        xml.into()
    }

    pub(crate) fn flush_row_edits(&mut self) {
        if !self.row_edits.0.is_empty() {
            self.sheet_xml = self.current_sheet_xml();
            self.row_edits = Default::default();
            self.row_index = None;
            self.sheet_data_end = None;
        }
    }

    /// Returns false for a missing row: the table writer handles its insertion.
    pub(crate) fn replace_indexed_cell(
        &mut self,
        column: usize,
        number: u32,
        value: &data::CellValue,
    ) -> Result<bool> {
        self.ensure_row_index()?;
        let index = self.row_index.as_ref().unwrap();
        let [(_, span)] = index.range(number, number) else {
            return Ok(false);
        };
        let row = index.row(&self.sheet_xml, &self.row_edits, span)?;
        let replacement = patch_row_xml(&row, number, column, std::slice::from_ref(value))?;
        self.row_edits.replace(span.clone(), replacement);
        if let Some((columns, rows)) = self.dimensions.get(&self.sheet_path).copied() {
            let stats = (columns.max(column + 1), rows.max(number));
            if stats != (columns, rows) {
                self.dimensions.insert(self.sheet_path.clone(), stats);
            }
        }
        Ok(true)
    }
}
