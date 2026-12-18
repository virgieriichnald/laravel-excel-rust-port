//! `ToModel` imports (`Excel::import` with a model import, PORTING-RUST.md §49). Each row becomes zero or
//! more models, and the models are handed to the import's `persist` in batches of `batch_size()` rows.
//!
//! The file is read and validated first. Then the batches are persisted in order inside
//! `transaction`, as Laravel wraps the whole import in `DB::transaction`: a failure in any batch rolls
//! back every batch. A validation failure stops the import before anything is persisted, which leaves the
//! same result as Laravel's rollback.

use crate::export::Format;
use crate::import::{import_workbook_with_events, Import, ImportError, ImportEvent, SheetKey};
use crate::value::Value;
use std::collections::BTreeMap;

/// `ToModel`: the row-to-model mapping and the persistence of its batches.
pub trait ToModel: Import {
    type Model;

    /// `ToModel::model()`: zero or more models for one row. An empty result skips the row.
    fn model(&self, row: BTreeMap<String, Value>) -> Vec<Self::Model>;

    /// `WithBatchInserts::batchSize()`: rows per batch. Each batch is persisted once this many rows
    /// have been read. A batch of one row is persisted row by row, as Laravel does.
    fn batch_size(&self) -> usize {
        1
    }

    /// Stores one batch of models. An error fails the import with `ImportError::Persist`.
    fn persist(&self, batch: Vec<Self::Model>) -> Result<(), String>;

    /// Runs `f` as one unit. Laravel wraps the whole import in `DB::transaction`, so an error rolls back
    /// every batch. The default only calls `f`, so nothing is rolled back: override this to run `f` inside
    /// a database transaction, which gives Laravel's behaviour.
    fn transaction(&self, f: &mut dyn FnMut() -> Result<(), String>) -> Result<(), String> {
        f()
    }
}

/// Imports one sheet into models. Returns how many models were persisted.
///
/// Events, in Laravel's order (PORTING-RUST.md §57): `BeforeImport`, `BeforeSheet`, one `AfterBatch` after each
/// batch is persisted (with the batch's first sheet row), `AfterSheet`, `AfterImport`. A batch with no models is
/// not persisted, but its `AfterBatch` is still raised. A failure raises `ImportFailed`.
///
/// The import runs in two phases. The rows are read and validated first, with no model saved, so a validation
/// failure saves nothing even when `transaction` does not roll back (PHP rolls back the whole import). The
/// batches are then saved from those rows, in the transaction.
pub fn import_models<T: ToModel>(
    format: Format,
    bytes: &[u8],
    sheet: SheetKey,
    import: &T,
    on_event: &mut dyn FnMut(ImportEvent),
) -> Result<usize, ImportError> {
    // Phase 1: the reader's events up to the sheet's start. `AfterSheet` and `AfterImport` wait for phase 2.
    let mut sheets = {
        let mut forward = |event: ImportEvent| match event {
            ImportEvent::AfterSheet(_) | ImportEvent::AfterChunk(_) | ImportEvent::AfterImport => {}
            other => on_event(other),
        };
        import_workbook_with_events(format, bytes, &[(sheet, import as &dyn Import)], &mut forward)?
    };
    let rows = sheets.pop().unwrap_or_default();
    let batch_size = import.batch_size().max(1);

    // Phase 2: save the batches, each followed by its `AfterBatch`.
    let mut stored = 0;
    let saved = import.transaction(&mut || {
        stored = 0;
        for batch in rows.chunks(batch_size) {
            let mut models = Vec::new();
            for row in batch {
                models.extend(import.model(row.cells.clone()));
            }
            if !models.is_empty() {
                stored += models.len();
                import.persist(models)?;
            }
            on_event(ImportEvent::AfterBatch(batch[0].number));
        }
        Ok(())
    });
    if let Err(message) = saved {
        on_event(ImportEvent::ImportFailed(message.clone()));
        return Err(ImportError::Persist(message));
    }
    on_event(ImportEvent::AfterSheet(0));
    on_event(ImportEvent::AfterImport);
    Ok(stored)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::row::ReadOptions;
    use std::cell::RefCell;

    /// Stores each model in `saved`. `fail_at` makes `persist` fail for the batch with that index.
    struct Items {
        batch: usize,
        fail_at: Option<usize>,
        saved: RefCell<Vec<Vec<BTreeMap<String, Value>>>>,
        rolled_back: RefCell<bool>,
        rules: bool,
    }

    impl Items {
        fn new(batch: usize) -> Self {
            Items { batch, fail_at: None, saved: RefCell::new(Vec::new()), rolled_back: RefCell::new(false), rules: false }
        }
    }

    impl Import for Items {
        fn options(&self) -> ReadOptions {
            ReadOptions { heading_row: Some(1), ..ReadOptions::default() }
        }

        fn rules(&self) -> Vec<(String, String)> {
            if self.rules {
                vec![("qty".to_string(), "integer".to_string())]
            } else {
                Vec::new()
            }
        }
    }

    impl ToModel for Items {
        type Model = BTreeMap<String, Value>;

        fn model(&self, row: BTreeMap<String, Value>) -> Vec<Self::Model> {
            // A row named "skip" gives no model; a row named "two" gives two.
            match row.get("name") {
                Some(Value::Str(n)) if n == "skip" => Vec::new(),
                Some(Value::Str(n)) if n == "two" => vec![row.clone(), row],
                _ => vec![row],
            }
        }

        fn batch_size(&self) -> usize {
            self.batch
        }

        fn persist(&self, batch: Vec<Self::Model>) -> Result<(), String> {
            let index = self.saved.borrow().len();
            if self.fail_at == Some(index) {
                return Err("database said no".to_string());
            }
            self.saved.borrow_mut().push(batch);
            Ok(())
        }

        fn transaction(&self, f: &mut dyn FnMut() -> Result<(), String>) -> Result<(), String> {
            let result = f();
            if result.is_err() {
                // The simulated database rolls back every batch that was saved.
                self.saved.borrow_mut().clear();
                *self.rolled_back.borrow_mut() = true;
            }
            result
        }
    }

    const CSV: &[u8] = b"name,qty\na,1\nskip,2\nb,3\ntwo,4\nc,5\n";

    fn names(items: &Items) -> Vec<Vec<String>> {
        items
            .saved
            .borrow()
            .iter()
            .map(|batch| batch.iter().map(|m| format!("{:?}", m.get("name").unwrap())).collect())
            .collect()
    }

    #[test]
    fn events_run_in_laravel_order_with_batches_before_after_sheet() {
        let items = Items::new(2);
        let mut all = Vec::new();
        import_models(Format::Csv, CSV, SheetKey::Index(0), &items, &mut |e| all.push(format!("{e:?}"))).unwrap();
        assert_eq!(
            all,
            vec!["BeforeImport", "BeforeSheet(0)", "AfterBatch(2)", "AfterBatch(4)", "AfterBatch(6)", "AfterSheet(0)", "AfterImport"]
        );
    }

    #[test]
    fn batches_follow_rows_and_skipped_rows_still_count() {
        let items = Items::new(2);
        let mut events = Vec::new();
        let stored = import_models(Format::Csv, CSV, SheetKey::Index(0), &items, &mut |e| {
            if let ImportEvent::AfterBatch(row) = e {
                events.push(row);
            }
        })
        .unwrap();
        // Batches of 2 rows: (a, skip), (b, two), (c). "skip" gives none, "two" gives two: 1 + 0 + 1 + 2 + 1.
        assert_eq!(stored, 5);
        assert_eq!(names(&items).len(), 3);
        assert_eq!(events, vec![2, 4, 6]);
    }

    #[test]
    fn a_failed_batch_rolls_back_the_batches_before_it() {
        let mut items = Items::new(1);
        items.fail_at = Some(2);
        let err = import_models(Format::Csv, CSV, SheetKey::Index(0), &items, &mut |_| {}).unwrap_err();
        assert!(matches!(err, ImportError::Persist(ref m) if m == "database said no"));
        assert!(*items.rolled_back.borrow());
        assert!(items.saved.borrow().is_empty());
    }

    #[test]
    fn a_failed_save_raises_import_failed_after_the_batches_before_it() {
        // Batches of 2 rows; the save of the second batch fails (PHP: AfterBatch(2), then ImportFailed).
        let mut items = Items::new(2);
        items.fail_at = Some(1);
        let mut all = Vec::new();
        let _ = import_models(Format::Csv, CSV, SheetKey::Index(0), &items, &mut |e| all.push(format!("{e:?}")));
        assert_eq!(all[..3], ["BeforeImport", "BeforeSheet(0)", "AfterBatch(2)"]);
        assert!(all[3].starts_with("ImportFailed"), "{all:?}");
        assert_eq!(all.len(), 4, "no AfterSheet or AfterImport after a failure: {all:?}");
    }

    #[test]
    fn a_validation_failure_persists_nothing() {
        let mut items = Items::new(1);
        items.rules = true;
        let bytes = b"name,qty\na,1\nb,x\n";
        let err = import_models(Format::Csv, bytes, SheetKey::Index(0), &items, &mut |_| {}).unwrap_err();
        assert!(matches!(err, ImportError::Validation { row: 3, .. }));
        assert!(items.saved.borrow().is_empty());
    }

    #[test]
    fn default_transaction_keeps_batches_that_were_saved() {
        struct Plain(Items);
        impl Import for Plain {
            fn options(&self) -> ReadOptions {
                self.0.options()
            }
        }
        impl ToModel for Plain {
            type Model = BTreeMap<String, Value>;
            fn model(&self, row: BTreeMap<String, Value>) -> Vec<Self::Model> {
                self.0.model(row)
            }
            fn persist(&self, batch: Vec<Self::Model>) -> Result<(), String> {
                self.0.persist(batch)
            }
        }
        let mut items = Items::new(1);
        items.fail_at = Some(2);
        let plain = Plain(items);
        assert!(import_models(Format::Csv, CSV, SheetKey::Index(0), &plain, &mut |_| {}).is_err());
        // No transaction override: the two batches saved before the failure stay.
        assert_eq!(plain.0.saved.borrow().len(), 2);
    }
}
