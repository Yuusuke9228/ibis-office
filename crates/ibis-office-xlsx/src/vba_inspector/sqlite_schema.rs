// SPDX-License-Identifier: AGPL-3.0-only

//! Metadata from a database explicitly selected in the inspector.
//! No connection string or statement from the macro is executed.

use super::embedded_sql::TableSchema;
use rusqlite::{Connection, OpenFlags, config::DbConfig, limits::Limit};
use std::{path::Path, time::Duration};

pub(super) fn accepts(path: &Path) -> bool {
    path.extension()
        .and_then(|s| s.to_str())
        .is_some_and(|ext| {
            ["sqlite", "sqlite3", "db"]
                .iter()
                .any(|name| ext.eq_ignore_ascii_case(name))
        })
}

pub(super) fn read(path: &Path) -> Result<TableSchema, &'static str> {
    let invalid = "xlsx.vba-sqlite-invalid";
    if !path.is_absolute()
        || !path
            .symlink_metadata()
            .is_ok_and(|m| m.is_file() && m.len() >= 100)
    {
        return Err(invalid);
    }
    let mut db = Connection::open_with_flags(
        path,
        OpenFlags::SQLITE_OPEN_READ_ONLY | OpenFlags::SQLITE_OPEN_NO_MUTEX,
    )
    .map_err(|_| invalid)?;
    catalog(&mut db).map_err(|_| invalid)
}

fn catalog(db: &mut Connection) -> rusqlite::Result<TableSchema> {
    db.busy_timeout(Duration::from_millis(150))?;
    db.set_db_config(DbConfig::SQLITE_DBCONFIG_TRUSTED_SCHEMA, false)?;
    db.set_limit(Limit::SQLITE_LIMIT_LENGTH, 1024 * 1024)?;
    let snapshot = db.transaction()?;
    let mut tables = TableSchema::new();
    let mut budget = 1024usize * 1024;
    let mut objects = snapshot.prepare(
        "SELECT name FROM main.sqlite_schema WHERE type IN ('table','view')
         AND name NOT GLOB 'sqlite_*' AND upper(sql) NOT LIKE 'CREATE VIRTUAL%' LIMIT 4097",
    )?;
    let mut columns = snapshot.prepare(
        "SELECT name FROM pragma_table_xinfo(?1, 'main') WHERE hidden != 1 ORDER BY cid",
    )?;
    for name in objects.query_map([], |r| r.get::<_, String>(0))? {
        let name = name?;
        if tables.len() >= 4096 {
            return Err(rusqlite::Error::InvalidQuery);
        }
        budget = budget
            .checked_sub(name.len())
            .ok_or(rusqlite::Error::InvalidQuery)?;
        let mut fields = Vec::new();
        for column in columns.query_map([&name], |r| r.get::<_, String>(0))? {
            let column = column?;
            budget = budget
                .checked_sub(column.len() + 1)
                .ok_or(rusqlite::Error::InvalidQuery)?;
            fields.push(column);
        }
        if tables.insert(name.to_lowercase(), (name, fields)).is_some() {
            return Err(rusqlite::Error::InvalidQuery);
        }
    }
    Ok(tables)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::vba_inspector::embedded_sql::{Dialect, raw_completion_edits};

    #[test]
    fn vba_sqlite_catalog_tracks_committed_ddl_without_loading_table_rows() {
        let dir = std::env::temp_dir().join(format!(
            "ibis-schema-{}-{}",
            std::process::id(),
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        std::fs::create_dir(&dir).unwrap();
        let path = dir.join("注文.sqlite3");
        assert!(accepts(&path));
        assert!(read(&path).is_err());
        assert!(!path.exists());
        let db = Connection::open(&path).unwrap();
        db.execute_batch(
            "CREATE TABLE sales(sku TEXT, price INTEGER);
            INSERT INTO sales VALUES ('private',10);
            CREATE VIEW report AS SELECT sku AS code FROM sales;
            CREATE TABLE [owner's data]([注文番号] TEXT);
            BEGIN; ALTER TABLE sales ADD COLUMN tax REAL;",
        )
        .unwrap();
        let before = read(&path).unwrap();
        assert_eq!(before["sales"].1, ["sku", "price"]);
        assert_eq!(before["report"].1, ["code"]);
        assert_eq!(before["owner's data"].1, ["注文番号"]);
        db.execute_batch("COMMIT;").unwrap();
        let original = std::fs::read(&path).unwrap();
        let after = read(&path).unwrap();
        let sql = "SELECT s.ta FROM sales AS s";
        let (_, choices) =
            raw_completion_edits(sql, 11, 0..sql.len(), true, Dialect::Sqlite, &after).unwrap();
        assert!(choices.iter().any(|(name, _)| name == "tax"));
        assert_eq!(std::fs::read(&path).unwrap(), original);
        db.execute_batch("DROP VIEW report;").unwrap();
        assert!(!read(&path).unwrap().contains_key("report"));
        drop(db);
        std::fs::write(&path, vec![42u8; 200]).unwrap();
        assert!(read(&path).is_err());
        std::fs::remove_file(path).unwrap();
        std::fs::remove_dir(dir).unwrap();
    }
}
