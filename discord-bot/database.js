const fs = require("node:fs");
const path = require("node:path");
const { DatabaseSync } = require("node:sqlite");

function createDatabase(filename) {
  const absolutePath = path.resolve(filename);
  fs.mkdirSync(path.dirname(absolutePath), { recursive: true });
  const db = new DatabaseSync(absolutePath);
  db.exec("PRAGMA journal_mode = WAL; PRAGMA foreign_keys = ON;");
  db.exec(`
    CREATE TABLE IF NOT EXISTS records (
      id TEXT PRIMARY KEY,
      address TEXT NOT NULL DEFAULT '',
      city TEXT NOT NULL DEFAULT '',
      postal_code TEXT NOT NULL DEFAULT '',
      full_name TEXT NOT NULL DEFAULT '',
      title TEXT NOT NULL DEFAULT '',
      phone TEXT NOT NULL DEFAULT '',
      email TEXT NOT NULL DEFAULT '',
      notes TEXT NOT NULL DEFAULT '',
      status TEXT NOT NULL DEFAULT 'AVAILABLE' CHECK (status IN ('AVAILABLE', 'USED')),
      assigned_to TEXT,
      assigned_at TEXT
    );
    CREATE TABLE IF NOT EXISTS access_logs (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      record_id TEXT,
      discord_user_id TEXT NOT NULL,
      timestamp TEXT NOT NULL,
      action TEXT NOT NULL
    );
    CREATE INDEX IF NOT EXISTS idx_records_status ON records(status);
    CREATE INDEX IF NOT EXISTS idx_logs_timestamp ON access_logs(timestamp);
  `);
  return db;
}

function replaceRecords(db, records) {
  const insert = db.prepare(`
    INSERT INTO records (id, address, city, postal_code, full_name, title, phone, email, notes)
    VALUES (@id, @address, @city, @postalCode, @fullName, @title, @phone, @email, @notes)
    ON CONFLICT(id) DO UPDATE SET
      address = excluded.address, city = excluded.city, postal_code = excluded.postal_code,
      full_name = excluded.full_name, title = excluded.title, phone = excluded.phone,
      email = excluded.email, notes = excluded.notes
    WHERE records.status = 'AVAILABLE'
  `);
  const importRecords = (items) => {
    const ids = new Set(items.map((item) => item.id));
    for (const item of items) insert.run(item);
    if (ids.size) {
      const placeholders = [...ids].map(() => "?").join(",");
      db.prepare(`DELETE FROM records WHERE status = 'AVAILABLE' AND id NOT IN (${placeholders})`).run(...ids);
    } else {
      db.exec("DELETE FROM records WHERE status = 'AVAILABLE'");
    }
  };
  db.exec("BEGIN IMMEDIATE");
  try {
    importRecords(records);
    db.exec("COMMIT");
  } catch (error) {
    db.exec("ROLLBACK");
    throw error;
  }
}

function claimAvailableRecord(db, userId) {
  db.exec("BEGIN IMMEDIATE");
  try {
    const record = db.prepare(
      "SELECT * FROM records WHERE status = 'AVAILABLE' ORDER BY rowid LIMIT 1",
    ).get();
    if (!record) {
      db.exec("COMMIT");
      return null;
    }
    const assignedAt = new Date().toISOString();
    const result = db.prepare(`
      UPDATE records SET status = 'USED', assigned_to = ?, assigned_at = ?
      WHERE id = ? AND status = 'AVAILABLE'
    `).run(userId, assignedAt, record.id);
    if (result.changes !== 1) {
      db.exec("ROLLBACK");
      return null;
    }
    db.prepare(
      "INSERT INTO access_logs (record_id, discord_user_id, timestamp, action) VALUES (?, ?, ?, ?)",
    ).run(record.id, userId, assignedAt, "ASSIGNED");
    const claimed = { ...record, status: "USED", assigned_to: userId, assigned_at: assignedAt };
    db.exec("COMMIT");
    return claimed;
  } catch (error) {
    db.exec("ROLLBACK");
    throw error;
  }
}

function getStats(db) {
  return db.prepare(`
    SELECT COUNT(*) AS total,
      SUM(CASE WHEN status = 'AVAILABLE' THEN 1 ELSE 0 END) AS available,
      SUM(CASE WHEN status = 'USED' THEN 1 ELSE 0 END) AS used
    FROM records
  `).get();
}

function getRecord(db, id, userId) {
  return db.prepare("SELECT * FROM records WHERE id = ? AND assigned_to = ?").get(id, userId);
}

function updateRecord(db, id, userId, field, value) {
  const allowedFields = new Set(["full_name", "address", "city", "postal_code", "phone", "email", "title", "notes"]);
  if (!allowedFields.has(field)) throw new Error("Invalid record field.");
  const timestamp = new Date().toISOString();
  db.prepare(`UPDATE records SET ${field} = ? WHERE id = ? AND assigned_to = ? AND status = 'USED'`).run(value, id, userId);
  db.prepare(
    "INSERT INTO access_logs (record_id, discord_user_id, timestamp, action) VALUES (?, ?, ?, ?)",
  ).run(id, userId, timestamp, `EDITED_${field.toUpperCase()}`);
  return getRecord(db, id, userId);
}

function logRecordAction(db, id, userId, action) {
  db.prepare(
    "INSERT INTO access_logs (record_id, discord_user_id, timestamp, action) VALUES (?, ?, ?, ?)",
  ).run(id, userId, new Date().toISOString(), action);
}

function resetAssignments(db) {
  db.exec("BEGIN IMMEDIATE");
  try {
    const result = db.prepare(
      "UPDATE records SET status = 'AVAILABLE', assigned_to = NULL, assigned_at = NULL WHERE status = 'USED'",
    ).run();
    db.prepare(
      "INSERT INTO access_logs (record_id, discord_user_id, timestamp, action) VALUES (?, ?, ?, ?)",
    ).run(null, "SYSTEM", new Date().toISOString(), "RESET");
    db.exec("COMMIT");
    return result.changes;
  } catch (error) {
    db.exec("ROLLBACK");
    throw error;
  }
}

function getLogs(db) {
  return db.prepare(
    "SELECT record_id, discord_user_id, timestamp, action FROM access_logs ORDER BY id",
  ).all();
}

module.exports = {
  createDatabase, replaceRecords, claimAvailableRecord, getRecord, updateRecord,
  logRecordAction, getStats, resetAssignments, getLogs,
};