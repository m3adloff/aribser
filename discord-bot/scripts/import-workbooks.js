const XLSX = require("xlsx");
const fs = require("node:fs");
const path = require("node:path");

const attachedDir = path.resolve(__dirname, "../../attached_assets");
const output = path.resolve(__dirname, "..", "data.xlsx");
const files = fs.readdirSync(attachedDir).filter((file) => file.endsWith(".xlsx"));
if (files.length < 2) throw new Error("Expected both attached workbooks.");

const rows = [];
const usedIds = new Set();

function uniqueId(value, fallback) {
  const base = String(value || fallback).trim();
  let id = base;
  let suffix = 2;
  while (usedIds.has(id)) id = `${base}-${suffix++}`;
  usedIds.add(id);
  return id;
}

const firstFile = files.filter((file) => file.startsWith("ALBERT_")).sort().at(-1);
const firstWorkbook = XLSX.readFile(path.join(attachedDir, firstFile));
const firstSheet = firstWorkbook.Sheets[firstWorkbook.SheetNames[0]];
const firstAsObjects = XLSX.utils.sheet_to_json(firstSheet, { defval: "" });
const firstRows = firstAsObjects.length && Object.keys(firstAsObjects[0]).some((key) => key.toLowerCase() === "name")
  ? firstAsObjects
  : XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: "" }).map((row) => ({
    Name: row[0], Téléphone: row[6], address: row[2], "postal code": row[3], city: row[4], id: row[1], details: row.slice(8).filter(Boolean).join(" "),
  }));
for (let index = 0; index < firstRows.length; index += 1) {
  const row = firstRows[index];
  if (!Object.values(row).some((value) => String(value).trim())) continue;
  rows.push({
    "ID / Number": uniqueId(row.id, `ALBERT-${index + 1}`),
    Address: row.address,
    City: row.city,
    "Postal Code": row["postal code"],
    "Full Name": row.Name || row.Nom,
    Title: "",
    "Phone Number": row["Téléphone"],
    Email: row.email || row.Email,
    "Notes / Comments": row.details || "",
  });
}

const secondFile = files.filter((file) => file.startsWith("albt_")).sort().at(-1);
const secondWorkbook = XLSX.readFile(path.join(attachedDir, secondFile));
const secondRows = XLSX.utils.sheet_to_json(secondWorkbook.Sheets[secondWorkbook.SheetNames[0]], { defval: "" });
for (const row of secondRows) {
  rows.push({
    "ID / Number": uniqueId(row.PCE, `ALBT-${rows.length + 1}`),
    Address: [row["N de Voie"], row.Voie].filter(Boolean).join(" "),
    City: row.Commune,
    "Postal Code": row.CP,
    "Full Name": [row.Nom, row["Nom 2"]].filter(Boolean).join(" "),
    Title: "",
    "Phone Number": row["Téléphone"],
    Email: row["Adresse email"],
    "Notes / Comments": "",
  });
}

const workbook = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(rows), "Records");
XLSX.writeFile(workbook, output);
console.log(`Imported ${rows.length} records into ${output}`);