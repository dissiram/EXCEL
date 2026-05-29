const express  = require("express");
const multer   = require("multer");
const path     = require("path");
const XLSX     = require("xlsx");
const mysql    = require("mysql2/promise");

const app    = express();
const upload = multer({ storage: multer.memoryStorage() });

app.use(express.static("."));

// ── Utilitaires ──────────────────────────────────────────────────────────────

function toColumnName(raw) {
  return String(raw).trim().toLowerCase()
    .replace(/\s+/g, "_").replace(/[^a-z0-9_]/g, "")
    .replace(/^([0-9])/, "col_$1") || "col";
}

function inferSqlType(value) {
  if (value === null || value === undefined) return "TEXT";
  if (typeof value === "number") return Number.isInteger(value) ? "BIGINT" : "DOUBLE";
  if (value instanceof Date) return "DATETIME";
  if (typeof value === "boolean") return "TINYINT(1)";
  return String(value).length > 255 ? "TEXT" : "VARCHAR(255)";
}

function sanitize(value) {
  if (value === undefined || value === null || value === "") return null;
  return value;
}

function readBuffer(buffer, sheetName, headerRow) {
  const workbook = XLSX.read(buffer, { cellDates: true, type: "buffer" });
  const name     = sheetName || workbook.SheetNames[0];
  const sheet    = workbook.Sheets[name];
  const raw      = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, raw: true });
  const hIdx     = headerRow - 1;
  const rawH     = raw[hIdx] || [];
  const seen     = {};
  const headers  = rawH.map((h, i) => {
    let n = toColumnName(h ?? `col${i + 1}`);
    seen[n] = (seen[n] || 0) + 1;
    return seen[n] > 1 ? `${n}_${seen[n]}` : n;
  });
  const rows = raw.slice(headerRow).map(row =>
    headers.map((_, i) => sanitize(row[i] ?? null))
  );
  return { headers, rows, sheets: workbook.SheetNames };
}

function inferSchema(headers, rows) {
  return headers.map((_, ci) => {
    const types = new Set(
      rows.map(r => inferSqlType(r[ci])).filter(t => t !== "TEXT")
    );
    for (const t of ["VARCHAR(255)", "DATETIME", "DOUBLE", "BIGINT", "TINYINT(1)"])
      if (types.has(t)) return t;
    return "TEXT";
  });
}

// ── Routes ───────────────────────────────────────────────────────────────────

// Aperçu des feuilles/colonnes sans import
app.post("/preview", upload.single("excelFile"), (req, res) => {
  try {
    const headerRow = parseInt(req.body.headerRow) || 1;
    const sheetName = req.body.sheetName || null;
    const { headers, rows, sheets } = readBuffer(req.file.buffer, sheetName, headerRow);
    const colTypes = inferSchema(headers, rows);
    res.json({
      ok: true,
      sheets,
      headers,
      colTypes,
      totalRows: rows.length,
      sample: rows.slice(0, 5),
    });
  } catch (e) {
    res.json({ ok: false, error: e.message });
  }
});

// Import réel dans MySQL
app.post("/import", upload.single("excelFile"), async (req, res) => {
  const logs = [];
  const log  = (msg, type = "info") => { logs.push({ msg, type }); };

  try {
    const {
      dbHost, dbPort, dbUser, dbPass, dbName,
      tableName, headerRow, sheetName, dropIfExists, batchSize
    } = req.body;

    log(`Fichier reçu : ${req.file.originalname}`);
    const { headers, rows } = readBuffer(
      req.file.buffer,
      sheetName || null,
      parseInt(headerRow) || 1
    );
    log(`${rows.length} lignes × ${headers.length} colonnes`, "ok");

    const colTypes = inferSchema(headers, rows);
    headers.forEach((h, i) => log(`  ${h} → ${colTypes[i]}`));

    log("Connexion à MySQL…");
    const conn = await mysql.createConnection({
      host: dbHost, port: parseInt(dbPort) || 3306,
      user: dbUser, password: dbPass, database: dbName,
    });
    log("Connecté.", "ok");

    const table = tableName || "imported_data";
    if (dropIfExists === "true") {
      await conn.execute(`DROP TABLE IF EXISTS \`${table}\``);
      log(`DROP TABLE \`${table}\``, "warn");
    }

    const colDefs = headers.map((h, i) => `\`${h}\` ${colTypes[i]}`).join(", ");
    await conn.execute(
      `CREATE TABLE IF NOT EXISTS \`${table}\` (id BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY, ${colDefs}) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4`
    );
    log(`Table \`${table}\` créée.`, "ok");

    const cols    = headers.map(h => `\`${h}\``).join(", ");
    const ph      = headers.map(() => "?").join(", ");
    const sql     = `INSERT INTO \`${table}\` (${cols}) VALUES (${ph})`;
    const batch   = parseInt(batchSize) || 100;
    let inserted  = 0;

    for (let i = 0; i < rows.length; i += batch) {
      await Promise.all(rows.slice(i, i + batch).map(row => conn.execute(sql, row)));
      inserted = Math.min(i + batch, rows.length);
      log(`Lot inséré : ${inserted} / ${rows.length}`, "ok");
    }

    await conn.end();
    log(`✅ Import terminé — ${rows.length} lignes dans \`${table}\``, "ok");
    res.json({ ok: true, logs, inserted: rows.length });
  } catch (e) {
    log(`Erreur : ${e.message}`, "err");
    res.json({ ok: false, logs, error: e.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`✅ Serveur démarré → http://localhost:${PORT}`));