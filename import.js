const XLSX   = require("xlsx");
const mysql  = require("mysql2/promise");
const path   = require("path");

const CONFIG = {
  excelFile: "data.xlsx",
  sheetName: null,
  headerRow: 1,
  db: {
    host:     "localhost",
    port:     3306,
    user:     "root",
    password: "votre_mot_de_passe",
    database: "votre_base",
  },
  tableName:    "imported_data",
  dropIfExists: true,
  batchSize:    100,
};

function toColumnName(raw) {
  return String(raw)
    .trim()
    .toLowerCase()
    .replace(/\s+/g, "_")
    .replace(/[^a-z0-9_]/g, "")
    .replace(/^([0-9])/, "col_$1") || "col";
}

function inferSqlType(value) {
  if (value === null || value === undefined) return "TEXT";
  if (typeof value === "number")
    return Number.isInteger(value) ? "BIGINT" : "DOUBLE";
  if (value instanceof Date) return "DATETIME";
  if (typeof value === "boolean") return "TINYINT(1)";
  const str = String(value);
  if (str.length > 255) return "TEXT";
  return "VARCHAR(255)";
}

function sanitize(value) {
  if (value === undefined || value === null || value === "") return null;
  if (typeof value === "number" && value > 25000 && value < 60000) {
    const date = XLSX.SSF.parse_date_code(value);
    if (date) return new Date(date.y, date.m - 1, date.d);
  }
  return value;
}

function readExcel(filePath, sheetName, headerRow) {
  const workbook = XLSX.readFile(filePath, { cellDates: true, dense: true });
  const name = sheetName || workbook.SheetNames[0];
  if (!workbook.SheetNames.includes(name))
    throw new Error(`Feuille "${name}" introuvable. Disponibles : ${workbook.SheetNames.join(", ")}`);
  const sheet = workbook.Sheets[name];
  const raw   = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, raw: true });
  if (raw.length < headerRow)
    throw new Error("Le fichier Excel ne contient pas assez de lignes.");
  const headerIndex = headerRow - 1;
  const rawHeaders  = raw[headerIndex];
  const headers     = rawHeaders.map((h, i) => toColumnName(h ?? `col${i + 1}`));
  const seen = {};
  const uniqueHeaders = headers.map(h => {
    if (!seen[h]) seen[h] = 0;
    seen[h]++;
    return seen[h] === 1 ? h : `${h}_${seen[h]}`;
  });
  const rows = raw.slice(headerRow).map(row =>
    uniqueHeaders.map((_, i) => sanitize(row[i] ?? null))
  );
  return { headers: uniqueHeaders, rows };
}

function inferSchema(headers, rows) {
  const typePriority = ["TEXT", "VARCHAR(255)", "DATETIME", "DOUBLE", "BIGINT", "TINYINT(1)"];
  return headers.map((_, colIdx) => {
    const types = new Set(
      rows.map(r => inferSqlType(r[colIdx])).filter(t => t !== "TEXT")
    );
    if (!types.size) return "TEXT";
    for (const t of typePriority) if (types.has(t)) return t;
    return "TEXT";
  });
}

async function createTable(conn, tableName, headers, colTypes, dropIfExists) {
  if (dropIfExists)
    await conn.execute(`DROP TABLE IF EXISTS \`${tableName}\``);
  const colDefs = headers.map((h, i) => `\`${h}\` ${colTypes[i]}`).join(",\n  ");
  const sql = `
CREATE TABLE IF NOT EXISTS \`${tableName}\` (
  id BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
  ${colDefs}
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;`;
  await conn.execute(sql);
  console.log(`✅ Table \`${tableName}\` prête.`);
}

async function insertRows(conn, tableName, headers, rows, batchSize) {
  if (!rows.length) { console.log("ℹ️  Aucune donnée à insérer."); return; }
  const cols    = headers.map(h => `\`${h}\``).join(", ");
  const ph      = headers.map(() => "?").join(", ");
  const baseSQL = `INSERT INTO \`${tableName}\` (${cols}) VALUES (${ph})`;
  let inserted = 0;
  for (let i = 0; i < rows.length; i += batchSize) {
    const batch = rows.slice(i, i + batchSize);
    await Promise.all(batch.map(row => conn.execute(baseSQL, row)));
    inserted += batch.length;
    process.stdout.write(`\r⏳ Insertion : ${inserted} / ${rows.length} lignes`);
  }
  console.log(`\n✅ ${inserted} lignes insérées dans \`${tableName}\`.`);
}

async function main() {
  console.log("📂 Lecture du fichier Excel…");
  const filePath = path.resolve(CONFIG.excelFile);
  const { headers, rows } = readExcel(filePath, CONFIG.sheetName, CONFIG.headerRow);
  console.log(`📊 ${rows.length} lignes × ${headers.length} colonnes détectées.`);
  console.log("   Colonnes :", headers.join(", "));
  const colTypes = inferSchema(headers, rows);
  console.log("   Types SQL inférés :", headers.map((h, i) => `${h}:${colTypes[i]}`).join(", "));
  console.log("\n🔌 Connexion à MySQL…");
  const conn = await mysql.createConnection(CONFIG.db);
  console.log("✅ Connecté.");
  try {
    await createTable(conn, CONFIG.tableName, headers, colTypes, CONFIG.dropIfExists);
    await insertRows(conn, CONFIG.tableName, headers, rows, CONFIG.batchSize);
    console.log("\n🎉 Import terminé avec succès !");
  } finally {
    await conn.end();
  }
}

main().catch(err => {
  console.error("❌ Erreur :", err.message);
  process.exit(1);
});