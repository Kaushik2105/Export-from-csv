const fs = require("fs");
const path = require("path");
const { Pool } = require("pg");
const XLSX = require("xlsx");
const { createObjectCsvWriter } = require("csv-writer");
require("dotenv").config();

// ─── DB Config from .env ───────────────────────────────────────────────
const pool = new Pool({
  host: process.env.DB_HOST,
  port: parseInt(process.env.DB_PORT || "5432"),
  user: process.env.DB_USER,
  password: process.env.DB_PASSWORD,
  database: process.env.DB_NAME,
  ssl: { rejectUnauthorized: false },
});

// ─── Config ────────────────────────────────────────────────────────────
const INPUT_FILE = path.resolve(__dirname, "US_accounting_last 6 bootcamps.xlsx");
const OUTPUT_CSV = path.resolve(__dirname, "US_accounting_last 6 bootcamps_output2.csv");

// ─── Helpers ───────────────────────────────────────────────────────────

/**
 * Reads phone_code and phone_number columns from the input Excel (.xlsx) file.
 * Concatenates them (e.g. "+1" + "1234567890" = "+11234567890") and returns
 * all phone numbers as an array for batch querying.
 */
function readPhoneNumbersFromExcel(filePath) {
  if (!fs.existsSync(filePath)) {
    throw new Error(`Input file not found at: ${filePath}`);
  }

  const workbook = XLSX.readFile(filePath);
  const sheetName = workbook.SheetNames[0]; // Read the first sheet
  const sheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(sheet);

  console.log(`📊 Reading sheet: "${sheetName}" (${rows.length} rows)`);

  const phoneNumbers = [];

  for (const row of rows) {
    const keys = Object.keys(row);

    // Find the phone_code column (case-insensitive)
    const codeKey = keys.find((k) =>
      ["phone_code", "phone code", "phonecode", "country_code", "country code"].includes(
        k.trim().toLowerCase()
      )
    );

    // Find the phone_number column (case-insensitive)
    const numberKey = keys.find((k) =>
      ["phone_number", "phone number", "phone_no", "phone", "phonenumber"].includes(
        k.trim().toLowerCase()
      )
    );

    if (numberKey && row[numberKey]) {
      const code = codeKey && row[codeKey] ? row[codeKey].toString().trim() : "";
      const number = row[numberKey].toString().trim().replace(/[\s\-()]/g, "");

      // Concat phone_code + phone_number
      const fullPhone = code + number;

      if (fullPhone) {
        phoneNumbers.push(fullPhone);
      }
    }
  }

  return phoneNumbers;
}

/**
 * Queries the database for records matching the given phone numbers.
 * Uses call_to_number to match against the phone numbers from the CSV.
 */
async function queryDatabase(phoneNumbers) {
  if (phoneNumbers.length === 0) {
    console.log("⚠️  No phone numbers found in input CSV.");
    return [];
  }

  console.log(`📞 Found ${phoneNumbers.length} phone numbers. Querying database...`);

  // Query using ANY to match call_to_number against the phone number list
  const query = `
    SELECT
      agent_name,
      DATE("createdAt") AS "created_date",
      s3_transcript_url,
      call_to_number AS phone_no
    FROM recordings
    WHERE call_to_number = ANY($1::text[]) and transcript_status = 'generated' and call_status='answered'
  `;

  const client = await pool.connect();
  try {
    const result = await client.query(query, [phoneNumbers]);
    console.log(`✅ Found ${result.rows.length} records in the database.`);
    return result.rows;
  } finally {
    client.release();
  }
}

/**
 * Writes the results to an output CSV file.
 */
async function writeOutputCsv(records) {
  if (records.length === 0) {
    console.log("⚠️  No records to export.");
    return;
  }

  const csvWriter = createObjectCsvWriter({
    path: OUTPUT_CSV,
    header: [
      { id: "agent_name", title: "Agent Name" },
      { id: "created_date", title: "Created Date" },
      { id: "s3_transcript_url", title: "S3 Transcript URL" },
      { id: "phone_no", title: "Phone No" },
    ],
  });

  // Format dates before writing
  const formatted = records.map((r) => ({
    ...r,
    created_date: r.created_date
      ? new Date(r.created_date).toISOString().replace("T", " ").substring(0, 19)
      : "",
  }));

  await csvWriter.writeRecords(formatted);
  console.log(`📁 Output CSV saved to: ${OUTPUT_CSV}`);
}

// ─── Main ──────────────────────────────────────────────────────────────
async function main() {
  console.log("🚀 Starting CSV Export from DB...\n");

  try {
    // Step 1: Read phone numbers from input Excel file
    const phoneNumbers = readPhoneNumbersFromExcel(INPUT_FILE);
    console.log(`📄 Phone numbers extracted: ${phoneNumbers.length}`);

    if (phoneNumbers.length > 0) {
      console.log(`   Sample: ${phoneNumbers.slice(0, 5).join(", ")}${phoneNumbers.length > 5 ? " ..." : ""}`);
    }

    // Step 2: Query the database
    const records = await queryDatabase(phoneNumbers);

    // Step 3: Write output CSV
    await writeOutputCsv(records);

    console.log("\n✅ Done!");
  } catch (err) {
    console.error("❌ Error:", err.message);
  } finally {
    await pool.end();
  }
}

main();
