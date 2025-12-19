

const { MongoClient } = require("mongodb");
const XLSX = require("xlsx");

const MONGO_URI = 'mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev';
const DB_NAME = 'ori-vodafone-dev';

const COLLECTION = "luis-utterances";

const INTENT_LABEL = "port_out"; // <-- change if needed
const LIMIT = 2000;                    // <-- change limit if you want

async function exportToExcel() {
  const client = new MongoClient(MONGO_URI);
  try {
    await client.connect();
    const db = client.db(DB_NAME);
    const col = db.collection(COLLECTION);

    // Query only the 'text' field for the given intentLabel
    const docs = await col.find(
      { intentLabel: INTENT_LABEL },
      { projection: { _id: 0, text: 1 } }
    )
    .sort({ _id: -1 })
    .limit(LIMIT)
    .toArray();

    // Clean/normalize: keep non-empty strings
    const rows = docs
      .map(d => (typeof d.text === "string" ? d.text.trim() : ""))
      .filter(t => t && t.length > 0)
      .map(t => ({ text: t }));

    // Create worksheet & workbook
    const ws = XLSX.utils.json_to_sheet(rows, { header: ["text"] });
    // Optional: make the column a bit wider
    ws["!cols"] = [{ wch: 60 }];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "utterances");

    const filename = `utterances_${INTENT_LABEL}.xlsx`;
    XLSX.writeFile(wb, filename);

    console.log(`✅ Exported ${rows.length} texts to ${filename}`);
  } catch (err) {
    console.error("❌ Error exporting texts:", err);
  } finally {
    await client.close();
  }
}

exportToExcel();