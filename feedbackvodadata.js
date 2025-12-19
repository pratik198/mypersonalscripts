const { MongoClient, ObjectId } = require("mongodb");
const XLSX = require("xlsx");

const uri = 'mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev';
const dbName = 'ori-vodafone-dev';

async function exportToExcel() {
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db(dbName);
    const collection = db.collection("feedbacks");

    // Query filter
    const query = {
      _id: {
        $gte: ObjectId("688bb6280000000000000000"), // June start
        $lt: ObjectId("68adfd280000000000000000")   // July start
        
      },
      journey: {
        $in: [
          "balance",
          "recharge",
          "e-bill",
          "Plan Details",
          "IR Pack Activation",
          "Bill Download",
          "Update Alternate Number",
          "credit limit",
          "statement of account",
          "general",
          "update email",
          "Send e-bill",
          "Billing",
          "Plan Change",
          "Bill Payment"
        ]
      }
    };

    // Projection
    const projection = {
      _id: 0,
      journey: 1,
      comments: 1,
      platform: 1,
      rating: 1
    };

    // Fetch data
    const data = await collection.find(query, { projection }).toArray();

    // Create a worksheet from data
    const worksheet = XLSX.utils.json_to_sheet(data);

    // Create a new workbook and append the worksheet
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Feedbacks");

    // Save to Excel file
    XLSX.writeFile(workbook, "feedbacksjuneeww.xlsx");

    console.log("✅ Export completed: feedbacksdata May.xlsx");
  } catch (err) {
    console.error("❌ Error exporting:", err);
  } finally {
    await client.close();
  }
}

exportToExcel();
