const { MongoClient, ObjectId } = require("mongodb");
const ExcelJS = require("exceljs");

async function exportChatSessions() {
  const uri = "mongodb://reader:EduFirst_R3d0nl!!@172.31.61.98:27017/educationfirstProdDB?authSource=educationfirstProdDB";
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db("educationfirstProdDB");
    const collection = db.collection("chat_sessions");

    // Aggregation pipeline
    const pipeline = [
      {
        $match: {
          _id: {
            $gte: ObjectId("68b494a80000000000000000"),
            $lt: ObjectId("68bdcf280000000000000000")
          },
          platformName: "whatsapp",
          "context_variables.flowName": "leadQual"
        }
      },
      {
        $group: {
          _id: "$context_variables.market",
          count: { $sum: 1 }
        }
      }
    ];

    const results = await collection.aggregate(pipeline).toArray();

    // Create Excel workbook
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Chat Sessions Report");

    // Add header
    worksheet.columns = [
      { header: "Market", key: "market", width: 30 },
      { header: "Count", key: "count", width: 15 }
    ];

    // Add data
    results.forEach(r => {
      worksheet.addRow({
        market: r._id,
        count: r.count
      });
    });

    // Save Excel file
    await workbook.xlsx.writeFile("Total Sessions By Market.xlsx");
    console.log("✅ Excel file created: chat_sessions_report.xlsx");

  } catch (err) {
    console.error("❌ Error:", err);
  } finally {
    await client.close();
  }
}

exportChatSessions();
