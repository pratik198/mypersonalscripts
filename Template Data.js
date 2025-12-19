const { MongoClient, ObjectId } = require("mongodb");
const ExcelJS = require("exceljs");

async function exportWaNotifications() {
  const uri = "mongodb://reader:EduFirst_R3d0nl!!@172.31.61.98:27017/educationfirstProdDB?authSource=educationfirstProdDB";
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db("educationfirstProdDB");
    const collection = db.collection("wa_notifications");

    // Aggregation pipeline
    const pipeline = [
      {
        $match: {
            id: {
                $gte: ObjectId("68c072280000000000000000"),
                $lt: ObjectId("68d195a80000000000000000")
              },
          "userInfo.flowName": "leadQual"
        }
      },
      {
        $group: {
          _id: "$userInfo.market",
          count: { $sum: 1 }
        }
      }
    ];

    const results = await collection.aggregate(pipeline).toArray();

    // Create Excel workbook
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("WA Notifications Report");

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
    await workbook.xlsx.writeFile("Template Data.xlsx");
    console.log("✅ Excel file created: wa_notifications_report.xlsx");

  } catch (err) {
    console.error("❌ Error:", err);
  } finally {
    await client.close();
  }
}

exportWaNotifications();
