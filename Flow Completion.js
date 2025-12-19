const { MongoClient, ObjectId } = require("mongodb");
const ExcelJS = require("exceljs");

async function exportEventLogs() {
  const uri = "mongodb://reader:EduFirst_R3d0nl!!@172.31.61.98:27017/educationfirstProdDB?authSource=educationfirstProdDB";
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db("educationfirstProdDB");
    const collection = db.collection("event_logs");

    // Aggregation pipeline
    const pipeline = [
      {
        $match: {
            id: {
                $gte: ObjectId("68b494a80000000000000000"),
                $lt: ObjectId("68bdcf280000000000000000")
              },
          tag: "lead qualification version 1",
          type: "end"
        }
      },
      {
        $lookup: {
          from: "chat_sessions",
          localField: "sessionId",
          foreignField: "_id",
          as: "sessions"
        }
      },
      { $unwind: "$sessions" },
      {
        $group: {
          _id: {
            market: "$sessions.context_variables.market",
            sessionId: "$sessionId"
          }
        }
      },
      {
        $group: {
          _id: "$_id.market",
          uniqueSessionCount: { $sum: 1 }
        }
      }
    ];

    const results = await collection.aggregate(pipeline).toArray();

    // Create Excel workbook
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Event Logs Report");

    // Add header
    worksheet.columns = [
      { header: "Market", key: "market", width: 30 },
      { header: "Unique Session Count", key: "count", width: 25 }
    ];

    // Add data
    results.forEach(r => {
      worksheet.addRow({
        market: r._id,
        count: r.uniqueSessionCount
      });
    });

    // Save Excel file
    await workbook.xlsx.writeFile("Flow Completion.xlsx");
    console.log("✅ Excel file created: event_logs_report.xlsx");

  } catch (err) {
    console.error("❌ Error:", err);
  } finally {
    await client.close();
  }
}

exportEventLogs();
