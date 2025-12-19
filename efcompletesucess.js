const { MongoClient, ObjectId } = require("mongodb");
const ExcelJS = require("exceljs");

async function exportChatSessions() {
  const uri = "mongodb://reader:EduFirst_R3d0nl!!@172.31.61.98:27017/educationfirstProdDB?authSource=educationfirstProdDB";
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db("educationfirstProdDB");
    const collection = db.collection("chat_sessions");

    // Aggregation pipeline for "Completed Success"
    const pipeline = [
      {
        $match: {
            id: {
                $gte: ObjectId("68b494a80000000000000000"),
                $lt: ObjectId("68bdcf280000000000000000")
              },
          platformName: "whatsapp",
          "context_variables.flowName": "leadQual"
        }
      },
      {
        $project: {
          statusJourney: {
            $setUnion: [{ $ifNull: ["$context_variables.statusJourney", []] }, []]
          },
          market: "$context_variables.market"
        }
      },
      {
        $addFields: {
          journeySize: { $size: "$statusJourney" }
        }
      },
      {
        $match: {
          journeySize: 1,
          statusJourney: { $in: ["Completed Success"] }
        }
      },
      {
        $group: {
          _id: "$market",
          count: { $sum: 1 }
        }
      }
    ];

    const results = await collection.aggregate(pipeline).toArray();

    // Create Excel workbook
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Completed Success Report");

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
    await workbook.xlsx.writeFile("completed_success_report.xlsx");
    console.log("✅ Excel file created: completed_success_report.xlsx");

  } catch (err) {
    console.error("❌ Error:", err);
  } finally {
    await client.close();
  }
}

exportChatSessions();
