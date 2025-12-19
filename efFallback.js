// install dependencies first:
// npm install mongodb exceljs

const { MongoClient, ObjectId } = require("mongodb");
const ExcelJS = require("exceljs");

async function exportFallbacksToExcel() {
  const uri = "mongodb://reader:EduFirst_R3d0nl!!@172.31.61.98:27017/educationfirstProdDB?authSource=educationfirstProdDB";
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db("educationfirstProdDB");

    const results = await db.collection("chat_sessions").aggregate([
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
        $lookup: {
          from: "chat_logs",
          let: { sessionId: "$_id" },
          pipeline: [
            {
              $match: {
                $expr: { $eq: ["$sessionId", "$$sessionId"] },
                sender: "chatbot",
                "wa_msgData.message_id": "591a7912acccae01c3ff49d5"
              }
            }
          ],
          as: "fallbackLogs"
        }
      },
      {
        $addFields: {
          fallbackCount: { $size: "$fallbackLogs" }
        }
      },
      {
        $group: {
          _id: null,
          totalFallbacks: { $sum: "$fallbackCount" }
        }
      }
    ]).toArray();

    console.log("Aggregation Results:", results);

    // === Export to Excel ===
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Fallback Data");

    worksheet.columns = [
      { header: "Total Fallbacks", key: "totalFallbacks", width: 20 }
    ];

    results.forEach(row => {
      worksheet.addRow({
        totalFallbacks: row.totalFallbacks
      });
    });

    await workbook.xlsx.writeFile("fallback_report.xlsx");
    console.log("✅ Excel file saved as fallback_report.xlsx");

  } catch (err) {
    console.error("Error:", err);
  } finally {
    await client.close();
  }
}

exportFallbacksToExcel();
