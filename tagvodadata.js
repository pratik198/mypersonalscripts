const { MongoClient, ObjectId } = require("mongodb");
const XLSX = require("xlsx");

const uri = 'mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev';
const dbName = 'ori-vodafone-dev';

async function exportToExcel() {
  const client = new MongoClient(uri);
  try {
    await client.connect();
    const db = client.db(dbName);
    const collection = db.collection("event_logs");

    const results = await collection.aggregate([
      {
        $match: {
          _id: {
            $gte: ObjectId("67fd54280000000000000000"),
            $lt: ObjectId("67f56b280000000000000000")
          },
          type: "start",
          tag: {
            $in: [
              "digital_sim",
              "postpaid_help",
              "Internet/connectivity/call drop/voice clarity issue",
              "recharge/plan activation",
              "eSIM transfer without confirmation",
              "Alternate Number Alert",
              "activate roaming pack",
              "talk to agent",
              "number collection",
              "others"
            ]
          }
        }
      },
      {
        $lookup: {
          from: "session-info",
          localField: "sessionId",
          foreignField: "sessionId",
          as: "agentInfo"
        }
      },
      { $unwind: "$agentInfo" },
      {
        $match: {
          "agentInfo.firstInqueueTime": { $exists: true }
        }
      },
      {
        $lookup: {
          from: "chat_sessions",
          localField: "sessionId",
          foreignField: "_id",
          as: "chatSession"
        }
      },
      { $unwind: "$chatSession" },
      {
        $group: {
          _id: {
            tag: "$tag",
            segment: "$chatSession.context_variables.segment"
          },
          count: { $sum: 1 }
        }
      },
      { $sort: { count: -1 } }
    ]).toArray();

    // Transform to flat array for Excel
    const data = results.map(item => ({
      tag: item._id.tag,
      segment: item._id.segment,
      count: item.count
    }));

    // Convert to worksheet
    const worksheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "TagReport");

    // Write to Excel file
    XLSX.writeFile(workbook, "tag_segment_report.xlsx");
    console.log("✅ Excel file generated: tag_segment_report.xlsx");
  } catch (err) {
    console.error("❌ Error:", err);
  } finally {
    await client.close();
  }
}

exportToExcel();