// fallbacksessionchatvoda.js

const { MongoClient, ObjectId } = require("mongodb");
const ExcelJS = require("exceljs");

async function exportOopsSessions() {
    const uri = 'mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev';
    const dbName = 'ori-vodafone-dev';    // change this to your DB name

  const client = new MongoClient(uri);
  await client.connect();
  console.log("✅ Connected to MongoDB");

  const db = client.db(dbName);
  const chatLogs = db.collection("chat_logs");

  const pipeline = [
    {
      $match: {
        _id: {
          $gte: new ObjectId("68dd73280000000000000000"),
          $lt: new ObjectId("68dec4a80000000000000000")
        }
      }
    },
    { $unwind: "$message.result.bot_messages" },
    {
      $match: {
        "message.result.bot_messages.payload.text":
          "Oops! You need to say that again as I couldn't understand what you meant"
      }
    },
    { $group: { _id: "$sessionId" } },
    {
      $lookup: {
        from: "chat_logs",
        localField: "_id",
        foreignField: "sessionId",
        as: "chatLogs"
      }
    },
    { $unwind: "$chatLogs" },
    {
      $project: {
        sessionId: "$_id",
        createdAt: "$chatLogs.createdAt",
        messages: {
          $concatArrays: [
            {
              $map: {
                input: { $ifNull: ["$chatLogs.message.result.bot_messages", []] },
                as: "b",
                in: { text: "$$b.payload.text", timestamp: "$$b.timestamp" }
              }
            },
            {
              $map: {
                input: { $ifNull: ["$chatLogs.message.result.messages", []] },
                as: "u",
                in: { text: "$$u.payload.text", timestamp: "$$u.timestamp" }
              }
            }
          ]
        }
      }
    },
    { $unwind: "$messages" },
    { $match: { "messages.text": { $ne: null } } },
    { $sort: { "sessionId": 1, "messages.timestamp": 1 } },
    {
      $group: {
        _id: "$sessionId",
        chat: { $push: "$messages.text" },
        createdAt: { $min: "$createdAt" }
      }
    },
    {
      $project: {
        _id: 0,
        sessionId: "$_id",
        createdAt: {
          $dateToString: {
            format: "%d-%m-%Y %H:%M:%S",
            date: "$createdAt",
            timezone: "Asia/Kolkata"
          }
        },
        chat: 1
      }
    }
  ];

  console.log("▶️ Running aggregation...");
  const results = await chatLogs.aggregate(pipeline).toArray();
  console.log(`✅ Found ${results.length} sessions.`);

  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Oops Sessions");

  sheet.columns = [
    { header: "Session ID", key: "sessionId", width: 30 },
    { header: "Created At", key: "createdAt", width: 25 },
    { header: "Chat", key: "chat", width: 100 }
  ];

  results.forEach(r => {
    sheet.addRow({
      sessionId: r.sessionId,
      createdAt: r.createdAt,
      chat: r.chat.join(" | ")
    });
  });

  sheet.getRow(1).font = { bold: true };

  const fileName = "oops_sessions2th.xlsx";
  await workbook.xlsx.writeFile(fileName);
  console.log(`📁 Excel file saved as: ${fileName}`);

  await client.close();
  console.log("🔒 MongoDB connection closed.");
}

exportOopsSessions().catch(console.error);
