const { MongoClient, ObjectId } = require("mongodb");
const ExcelJS = require("exceljs");

async function exportOopsSessions() {
  const uri = 'mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev';
  const dbName = 'ori-vodafone-dev';

  const client = new MongoClient(uri);
  await client.connect();
  console.log("✅ Connected to MongoDB");

  const db = client.db(dbName);
  const chatLogs = db.collection("chat_logs");

  // Step 1: find all sessions that contain "Oops!" message
  const oopsSessions = await chatLogs
    .aggregate([
      {
        $match: {
          _id: {
            $gte: new ObjectId("68eaa2280000000000000000"),
            $lt: new ObjectId("68ebf3a80000000000000000")
          },
          "message.result.bot_messages.payload.text":
            "Oops! You need to say that again as I couldn't understand what you meant"
        }
      },
      { $group: { _id: "$sessionId" } }
    ])
    .toArray();

  const sessionIds = oopsSessions.map(s => s._id);
  console.log(`✅ Found ${sessionIds.length} sessions containing "Oops!"`);

  if (sessionIds.length === 0) {
    console.log("⚠️ No sessions found. Exiting...");
    await client.close();
    return;
  }

  // Step 2: get full conversation for those sessions
  const allChats = await chatLogs
    .aggregate([
      { $match: { sessionId: { $in: sessionIds } } },
      {
        $project: {
          sessionId: 1,
          createdAt: 1,
          messages: {
            $concatArrays: [
              {
                $map: {
                  input: { $ifNull: ["$message.result.messages", []] },
                  as: "u",
                  in: {
                    text: "$$u.payload.text",
                    timestamp: "$$u.timestamp",
                    role: "user"
                  }
                }
              },
              {
                $map: {
                  input: { $ifNull: ["$message.result.bot_messages", []] },
                  as: "b",
                  in: {
                    text: "$$b.payload.text",
                    timestamp: "$$b.timestamp",
                    role: "bot"
                  }
                }
              }
            ]
          }
        }
      },
      { $unwind: "$messages" },
      { $match: { "messages.text": { $ne: null } } },
      { $sort: { sessionId: 1, "messages.timestamp": 1 } },
      {
        $group: {
          _id: "$sessionId",
          chat: { $push: "$messages" },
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
    ])
    .toArray();

  console.log(`✅ Loaded full chat logs for ${allChats.length} sessions.`);

  // Step 3: Format messages as [ [user | bot], ... ]
  allChats.forEach(r => {
    const pairs = [];
    let tempUser = null;

    r.chat.forEach(msg => {
      if (msg.role === "user") {
        tempUser = msg.text;
      } else if (msg.role === "bot" && tempUser !== null) {
        pairs.push([tempUser, msg.text]);
        tempUser = null;
      } else if (msg.role === "bot" && tempUser === null) {
        // orphan bot message (no prior user message)
        pairs.push(["", msg.text]);
      }
    });

    // if user message at end without bot reply
    if (tempUser !== null) pairs.push([tempUser, ""]);

    r.chatFormatted = JSON.stringify(pairs, null, 1);
  });

  // Step 4: Write to Excel
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Oops Sessions");

  sheet.columns = [
    { header: "Session ID", key: "sessionId", width: 30 },
    { header: "Created At", key: "createdAt", width: 25 },
    { header: "Full Chat (User | Bot)", key: "chatFormatted", width: 150 }
  ];

  allChats.forEach(r => {
    sheet.addRow({
      sessionId: r.sessionId,
      createdAt: r.createdAt,
      chatFormatted: r.chatFormatted
    });
  });

  sheet.getRow(1).font = { bold: true };

  const fileName = "12th.xlsx";
  await workbook.xlsx.writeFile(fileName);
  console.log(`📁 Excel file saved as: ${fileName}`);

  await client.close();
  console.log("🔒 MongoDB connection closed.");
}

exportOopsSessions().catch(console.error);
