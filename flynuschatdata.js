const { MongoClient, ObjectId } = require("mongodb");
const XLSX = require("xlsx");
const fs = require("fs");
const path = require("path");

const MONGO_URI =
  "mongodb://reader:asFLkljdlna34!_L!@10.0.0.103:27017/flynasProdDB?authSource=flynasProdDB";

const DB_NAME = "flynasProdDB";

// Convert JS date → ObjectId timestamp boundary
const objectIdFromDate = function (date) {
  return new ObjectId(
    Math.floor(date.getTime() / 1000).toString(16) + "0000000000000000"
  );
};

const EXCEL_FILE = path.join(__dirname, "AllMonths_AgentChat.xlsx");

// Date Range
const RANGE_START = new Date("2025-10-30T18:30:00.000Z");
const RANGE_END = new Date("2025-10-31T18:30:00.000Z");

// Excel max cell limit
const MAX_EXCEL_CELL = 32767;
function safeExcelText(text) {
  if (!text) return "";
  if (text.length <= MAX_EXCEL_CELL) return text;
  return text.slice(0, MAX_EXCEL_CELL - 100) + "\n...[TRUNCATED]...";
}

async function run() {
  const client = new MongoClient(MONGO_URI, {
    useUnifiedTopology: true,
  });

  await client.connect();
  const db = client.db(DB_NAME);

  console.log("--------------------------------------------------");
  console.log("Connected to MongoDB");
  console.log("Starting Export...");
  console.log("--------------------------------------------------");

  // Load or create workbook
  let workbook;
  if (fs.existsSync(EXCEL_FILE)) {
    console.log(`Loaded existing Excel: ${EXCEL_FILE}`);
    workbook = XLSX.readFile(EXCEL_FILE);
  } else {
    workbook = XLSX.utils.book_new();
    console.log(`Created new Excel: ${EXCEL_FILE}`);
  }

  // DAILY LOOP
  let dayStart = new Date(RANGE_START);

  while (dayStart <= RANGE_END) {
    const dayEnd = new Date(dayStart.getTime() + 24 * 60 * 60 * 1000);

    const startId = objectIdFromDate(dayStart);
    const endId = objectIdFromDate(dayEnd);

    console.log(
      `\n🟦 Processing Day: ${dayStart.toISOString()} → ${dayEnd.toISOString()}`
    );
    console.log(`ObjectId Range: ${startId} — ${endId}`);

    // MAIN AGGREGATION
    const rows = await db
      .collection("chat_sessions")
      .aggregate(
        [
          { $match: { _id: { $gte: startId, $lt: endId } } },

          {
            $lookup: {
              from: "session-info",
              localField: "_id",
              foreignField: "sessionId",
              as: "sessionInfo",
            },
          },
          { $unwind: "$sessionInfo" },

          { $match: { "sessionInfo.firstAssignmentTime": { $exists: true } } },

          {
            $lookup: {
              from: "chat_logs",
              localField: "sessionInfo.sessionId",
              foreignField: "sessionId",
              as: "messages",
            },
          },

          {
            $addFields: {
              messages: {
                $filter: {
                  input: "$messages",
                  as: "m",
                  cond: {
                    $or: [
                      { $eq: ["$$m.sender", "admin"] },
                      {
                        $and: [
                          { $eq: ["$$m.sender", "customer"] },
                          {
                            $gte: [
                              "$$m.createdAt",
                              "$sessionInfo.firstAssignmentTime",
                            ],
                          },
                        ],
                      },
                    ],
                  },
                },
              },
            },
          },

          { $unwind: { path: "$messages", preserveNullAndEmptyArrays: true } },

          { $sort: { _id: 1, "messages.createdAt": 1 } },

          {
            $project: {
              sessionId: "$_id",
              language: { $ifNull: ["$context_variables.language", "NA"] },
              createdAt: 1,
              sender: "$messages.sender",
              text: {
                $cond: [
                  { $eq: ["$messages.sender", "customer"] },
                  {
                    $ifNull: [
                      {
                        $arrayElemAt: [
                          "$messages.message.result.messages.payload.text",
                          0,
                        ],
                      },
                      "",
                    ],
                  },
                  {
                    $ifNull: [
                      {
                        $arrayElemAt: [
                          "$messages.message.result.bot_messages.payload.text",
                          0,
                        ],
                      },
                      "",
                    ],
                  },
                ],
              },
            },
          },

          {
            $group: {
              _id: "$sessionId",
              language: { $first: "$language" },
              createdAt: { $first: "$createdAt" },
              chat: { $push: { sender: "$sender", text: "$text" } },
            },
          },

          {
            $project: {
              language: 1,
              createdAt: 1,
              fullChat: {
                $reduce: {
                  input: "$chat",
                  initialValue: "",
                  in: {
                    $concat: [
                      "$$value",
                      "$$this.sender",
                      ": ",
                      "$$this.text",
                      "\n",
                    ],
                  },
                },
              },
            },
          },
        ],
        { allowDiskUse: true }
      )
      .toArray();

    console.log(`➡ Sessions found: ${rows.length}`);

    // If this day has no data, continue
    if (rows.length === 0) {
      console.log(`⚠ No sessions for ${dayStart.toISOString().slice(0, 10)}`);
      dayStart = dayEnd;
      continue;
    }

    // WRITE TO EXCEL BY MONTH + LANGUAGE
    rows.forEach((r) => {
      const dt = new Date(r.createdAt);
      const month = dt.toLocaleString("en-US", { month: "short" });
      const lang = r.language === "ar" ? "AR" : "EN";

      const sheetName = `${month}_${lang}`;

      if (!workbook.Sheets[sheetName]) {
        console.log(`📄 Creating sheet: ${sheetName}`);
        workbook.Sheets[sheetName] = XLSX.utils.json_to_sheet([]);
        workbook.SheetNames.push(sheetName);
      }

      const sheet = workbook.Sheets[sheetName];
      const existing = XLSX.utils.sheet_to_json(sheet);

      existing.push({
        sessionId: r._id.toString(),
        createdAt: new Date(r.createdAt).toISOString().split("T")[0],
        language: r.language,
        fullChat: safeExcelText(r.fullChat), // <-- FIXED
      });

      workbook.Sheets[sheetName] = XLSX.utils.json_to_sheet(existing);
      console.log(`✔ Added → ${sheetName}`);
    });

    console.log(`✔ Completed day: ${dayStart.toISOString()}`);

    dayStart = dayEnd;
  }

  // --------------------------------------------------
  // SAFETY CHECK: Prevent "Workbook is empty"
  // --------------------------------------------------
  if (workbook.SheetNames.length === 0) {
    console.log("⚠ Workbook empty — creating placeholder sheet...");
    const ws = XLSX.utils.json_to_sheet([{ message: "No data found" }]);
    XLSX.utils.book_append_sheet(workbook, ws, "Empty");
  }

  // Save Excel
  XLSX.writeFile(workbook, EXCEL_FILE);
  console.log("\n--------------------------------------------------");
  console.log(`✅ Excel Saved → ${EXCEL_FILE}`);
  console.log("--------------------------------------------------");

  await client.close();
  console.log("MongoDB Closed.");
}

run().catch(console.error);
