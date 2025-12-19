const { MongoClient, ObjectId } = require("mongodb");
const XLSX = require("xlsx");

const MONGO_URI =
  "mongodb://reader:qMAf1aQTSvpe_5gu!q@10.0.51.206:27017/indigoProdDB?authSource=indigoProdDB";
const DB_NAME = "indigoProdDB";

async function run() {
  const client = new MongoClient(MONGO_URI, { useUnifiedTopology: true });

  try {
    await client.connect();
    console.log("Connected to MongoDB");

    const db = client.db(DB_NAME);

    const pipeline = [
      {
        $match: {
          tag: {
            $in: [
              "crew_logistics",
              "crew_control",
              "ops_control",
              "flight_dispatch",
            ],
          },
          type: "start",
          _id: {
            $gte: ObjectId("6910dda80000000000000000"),
            $lt: ObjectId("692c8d280000000000000000"),
          },
        },
      },

      {
        $lookup: {
          from: "session-info",
          localField: "sessionId",
          foreignField: "sessionId",
          as: "sessionData",
        },
      },
      { $unwind: "$sessionData" },

      {
        $match: {
          "sessionData.userInfo.crewIgCode": { $exists: true, $ne: "" },
        },
      },

      // 🔹 Lookup Agent Name from adminusers using Agent Landed ID (psid)
      {
        $lookup: {
          from: "adminusers",
          localField: "sessionData.firstAssignedAgent",
          foreignField: "psid",
          as: "agentData",
        },
      },
      {
        $unwind: {
          path: "$agentData",
          preserveNullAndEmptyArrays: true,
        },
      },

      {
        $project: {
          _id: 0,
          SessionId: "$sessionData.sessionId",
          Tag: "$tag",
          SessionCreatedAt: "$sessionData.createdAt",
          IGA_Code: "$sessionData.userInfo.crewIgCode",
          Name: "$sessionData.userInfo.crewname",
          Rank: "$sessionData.userInfo.crewrank",

          Department: {
            $ifNull: [
              "$sessionData.userInfo.customerGroup",
              {
                $ifNull: ["$sessionData.customerGroup", "N/A"],
              },
            ],
          },

          "Live Chat Initiated": {
            $cond: [
              { $eq: ["$sessionData.chatAssigned", "true"] },
              "Yes",
              "No",
            ],
          },

          "Agent Landed": {
            $ifNull: ["$sessionData.firstAssignedAgent", "N/A"],
          },

          // ✅ NEW COLUMN
          "Agent Name": {
            $ifNull: ["$agentData.pseudoName", "N/A"],
          },

          Rerouted: {
            $cond: [
              { $eq: ["$sessionData.escalate", "true"] },
              "Yes",
              "No",
            ],
          },
        },
      },

      { $sort: { SessionCreatedAt: 1 } },
    ];

    const results = await db
      .collection("event_logs")
      .aggregate(pipeline)
      .toArray();

    console.log(`Fetched ${results.length} records`);

    // Convert ObjectId to string
    results.forEach((r) => {
      if (r.SessionId) r.SessionId = r.SessionId.toString();
    });

    const worksheet = XLSX.utils.json_to_sheet(results);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "EventLogs");

    const filename = "event_logs30.xlsx";
    XLSX.writeFile(workbook, filename);

    console.log(`Excel file created: ${filename}`);
  } catch (error) {
    console.error("Error:", error);
  } finally {
    await client.close();
  }
}

run();
