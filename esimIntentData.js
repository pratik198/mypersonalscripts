const { MongoClient } = require("mongodb");
const XLSX = require("xlsx");

const MONGO_URI =
  "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";

const DB_NAME = "ori-vodafone-dev";
const COLLECTION_NAME = "event_logs";

// 🔁 DATE RANGE
const START_DATE = new Date("2025-11-15T00:00:00.000+05:30");
const END_DATE = new Date("2025-11-30T23:59:59.999+05:30");

async function run() {
  const client = new MongoClient(MONGO_URI, {
    useUnifiedTopology: true,
  });

  const finalData = []; // 👈 all days data stored here

  try {
    await client.connect();
    console.log("✅ Connected to MongoDB");

    const db = client.db(DB_NAME);
    const collection = db.collection(COLLECTION_NAME);

    let currentDate = new Date(START_DATE);

    while (currentDate <= END_DATE) {
      const dayStart = new Date(currentDate);
      const dayEnd = new Date(currentDate);
      dayEnd.setHours(23, 59, 59, 999);

      console.log(
        `📅 Fetching data for ${dayStart.toISOString().slice(0, 10)}`
      );

      const pipeline = [
        {
          $match: {
            type: "start",
            tag: "digital_sim",
            createdAt: {
              $gte: dayStart,
              $lt: dayEnd,
            },
          },
        },
        {
          $project: {
            _id: 1,
            psid: 1,
            sessionId: 1,
            createdAt: 1,
            platform: "$metadata.platformName",
            intent: { $literal: "digital_sim" },
          },
        },
      ];

      const dayData = await collection
        .aggregate(pipeline, { allowDiskUse: true })
        .toArray();

      console.log(`➡️ Records fetched: ${dayData.length}`);

      finalData.push(...dayData);

      // move to next day
      currentDate.setDate(currentDate.getDate() + 1);
    }

    // 📊 WRITE SINGLE EXCEL FILE
    if (finalData.length > 0) {
      const worksheet = XLSX.utils.json_to_sheet(finalData);
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, "digital_sim");

      const fileName = "digital_sim_Nov_2025.xlsx";
      XLSX.writeFile(workbook, fileName);

      console.log(`📄 Single Excel generated: ${fileName}`);
    } else {
      console.log("⚠️ No data found for given range");
    }
  } catch (err) {
    console.error("❌ Error:", err);
  } finally {
    await client.close();
    console.log("🔒 MongoDB connection closed");
  }
}

run();
