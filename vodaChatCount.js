const { MongoClient } = require("mongodb");
const ExcelJS = require("exceljs");

const uri =
  "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";

async function run() {
  const client = new MongoClient(uri);
  await client.connect();

  const db = client.db("ori-vodafone-dev");
  const collection = db.collection("chat_logs");

  const messageText =
    "Thank you for contacting Vi chat service. We are currently unavailable to take your chat request. Please contact us during working hours from Monday to Sunday between 7:00 AM to 12 Midnight.";

  // Date range for 3rd & 4th December (IST → UTC conversion)
  const startDate = new Date("2025-12-02T18:30:00.000Z");
  const endDate = new Date("2025-12-04T18:30:00.000Z");

  const pipeline = [
    {
      $match: {
        "message.result.bot_messages.payload.text": messageText,
        createdAt: { $gte: startDate, $lt: endDate },
      },
    },
    {
      $addFields: {
        istDate: { $add: ["$createdAt", 5.5 * 60 * 60 * 1000] },
      },
    },
    {
      $addFields: {
        hourBucket: {
          $dateToString: { format: "%Y-%m-%d %H:00", date: "$istDate" },
        },
      },
    },
    {
      $group: {
        _id: "$hourBucket",
        phoneNumbers: { $addToSet: "$snapshot.context_snapshot.phone_no" },
        msgCount: { $sum: 1 },
      },
    },
    { $sort: { _id: 1 } },
  ];

  const results = await collection.aggregate(pipeline).toArray();

  // ----------------------- EXCEL EXPORT -------------------------
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("Hourwise Report");

  sheet.columns = [
    { header: "Hour", key: "hour", width: 25 },
    { header: "Phone Numbers", key: "phones", width: 60 },
    { header: "Message Count", key: "count", width: 20 },
  ];

  results.forEach((item) => {
    sheet.addRow({
      hour: item._id,
      phones: item.phoneNumbers.join(", "),
      count: item.msgCount,
    });
  });

  const fileName = "hourwise_report.xlsx";
  await workbook.xlsx.writeFile(fileName);

  console.log(`Excel file generated: ${fileName}`);

  await client.close();
}

run().catch((err) => console.error(err));
