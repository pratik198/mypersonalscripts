const { MongoClient } = require("mongodb");
const XLSX = require("xlsx");
const moment = require("moment");

// MongoDB connection (READ-ONLY USER – SAFE)
const MONGO_URI =
  "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";

const DB_NAME = "ori-vodafone-dev";
const COLLECTION = "wa_notifications";

// Date range (edit if needed)
// const START_DATE = moment("2025-11-01");
const START_DATE = moment("2025-12-01");
const END_DATE = moment("2025-12-15");

// Excel file name
const FILE_NAME = `port_out_stop_${moment().format("YYYYMMDD_HHmmss")}.xlsx`;

async function exportToExcel() {
  const client = new MongoClient(MONGO_URI);
  await client.connect();

  console.log("✅ Connected to MongoDB (READ ONLY)");

  const db = client.db(DB_NAME);
  const collection = db.collection(COLLECTION);

  let finalData = [];
  let currentDate = START_DATE.clone();

  while (currentDate.isSameOrBefore(END_DATE)) {
    const dayStart = currentDate.startOf("day").toDate();
    const dayEnd = currentDate.endOf("day").toDate();

    console.log(`📅 Fetching data for ${moment(dayStart).format("YYYY-MM-DD")}`);

    const pipeline = [
      {
        $match: {
          template: "port_out_stop_final1",
          createdAt: {
            $gte: dayStart,
            $lte: dayEnd
          }
        }
      },
      {
        $project: {
          _id: 0,
          Date: "$createdAt",
          MSISDN: "$userInfo.msisdn",
          Type: "$type",
          Template: "$template",
          Sent: { $eq: ["$status", "success"] },
          Delivered: { $eq: ["$msgDelivered", true] },
          MessageRead: {
            $cond: [{ $ifNull: ["$msgReadAt", false] }, true, false]
          },
          Clicked: {
            $cond: [{ $ifNull: ["$clickedAt", false] }, true, false]
          },
          FailureDescription: { $ifNull: ["$failureDescription", ""] }
        }
      }
    ];

    const data = await collection
      .aggregate(pipeline, { allowDiskUse: true })
      .toArray();

    const formattedData = data.map(row => ({
      Date: moment(row.Date).format("YYYY-MM-DD HH:mm:ss"),
      MSISDN: row.MSISDN ? Number(row.MSISDN).toFixed(0) : "",
      Type: row.Type,
      Template: row.Template,
      Sent: row.Sent,
      Delivered: row.Delivered,
      "Message Read": row.MessageRead,
      Clicked: row.Clicked,
      "Failure Description": row.FailureDescription
    }));

    finalData.push(...formattedData);

    currentDate.add(1, "day");
  }

  // Write single Excel file
  const worksheet = XLSX.utils.json_to_sheet(finalData);
  const workbook = XLSX.utils.book_new();

  XLSX.utils.book_append_sheet(workbook, worksheet, "Notifications");
  XLSX.writeFile(workbook, FILE_NAME);

  console.log("✅ Excel exported successfully:", FILE_NAME);
  await client.close();
}

exportToExcel().catch(console.error);