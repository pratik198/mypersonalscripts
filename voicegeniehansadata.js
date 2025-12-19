// install dependencies first:
// npm install mongodb xlsx

const { MongoClient, ObjectId } = require("mongodb");
const XLSX = require("xlsx");

async function exportCallHistoryToExcel() {
    const uri = 'mongodb://reader:Re5ads54LdIds!!@10.1.49.127:27017/voicegenie-saasProdDB?authSource=voicegenie-saasProdDB'; // replace with your MongoDB URI
    // const dbName = 'voicegenie-saasProdDB';       // replace with your DB name
      const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db("voicegenie-saasProdDB"); // replace with your DB name
    const collection = db.collection("CallSessionHistories");

    // Run your aggregation
    const pipeline = [
      {
        $match: {
          workspaceId: "677f59593b917f8cfc3cde71",
          _id: {
            $gte: ObjectId("686c12280000000000000000"),
            $lte: ObjectId("68c1c3a80000000000000000")
          }
        }
      },
      {
        $project: {
          _id: 0,
          workspaceId: 1,
          phoneNumber: 1,
          dialerType: 1,
          voiceMailDetected: 1,
          voipDetected: 1,
          duration: {
            $ifNull: [{ $toInt: "$dialerCallObject.Duration" }, 0]
          },
          callDuration: {
            $ifNull: [{ $toInt: "$dialerCallObject.CallDuration" }, 0]
          },
          billDuration: {
            $ifNull: [{ $toInt: "$dialerCallObject.BillDuration" }, 0]
          },
          billRate: "$dialerCallObject.BillRate"
        }
      }
    ];

    const results = await collection.aggregate(pipeline).toArray();

    if (results.length === 0) {
      console.log("No data found.");
      return;
    }

    // Convert results to worksheet
    const worksheet = XLSX.utils.json_to_sheet(results);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "CallHistories");

    // Write to Excel file
    XLSX.writeFile(workbook, "CallHistories.xlsx");

    console.log("✅ Export completed: CallHistories.xlsx");
  } catch (err) {
    console.error("Error:", err);
  } finally {
    await client.close();
  }
}

exportCallHistoryToExcel();
