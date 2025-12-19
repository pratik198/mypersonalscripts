// const { MongoClient } = require("mongodb");
// const XLSX = require("xlsx");

// async function exportToExcel() {
//     const uri = 'mongodb://reader:Re5ads54LdIds!!@10.1.49.127:27017/voicegenie-saasProdDB?authSource=voicegenie-saasProdDB'; // replace with your MongoDB URI
//     const dbName = 'voicegenie-saasProdDB';       // replace with your DB name
//       const collectionName = "CallSessionHistories";

//   const client = new MongoClient(uri);

//   try {
//     await client.connect();
//     const db = client.db(dbName);
//     const collection = db.collection(collectionName);

//     const workspaceId = "6864e2bd7dfe62df019437e1";

//     let data = await collection
//       .find(
//         { workspaceId },
//         {
//           projection: {
//             _id: 0,
//             // callSessionHistoryId: 1,
//             // createdAt: 1,
//             // status: 1,
//             // customerNumber: 1,
//             // campaignName: 1,
//             // callAnswered: 1,
//             // email: 1,
//             // postCallResponsesTransformed: 1,
//             // voiceMailDetected: 1,
//             // callState: 1,
//             // dialerCallObject: 1,
//             voiceMailDetected:1,
//             dialerCallObject:1
//           }
//         }
//       )
//       .sort({ _id: -1 })
//       .toArray();

//     // Flatten nested fields so Excel can display them
//     data = data.map(doc => ({
//       ...doc,
//       createdAt: doc.createdAt ? new Date(doc.createdAt).toISOString() : "",
//       postCallResponsesTransformed: Array.isArray(doc.postCallResponsesTransformed)
//         ? JSON.stringify(doc.postCallResponsesTransformed)
//         : doc.postCallResponsesTransformed || ""
//     }));

//     // Convert to Excel
//     const worksheet = XLSX.utils.json_to_sheet(data);
//     const workbook = XLSX.utils.book_new();
//     XLSX.utils.book_append_sheet(workbook, worksheet, "CallSessionHistories");

//     XLSX.writeFile(workbook, "lee campaign_data.xlsx");
//     console.log("✅ Data exported successfully to campaign_data.xlsx");
//   } catch (err) {
//     console.error("❌ Error:", err);
//   } finally {
//     await client.close();
//   }
// }

// exportToExcel();

const { MongoClient } = require("mongodb");
const XLSX = require("xlsx");

async function exportToExcel() {
  const uri =
    "mongodb://reader:Re5ads54LdIds!!@10.1.49.127:27017/voicegenie-saasProdDB?authSource=voicegenie-saasProdDB"; // replace with your MongoDB URI
  const dbName = "voicegenie-saasProdDB"; // replace with your DB name
  const collectionName = "CallSessionHistories";

  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db(dbName);
    const collection = db.collection(collectionName);

    const workspaceId = "6864e2bd7dfe62df019437e1";

    let data = await collection
      .find(
        { workspaceId },
        {
          projection: {
            _id: 0,
            voiceMailDetected: 1,
            "dialerCallObject.Duration": 1, // only fetch CallDuration
            createdAt: 1
          },
        }
      )
      .sort({ _id: -1 })
      .toArray();

    // Flatten nested fields so Excel can display them
    data = data.map((doc) => ({
      voiceMailDetected: doc.voiceMailDetected,
      Duration: doc.dialerCallObject?.Duration
        ? parseInt(doc.dialerCallObject.Duration)
        : 0,
      createdAt: doc.createdAt ? new Date(doc.createdAt).toISOString() : "",
    }));

    // Convert to Excel
    const worksheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Duration");

    XLSX.writeFile(workbook, "lee_campaign_durations.xlsx");
    console.log("✅ Data exported successfully to lee_campaign_durations.xlsx");
  } catch (err) {
    console.error("❌ Error:", err);
  } finally {
    await client.close();
  }
}

exportToExcel();
