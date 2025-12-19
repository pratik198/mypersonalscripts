// const { MongoClient } = require("mongodb");
// const ExcelJS = require("exceljs");

// const uri =
//   "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";

// async function run() {
//   const client = new MongoClient(uri, { useUnifiedTopology: true });

//   try {
//     await client.connect();
//     console.log("Connected to MongoDB");

//     const db = client.db("ori-vodafone-dev");
//     const collection = db.collection("session-info");

//     // --------------------------
//     // PIPELINE
//     // --------------------------
//     const pipeline = [
//       {
//         $match: {
//           createdAt: {
//             $gte: new Date("2025-11-01T00:00:00+05:30"),
//             $lt: new Date("2025-12-01T00:00:00+05:30")
//           }
//         }
//       },
//       {
//         $addFields: {
//           irEvents: {
//             $filter: {
//               input: "$chatJourneyHistory",
//               as: "e",
//               cond: { $eq: ["$$e.trigger", "transfer"] }
//             }
//           }
//         }
//       },
//       {
//         $addFields: {
//           irEvents: {
//             $filter: {
//               input: "$irEvents",
//               as: "ev",
//               cond: {
//                 $gte: [
//                   { $indexOfBytes: ["$$ev.data.currentQueue", "IR"] },
//                   0
//                 ]
//               }
//             }
//           }
//         }
//       },
//       {
//         $addFields: {
//           irTime: { $arrayElemAt: ["$irEvents.timeStamp", 0] }
//         }
//       },
//       { $match: { irTime: { $ne: null } } },
//       {
//         $addFields: {
//           irUTC: {
//             $dateToString: {
//               format: "%Y-%m-%d %H:%M:%S",
//               date: "$irTime"
//             }
//           }
//         }
//       },
//       {
//         $addFields: {
//           timeUTC: { $substr: ["$irUTC", 11, 5] }
//         }
//       },
//       {
//         $match: {
//           timeUTC: { $gte: "18:30", $lte: "23:00" }
//         }
//       },
//       {
//         $project: {
//           sessionId: 1,
//           createdAt: 1,
//           userInfo: 1,
//           customerGroup: 1
//           // irTime removed
//           // timeUTC removed
//         }
//       },
//       { $sort: { createdAt: 1 } }
//     ];

//     const results = await collection.aggregate(pipeline).toArray();
//     console.log(`Total IR Records: ${results.length}`);

//     // --------------------------
//     // CREATE EXCEL FILE
//     // --------------------------
//     const workbook = new ExcelJS.Workbook();
//     const sheet = workbook.addWorksheet("IR Report");

//     sheet.columns = [
//       { header: "Session ID", key: "sessionId", width: 30 },
//       { header: "Created At", key: "createdAt", width: 30 },
//       { header: "Customer Group", key: "customerGroup", width: 25 },
//       { header: "Phone No", key: "phone_no", width: 20 },
//       { header: "Customer Name", key: "customer_name", width: 25 },
//       { header: "Circle", key: "circle", width: 15 },
//       { header: "Segment", key: "segment", width: 15 }
//     ];

//     // Add each document
//     results.forEach(doc => {
//       sheet.addRow({
//         sessionId: doc.sessionId,
//         createdAt: doc.createdAt,
//         customerGroup: doc.customerGroup || doc.userInfo?.customerGroup || "",
//         phone_no: doc.userInfo?.phone_no || "",
//         customer_name: doc.userInfo?.customer_name || "",
//         circle: doc.userInfo?.circleName || "",
//         segment: doc.userInfo?.segment || ""
//       });
//     });

//     // Save Excel file
//     await workbook.xlsx.writeFile("IR_Transfer_Report_Nov2025.xlsx");
//     console.log("Excel file created: IR_Transfer_Report_Nov2025.xlsx");

//   } catch (err) {
//     console.error("Error:", err);
//   } finally {
//     await client.close();
//     console.log("MongoDB connection closed");
//   }
// }

// run();


const { MongoClient } = require("mongodb");
const ExcelJS = require("exceljs");

const uri =
  "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";

function convertUTCtoIST(dateString) {
  if (!dateString) return "";
  const d = new Date(dateString);
  d.setHours(d.getHours() + 5);
  d.setMinutes(d.getMinutes() + 30);
  return d.toISOString().replace("T", " ").substring(0, 19);
}

async function run() {
  const client = new MongoClient(uri, { useUnifiedTopology: true });

  try {
    await client.connect();
    console.log("Connected to MongoDB");

    const db = client.db("ori-vodafone-dev");
    const collection = db.collection("session-info");

    // --------------------------
    // PIPELINE
    // --------------------------
    const pipeline = [
      {
        $match: {
          createdAt: {
            $gte: new Date("2025-11-01T00:00:00+05:30"),
            $lt: new Date("2025-12-01T00:00:00+05:30")
          }
        }
      },
      {
        $addFields: {
          irEvents: {
            $filter: {
              input: "$chatJourneyHistory",
              as: "e",
              cond: { $eq: ["$$e.trigger", "transfer"] }
            }
          }
        }
      },
      {
        $addFields: {
          irEvents: {
            $filter: {
              input: "$irEvents",
              as: "ev",
              cond: {
                $gte: [
                  { $indexOfBytes: ["$$ev.data.currentQueue", "IR"] },
                  0
                ]
              }
            }
          }
        }
      },
      {
        $addFields: {
          irTime: { $arrayElemAt: ["$irEvents.timeStamp", 0] }
        }
      },
      { $match: { irTime: { $ne: null } } },
      {
        $addFields: {
          irUTC: {
            $dateToString: {
              format: "%Y-%m-%d %H:%M:%S",
              date: "$irTime"
            }
          }
        }
      },
      {
        $addFields: {
          timeUTC: { $substr: ["$irUTC", 11, 5] }
        }
      },
      {
        $match: {
          timeUTC: { $gte: "18:30", $lte: "23:00" }
        }
      },
      {
        $project: {
          sessionId: 1,
          createdAt: 1,
          irTime: 1,
          userInfo: 1,
          customerGroup: 1
        }
      },
      { $sort: { createdAt: 1 } }
    ];

    const results = await collection.aggregate(pipeline).toArray();
    console.log(`Total IR Records: ${results.length}`);

    // --------------------------
    // CREATE EXCEL FILE
    // --------------------------
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("IR Report");

    sheet.columns = [
      { header: "Session ID", key: "sessionId", width: 30 },
      { header: "Created At (IST)", key: "createdAt", width: 30 },
      { header: "IR Transfer Time (IST)", key: "irTimeIST", width: 30 },
      { header: "Customer Group", key: "customerGroup", width: 25 },
      { header: "Phone No", key: "phone_no", width: 20 },
      { header: "Customer Name", key: "customer_name", width: 25 },
      { header: "Circle", key: "circle", width: 15 },
      { header: "Segment", key: "segment", width: 15 }
    ];

    // Add each document
    results.forEach(doc => {
      sheet.addRow({
        sessionId: doc.sessionId,
        createdAt: doc.createdAt ? doc.createdAt.toISOString().replace("T", " ").substring(0, 19) : "",
        irTimeIST: convertUTCtoIST(doc.irTime),
        customerGroup: doc.customerGroup || doc.userInfo?.customerGroup || "",
        phone_no: doc.userInfo?.phone_no || "",
        customer_name: doc.userInfo?.customer_name || "",
        circle: doc.userInfo?.circleName || "",
        segment: doc.userInfo?.segment || ""
      });
    });

    // Save Excel file
    await workbook.xlsx.writeFile("IR_Transfer_Report_Nov2025.xlsx");
    console.log("Excel file created: IR_Transfer_Report_Nov2025.xlsx");

  } catch (err) {
    console.error("Error:", err);
  } finally {
    await client.close();
    console.log("MongoDB connection closed");
  }
}

run();
