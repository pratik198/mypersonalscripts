// // const MongoClient = require('mongodb').MongoClient;
// // const ExcelJS = require('exceljs');

// // const uri = "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";

// // async function run() {
// //     let client;

// //     try {
// //         client = await MongoClient.connect(uri, {
// //             useNewUrlParser: true,
// //             useUnifiedTopology: true
// //         });

// //         const db = client.db("ori-vodafone-dev");
// //         const collection = db.collection("wa_notifications");

// //         // Date range (1 Nov → 2 Nov IST converted to UTC)
// //         const startDate = new Date("2025-11-01T18:30:00.000Z");
// //         const endDate = new Date("2025-11-02T18:29:59.999Z");

// //         const query = {
// //             template: "port_out_stop_final1",
// //             createdAt: { $gte: startDate, $lte: endDate }
// //         };

// //         const projection = {
// //             _id: 1,
// //             createdAt: 1,
// //             phoneNumber: 1,
// //             type: 1,
// //             template: 1,
// //             status: 1,
// //             msgDelivered: 1,
// //             messageRead: 1,
// //             clicked: 1,
// //             failureDescription: 1
// //         };

// //         const results = await collection.find(query, { projection }).toArray();

// //         console.log("Total Records:", results.length);

// //         // Create Excel workbook
// //         const workbook = new ExcelJS.Workbook();
// //         const sheet = workbook.addWorksheet("WA_Report");

// //         // Header row
// //         sheet.addRow([
// //             "Date",
// //             "MSISDN",
// //             "Type",
// //             "Template",
// //             "Sent",
// //             "Delivered",
// //             "Message Read",
// //             "Clicked",
// //             "Failure Description"
// //         ]);

// //         // Add data rows
// //         results.forEach(row => {
// //             sheet.addRow([
// //                 row.createdAt ? row.createdAt.toISOString() : "-",
// //                 row.phoneNumber || "-",
// //                 row.type || "-",
// //                 row.template || "-",
// //                 row.status === "success" ? "Yes" : "No",
// //                 row.msgDelivered ? "Yes" : "No",
// //                 row.messageRead ? "Yes" : "No",
// //                 row.clicked ? "Yes" : "No",
// //                 row.failureDescription || "-"
// //             ]);
// //         });

// //         // Save file
// //         const filePath = "./wa_notifications_full_report.xlsx";
// //         await workbook.xlsx.writeFile(filePath);

// //         console.log("Excel file created:", filePath);

// //     } catch (error) {
// //         console.error("Error:", error);
// //     } finally {
// //         if (client) client.close();
// //     }
// // }

// // run();



// const MongoClient = require("mongodb").MongoClient;
// const ExcelJS = require("exceljs");

// const uri =
//   "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";

// async function run() {
//   let client;

//   try {
//     client = await MongoClient.connect(uri, {
//       useNewUrlParser: true,
//       useUnifiedTopology: true,
//     });

//     const db = client.db("ori-vodafone-dev");
//     const collection = db.collection("wa_notifications");

//     // Create Excel workbook
//     const workbook = new ExcelJS.Workbook();
//     const sheet = workbook.addWorksheet("WA_Report");

//     // Header row
//     sheet.addRow([
//       "Date",
//       "MSISDN",
//       "Type",
//       "Template",
//       "Sent",
//       "Delivered",
//       "Message Read",
//       "Clicked",
//       "Failure Description",
//     ]);

//     // LOOP FROM 1 NOV TO 19 NOV
//     for (let day = 1; day <= 19; day++) {
//       // IST Start of day → UTC
//       const startDate = new Date(`2025-11-${String(day).padStart(2, "0")}T00:00:00+05:30`);
//       const endDate = new Date(`2025-11-${String(day).padStart(2, "0")}T23:59:59+05:30`);

//       // Convert to UTC automatically by JS
//       const utcStart = new Date(startDate.toISOString());
//       const utcEnd = new Date(endDate.toISOString());

//       console.log(`Fetching data for: 2025-11-${day}`);

//       const query = {
//         template: "port_out_stop_final1",
//         createdAt: { $gte: utcStart, $lte: utcEnd },
//       };

//       const projection = {
//         _id: 1,
//         createdAt: 1,
//         phoneNumber: 1,
//         type: 1,
//         template: 1,
//         status: 1,
//         msgDelivered: 1,
//         messageRead: 1,
//         clicked: 1,
//         failureDescription: 1,
//       };

//       // SAFEST PRODUCTION WAY → STREAM DATA CURSOR
//       const cursor = collection.find(query, { projection });

//       while (await cursor.hasNext()) {
//         const row = await cursor.next();

//         sheet.addRow([
//           row.createdAt ? row.createdAt.toISOString() : "-",
//           row.phoneNumber || "-",
//           row.type || "-",
//           row.template || "-",
//           row.status === "success" ? "Yes" : "No",
//           row.msgDelivered ? "Yes" : "No",
//           row.messageRead ? "Yes" : "No",
//           row.clicked ? "Yes" : "No",
//           row.failureDescription || "-",
//         ]);
//       }
//     }

//     // Save Excel file
//     const filePath = "./wa_notifications_full_report_nov1_to_19.xlsx";
//     await workbook.xlsx.writeFile(filePath);

//     console.log("\nExcel file created successfully:", filePath);
//   } catch (error) {
//     console.error("Error:", error);
//   } finally {
//     if (client) client.close();
//   }
// }

// run();


// const MongoClient = require("mongodb").MongoClient;
// const ExcelJS = require("exceljs");

// const MongoClient = require("mongodb").MongoClient;
// const ExcelJS = require("exceljs");

// const uri =
//   "mongodb://reader:or!Tker97de-re82!@10.0.51.81:27017/tvs-oneBotProdDB?authSource=tvs-oneBotProdDB";

// async function run() {
//   let client;

//   try {
//     client = await MongoClient.connect(uri, {
//       useNewUrlParser: true,
//       useUnifiedTopology: true,
//     });

//     const db = client.db("tvs-oneBotProdDB");
//     const collection = db.collection("genaianalytics");

//     // Create Excel workbook
//     const workbook = new ExcelJS.Workbook();
//     const sheet = workbook.addWorksheet("GENAI_Report");

//     // Header row (same strict style)
//     sheet.addRow([
//       "Date",
//       "Session ID",
//       "Customer Message",
//       "Generated Message",
//       "Knowledge Source",
//       "Chat History",
//     ]);

//     // LOOP FROM 10 NOV TO 25 NOV
//     for (let day = 10; day <= 25; day++) {
//       // IST Start of day → UTC
//       const startDate = new Date(
//         `2025-11-${String(day).padStart(2, "0")}T00:00:00+05:30`
//       );
//       const endDate = new Date(
//         `2025-11-${String(day).padStart(2, "0")}T23:59:59+05:30`
//       );

//       // Convert to UTC automatically by JS
//       const utcStart = new Date(startDate.toISOString());
//       const utcEnd = new Date(endDate.toISOString());

//       console.log(`Fetching data for: 2025-11-${day}`);

//       const query = {
//         customerMessageTimestamp: { $gte: utcStart, $lte: utcEnd },
//       };

//       const projection = {
//         _id: 1,
//         sessionId: 1,
//         customerMessage: 1,
//         generatedMessage: 1,
//         knowledgeSource: 1,
//         chatHistory: 1,
//         customerMessageTimestamp: 1,
//       };

//       // SAFEST PRODUCTION WAY → STREAM DATA CURSOR
//       const cursor = collection.find(query, { projection });

//       while (await cursor.hasNext()) {
//         const row = await cursor.next();

//         sheet.addRow([
//           row.customerMessageTimestamp
//             ? row.customerMessageTimestamp.toISOString()
//             : "-",
//           row.sessionId || "-",
//           row.customerMessage || "-",
//           row.generatedMessage || "-",
//           row.knowledgeSource || "-",
//           JSON.stringify(row.chatHistory || []),
//         ]);
//       }
//     }

//     // Save Excel file
//     const filePath = "./genai_report_10_to_25_nov.xlsx";
//     await workbook.xlsx.writeFile(filePath);

//     console.log("\nExcel file created successfully:", filePath);
//   } catch (error) {
//     console.error("Error:", error);
//   } finally {
//     if (client) client.close();
//   }
// }

// run();


const MongoClient = require("mongodb").MongoClient;
const ExcelJS = require("exceljs");

const uri =
  "mongodb://reader:or!Tker97de-re82!@10.0.51.81:27017/tvs-oneBotProdDB?authSource=tvs-oneBotProdDB";

async function run() {
  let client;

  try {
    client = await MongoClient.connect(uri, {
      useNewUrlParser: true,
      useUnifiedTopology: true,
    });

    const db = client.db("tvs-oneBotProdDB");
    const collection = db.collection("genaianalytics");

    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet("GENAI_10_25");

    sheet.addRow([
      "Date",
      "Created At",
      "Session ID",
      "Customer Message",
      "Generated Message",
      "Knowledge Source",
      "Chat History",
    ]);

    for (let day = 10; day <= 25; day++) {
      const startDate = new Date(
        `2025-11-${String(day).padStart(2, "0")}T00:00:00+05:30`
      );
      const endDate = new Date(
        `2025-11-${String(day).padStart(2, "0")}T23:59:59+05:30`
      );

      const utcStart = new Date(startDate.toISOString());
      const utcEnd = new Date(endDate.toISOString());

      console.log(`→ Fetching data for: 2025-11-${day}`);

      // ⭐ FIX — include both timestamps
      const query = {
        $or: [
          { customerMessageTimestamp: { $gte: utcStart, $lte: utcEnd } },
          { createdAt: { $gte: utcStart, $lte: utcEnd } }
        ]
      };

      const projection = {
        createdAt: 1,
        sessionId: 1,
        customerMessage: 1,
        generatedMessage: 1,
        knowledgeSource: 1,
        chatHistory: 1,
        customerMessageTimestamp: 1,
      };

      const cursor = collection.find(query, { projection });

      while (await cursor.hasNext()) {
        const row = await cursor.next();

        sheet.addRow([
          row.customerMessageTimestamp
            ? row.customerMessageTimestamp.toISOString()
            : "-",
          row.createdAt ? row.createdAt.toISOString() : "-",
          row.sessionId || "-",
          row.customerMessage || "-",
          row.generatedMessage || "-",
          JSON.stringify(row.knowledgeSource || []),
          JSON.stringify(row.chatHistory || [], null, 2),
        ]);
      }
    }

    const filePath = "./genai_10_to_25_full_fixed.xlsx";
    await workbook.xlsx.writeFile(filePath);

    console.log(`✔ File created: ${filePath}`);
  } catch (error) {
    console.error(error);
  } finally {
    if (client) client.close();
  }
}

run();
