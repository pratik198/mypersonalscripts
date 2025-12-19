// const { MongoClient } = require('mongodb');
// const xlsx = require('xlsx');

// async function getSuccessAndFailureCounts() {
//   const uri = "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev"; // Replace with your MongoDB connection string
//   const client = new MongoClient(uri);

//   try {
//     await client.connect();
//     console.log('Connected to MongoDB');

//     const database = client.db('ori-vodafone-dev'); // Replace with your database name
//     const collection = database.collection('apiresponses');

//     // Step 1: Aggregation query to fetch data
//     const pipeline = [
//       {
//         $match: {
//           _id: {
//             $gte: ObjectId("67eadf280000000000000000"),
//             $lte: ObjectId("67eafb480000000000000000")
//           },
//           "request.url": {
//             // $regex: "^https://dxlgateway.vodafoneidea.com/dxl/customerBill/v3/customerBill/[0-9]+\\?fields=lpcWaiverReceived"
//             // $regex: "^https://dxlgateway.vodafoneidea.com/dxl/customerMarketingProductAPI/v3/customerMarketingProduct/"
//             $regex: "^https://dxlgateway.vodafoneidea.com/dxl/productCatalogueManagement/v3/"
//           }
//         }
//       },
//       {
//         $sort: { _id: -1 }
//       },
//       {
//         $project: {
//           "request.url": 1,
//           "response": 1,
//           "isSuccess": 1
//         }
//       }
//     ];

//     const results = await collection.aggregate(pipeline).toArray();

//     // Step 2: Prepare data for Excel
//     const excelData = [["URL", "Status", "Response"]]; // Header row

//     results.forEach(doc => {
//       excelData.push([
//         doc.request.url, 
//         doc.isSuccess, 
//         JSON.stringify(doc.response) // Convert response object to string
//       ]);
//     });

//     // Step 3: Create Excel file
//     const workbook = xlsx.utils.book_new();

//     // Add sheet with URL, Status, and Response
//     const sheet = xlsx.utils.aoa_to_sheet(excelData);
//     xlsx.utils.book_append_sheet(workbook, sheet, "URL Status and Response");

//     // Write the Excel file
//     const fileName = "Api_response_11april.xlsx";
//     xlsx.writeFile(workbook, fileName);
//     console.log(`Excel file "${fileName}" has been created successfully.`);
//   } catch (error) {
//     console.error('Error occurred:', error);
//   } finally {
//     await client.close();
//     console.log('Disconnected from MongoDB');
//   }
// }

// // Helper function to convert string to ObjectId
// function ObjectId(id) {
//   const { ObjectId } = require('mongodb');
//   return new ObjectId(id);
// }

// // Run the script
// getSuccessAndFailureCounts();


const { MongoClient } = require('mongodb');
const xlsx = require('xlsx');

async function getSuccessAndFailureCounts() {
  const uri = "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";
  const client = new MongoClient(uri, { useUnifiedTopology: true }); // Added to fix deprecation warning

  try {
    await client.connect();
    console.log('Connected to MongoDB');

    const database = client.db('ori-vodafone-dev');
    const collection = database.collection('apiresponses');

    const pipeline = [
      {
        $match: {
          _id: {
            $gte: ObjectId("67eadf280000000000000000"),
            $lte: ObjectId("67ec30a80000000000000000")
          },
          "request.url": {
            $regex: "^https://dxlgateway.vodafoneidea.com/dxl/customerMarketingProductAPI/v3/customerMarketingProduct/"
}
        }
      },
      {
        $sort: { _id: -1 }
      },
      {
        $project: {
          "request.url": 1,
          // "response": 1,
          "isSuccess": 1
        }
      }
    ];

    const results = await collection.aggregate(pipeline).toArray();

    const excelData = [["URL", "Status", "Response"]];

    results.forEach(doc => {
      let responseStr = JSON.stringify(doc.response || {});
      
      // Truncate if exceeds Excel's limit
      if (responseStr.length > 32767) {
        responseStr = responseStr.substring(0, 32767);
        console.warn(`Truncated response for URL: ${doc.request.url}`);
      }

      excelData.push([
        doc.request.url, 
        doc.isSuccess ? 'Success' : 'Failure',
        responseStr
      ]);
    });

    const workbook = xlsx.utils.book_new();
    const sheet = xlsx.utils.aoa_to_sheet(excelData);
    xlsx.utils.book_append_sheet(workbook, sheet, "URL Status and Response");

    const fileName = "Api_response_1april.xlsx";
    xlsx.writeFile(workbook, fileName);
    console.log(`Excel file "${fileName}" created successfully.`);
  } catch (error) {
    console.error('Error:', error);
  } finally {
    await client.close();
    console.log('Disconnected from MongoDB');
  }
}

function ObjectId(id) {
  const { ObjectId } = require('mongodb');
  return new ObjectId(id);
}

getSuccessAndFailureCounts();