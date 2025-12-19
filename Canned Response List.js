// Install required packages first:
// npm install mongodb xlsx

const { MongoClient } = require('mongodb');
const XLSX = require('xlsx');

async function exportToExcel() {
  const uri = 'mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev'; // Replace with your MongoDB URI
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const database = client.db('ori-vodafone-dev');
    const collection = database.collection('cannedResponse');

    // Aggregation query with date formatting
    const cursor = collection.aggregate([
        {
          $project: {
            _id: 0, // Exclude MongoDB ID
            subHeading: 1,
            heading: 1,
            shortcut: 1,
            translated_en: { $arrayElemAt: ["$translated_messages.en", 0] },
            translated_hi: { $arrayElemAt: ["$translated_messages.hi", 0] },
            createdAt: {
              $dateToString: {
                date: "$createdAt",
                format: "%d/%m/%Y %H:%M:%S",
                timezone: "Asia/Kolkata"
              }
            },
            updatedAt: {
              $dateToString: {
                date: "$updatedAt",
                format: "%d/%m/%Y %H:%M:%S",
                timezone: "Asia/Kolkata"
              }
            }
          }
        }
      ]);
  
      const data = await cursor.toArray();
  
      // Convert to worksheet
      const ws = XLSX.utils.json_to_sheet(data);
  
      // Create workbook
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'KYC Data');
  
      // Write to file
      XLSX.writeFile(wb, 'kyc_export.xlsx');
      console.log('Excel file created successfully!');
    } finally {
      await client.close();
    }
  }
  
  exportToExcel().catch(console.error);