const { MongoClient, ObjectId } = require('mongodb');
const ExcelJS = require('exceljs');

async function exportToExcel() {
  const uri = 'mongodb://reader:VEmai7_0riRea9!!@10.0.18.152:27017/emailServiceVodafoneProd?authSource=emailServiceVodafoneProd'; // Replace with your Mongo URI
  const dbName = 'emailServiceVodafoneProd';           // Replace with your DB name
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db(dbName);
    const collection = db.collection('apiresponses');

    const results = await collection.aggregate([
      {
        $match: {
          _id: {
            $gte: ObjectId("686186280000000000000000"),
            $lt: ObjectId("6862d7a80000000000000000") 
          },
          isSuccess: false,
          //statusCode: { $in: [429] },
          tagName: { $in: ["otpGenerate", "customerLookup", "otpValidate2"] }
          // "request.url": {
          //   $regex: "^https://dxlgateway\\.vodafoneidea\\.com/dxl/customerManagement/v3/customer/lookup/[0-9]+$",
          //   $options: "i"
          // }
        }
      },
      {
        $project: {
          request: 1,
          response: 1
        }
      }
    ]).toArray();

    // Create Excel workbook
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('API Logs');

    // Define only two columns: Request and Response
    worksheet.columns = [
      { header: 'Request', key: 'request', width: 100 },
      { header: 'Response', key: 'response', width: 100 }
    ];

    // Add each document as a row
    results.forEach(doc => {
      worksheet.addRow({
        request: JSON.stringify(doc.request, null, 2),
        response: JSON.stringify(doc.response, null, 2)
      });
    });

    // Save the Excel file
    const filePath = './api_responses.xlsx';
    await workbook.xlsx.writeFile(filePath);
    console.log(`✅ Excel file saved to: ${filePath}`);

  } catch (error) {
    console.error('❌ Error:', error);
  } finally {
    await client.close();
  }
}

exportToExcel();
