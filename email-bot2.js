const { MongoClient, ObjectId } = require('mongodb');
const ExcelJS = require('exceljs');
async function exportToExcel() {
  const uri = 'mongodb://reader:VEmai7_0riRea9!!@10.0.18.152:27017/emailServiceVodafoneProd?authSource=emailServiceVodafoneProd';
  const dbName = 'emailServiceVodafoneProd';
  const client = new MongoClient(uri, { useUnifiedTopology: true });
  try {
    await client.connect();
    const db = client.db(dbName);
    const collection = db.collection('apiresponses');
    // Aggregation
    const results = await collection.aggregate([
      {
        $match: {
          _id: {
            $gte: ObjectId("68b494a80000000000000000"),
            $lt: ObjectId("68b5e6280000000000000000")
          },
          isSuccess: true,
          tagName: "customerLookup",
          "response.subscriptionType": { $exists: false }
        }
      },
      {
        $project: {
          _id: 1,
          createdAt: 1,
          msisdn: {
            $cond: [
              { $ifNull: ["$request.url", false] },
              { $arrayElemAt: [{ $split: ["$request.url", "/"] }, -1] },
              ""
            ]
          },
          request: 1,
          response: 1
        }
      }
    ]).toArray();
    // Create Excel workbook
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('API Logs');
    worksheet.columns = [
      { header: 'MSISDN', key: 'msisdn', width: 20 },
      { header: 'CreatedAt', key: 'createdAt', width: 25 },
      { header: 'Request', key: 'request', width: 100 },
      { header: 'Response', key: 'response', width: 100 }
    ];
    // Add rows
    results.forEach(doc => {
      worksheet.addRow({
        msisdn: doc.msisdn,
        createdAt: doc.createdAt ? doc.createdAt.toISOString() : '',
        request: JSON.stringify(doc.request, null, 2),
        response: JSON.stringify(doc.response, null, 2)
      });
    });
    // Save Excel
    const filePath = './api_responses.xlsx';
    await workbook.xlsx.writeFile(filePath);
    console.log(`:white_check_mark: Excel file saved to: ${filePath}`);
  } catch (error) {
    console.error(':x: Error:', error);
  } finally {
    await client.close();
  }
}
exportToExcel();