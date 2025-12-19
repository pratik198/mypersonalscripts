const { MongoClient, ObjectId } = require('mongodb');
const ExcelJS = require('exceljs');

async function exportCallSessionHistoriesToExcel() {
  const uri = 'mongodb://reader:Re5ads54LdIds!!@10.1.49.127:27017/voicegenie-saasProdDB?authSource=voicegenie-saasProdDB'; // replace with your MongoDB URI
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db('voicegenie-saasProdDB'); // replace with your DB name
    const collection = db.collection('CallSessionHistories');

    const pipeline = [
      {
        $addFields: {
          callDurationNumeric: { $toInt: "$dialerCallObject.CallDuration" }
        }
      },
      {
        $match: {
          "_id": {
            "$gte": ObjectId("67f56b280000000000000000"),
            "$lte": ObjectId("6807e0280000000000000000")
          },
          "AIconfig.ssml_data.lang": "en",
          "callDurationNumeric": { $gt: 120 }
        }
      },
      {
        $project: {
          _id: 1,
          createdAt: 1,
        }
      }
    ];

    const results = await collection.aggregate(pipeline).toArray();

    // Create Excel file
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Call Sessions');

    // Define headers
    worksheet.columns = [
      { header: 'ID', key: '_id', width: 30 },
      { header: 'Created At', key: 'createdAt', width: 30 }
    ];

    // Add rows
    results.forEach(item => {
      worksheet.addRow({
        _id: item._id.toString(),
        createdAt: item.createdAt
      });
    });

    // Write to file
    await workbook.xlsx.writeFile('CallSessionHistories.xlsx');
    console.log('Excel file created: CallSessionHistories.xlsx');
  } catch (err) {
    console.error('Error:', err);
  } finally {
    await client.close();
  }
}

exportCallSessionHistoriesToExcel();
