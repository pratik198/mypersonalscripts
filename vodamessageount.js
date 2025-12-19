const { MongoClient, ObjectId } = require('mongodb');
const ExcelJS = require('exceljs');

const uri = 'mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev';
const dbName = 'ori-vodafone-dev';
const collectionName = 'chat_logs';

async function exportCountToExcel() {
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db(dbName);
    const collection = db.collection(collectionName);

    const pipeline = [
      {
        $match: {
          _id: {
            $gte: ObjectId("68a21fa80000000000000000"),
            $lt:  ObjectId("68a371280000000000000000")
          }
        }
      },
      { $unwind: "$message.result.bot_messages" },
      {
        $match: {
          "message.result.bot_messages.message_id": "6502fd6c7f9c819cc7a285ae"
        }
      },
      {
        $group: {
          _id: null,
          count: { $sum: 1 }
        }
      }
    ];

    const result = await collection.aggregate(pipeline).toArray();
    const count = result.length > 0 ? result[0].count : 0;

    // Create Excel workbook and worksheet
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Chat Bot Message Count');

    // Add headers and data
    worksheet.columns = [
      { header: 'Message ID', key: 'message_id', width: 40 },
      { header: 'Count', key: 'count', width: 10 },
    ];

    worksheet.addRow({
      message_id: '640af4b6e1556322ac1c8fba',
      count: count
    });

    // Save Excel file
    await workbook.xlsx.writeFile('voda-message_countttt prepaid.xlsx');
    console.log('Count exported to bot_message_count.xlsx');

  } catch (error) {
    console.error('Error:', error);
  } finally {
    await client.close();
  }
}

exportCountToExcel();
