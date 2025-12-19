const { MongoClient, ObjectId } = require('mongodb');
const ExcelJS = require('exceljs');

// MongoDB connection URI and DB info
const uri = 'mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev';
const dbName = 'ori-vodafone-dev';
const collectionName = 'wa_notifications';

async function exportToExcel() {
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db(dbName);
    const collection = db.collection(collectionName);

    // Aggregation pipeline
    const pipeline = [
      {
        $match: {
          _id: {
            $gte: ObjectId("67c200a80000000000000000"),
            $lt: ObjectId("67cdde280000000000000000")
          },
          status: "success",
          msgDelivered: true
        }
      },
      {
        $project: {
          template: 1
        }
      },
      {
        $group: {
          _id: "$template",
          count: { $sum: 1 }
        }
      }
    ];

    const results = await collection.aggregate(pipeline).toArray();

    // Create a new Excel workbook
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Template Counts');

    // Add headers
    worksheet.columns = [
      { header: 'Template', key: 'template', width: 30 },
      { header: 'Count', key: 'count', width: 10 }
    ];

    // Add rows from aggregation results
    results.forEach(item => {
      worksheet.addRow({
        template: item._id || 'Unknown',
        count: item.count
      });
    });

    // Save the Excel file
    const filePath = './template_counts.xlsx';
    await workbook.xlsx.writeFile(filePath);

    console.log(`✅ Excel file successfully written to: ${filePath}`);
  } catch (err) {
    console.error('❌ Error exporting to Excel:', err);
  } finally {
    await client.close();
  }
}

exportToExcel();
