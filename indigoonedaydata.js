const { MongoClient, ObjectId } = require('mongodb');
const ExcelJS = require('exceljs');

const uri = 'mongodb://reader:qMAf1aQTSvpe_5gu!q@10.0.51.206:27017/indigoProdDB?authSource=indigoProdDB&retryWrites=true&w=majority';
const dbName = 'indigoProdDB';       // Replace with your DB name

async function exportToExcel() {
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db(dbName);
    const adminusers = db.collection('adminusers');

    const pipeline = [
      {
        $match: {
          groups: { $in: ["Transport_Coordinator"] }
        }
      },
      {
        $lookup: {
          from: "agent_analytics_testings",
          localField: "psid",
          foreignField: "agentId",
          as: "chat"
        }
      },
      { $unwind: "$chat" },
      {
        $match: {
          "chat._id": {
            $gte: ObjectId("687158280000000000000000"),
            $lt: ObjectId("6872a9a80000000000000000")
          },
          "chat.activity": { $in: ["login", "logout"] }
        }
      },
      {
        $addFields: {
          name: "$chat.agentName",
          activity: "$chat.activity",
          startDate: {
            $dateToString: {
              format: "%Y-%m-%d",
              date: "$chat.startTime",
              timezone: "Asia/Kolkata"
            }
          },
          startTime: {
            $dateToString: {
              format: "%H:%M:%S",
              date: "$chat.startTime",
              timezone: "Asia/Kolkata"
            }
          },
          endDate: {
            $dateToString: {
              format: "%Y-%m-%d",
              date: "$chat.endTime",
              timezone: "Asia/Kolkata"
            }
          },
          endTime: {
            $dateToString: {
              format: "%H:%M:%S",
              date: "$chat.endTime",
              timezone: "Asia/Kolkata"
            }
          }
        }
      },
      {
        $project: {
          _id: 0,
          name: 1,
          activity: 1,
          startDate: 1,
          startTime: 1,
          endDate: 1,
          endTime: 1
        }
      }
    ];

    const results = await adminusers.aggregate(pipeline).toArray();

    // Create Excel workbook and worksheet
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Activity Report');

    // Add header row
    worksheet.columns = [
      { header: 'Name', key: 'name', width: 20 },
      { header: 'Activity', key: 'activity', width: 15 },
      { header: 'Start Date', key: 'startDate', width: 15 },
      { header: 'Start Time', key: 'startTime', width: 15 },
      { header: 'End Date', key: 'endDate', width: 15 },
      { header: 'End Time', key: 'endTime', width: 15 }
    ];

    // Add data rows
    results.forEach(row => worksheet.addRow(row));

    // Save Excel file
    await workbook.xlsx.writeFile('vi_activity_report.xlsx');
    console.log('Excel file created: vi_activity_report.xlsx');

  } catch (err) {
    console.error('Error:', err);
  } finally {
    await client.close();
  }
}

exportToExcel();
