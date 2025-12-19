const { MongoClient, ObjectId } = require('mongodb');
const ExcelJS = require('exceljs');

const uri = 'mongodb://reader:qMAf1aQTSvpe_5gu!q@10.0.51.206:27017/indigoProdDB?authSource=indigoProdDB';
const dbName = 'indigoProdDB';

function objectIdFromDate(date) {
  const timestamp = Math.floor(new Date(date).getTime() / 1000);
  return new ObjectId(timestamp.toString(16) + "0000000000000000");
}

function generateDailyIntervals() {
  const intervals = [];
  const year = 2024;
  const month = 8; // September (0-indexed → 8 = September)

  for (let day = 1; day <= 30; day++) {
    const start = new Date(Date.UTC(year, month, day));
    const end = new Date(Date.UTC(year, month, day + 1));
    const label = `2024-09-${String(day).padStart(2, '0')}`;
    intervals.push({ start, end, label });
  }

  return intervals;
}

async function fetchDataAndCreateExcel() {
  const client = new MongoClient(uri);
  try {
    await client.connect();
    const db = client.db(dbName);
    const chatSessions = db.collection('chat_sessions');

    const intervals = generateDailyIntervals();
    const finalData = [];

    for (const { start, end, label } of intervals) {
      const objectIdStart = objectIdFromDate(start);
      const objectIdEnd = objectIdFromDate(end);

      const results = await chatSessions.aggregate([
        {
          $match: {
            _id: {
              $gte: objectIdStart,
              $lt: objectIdEnd
            }
          }
        },
        {
          $group: {
            _id: "$context_variables.crewIgCode",
            crewname: { $first: "$context_variables.crewname" },
            crewBase: { $first: "$context_variables.crewBase" },
            platformName: { $first: "$platformName" },
            email: { $first: "$context_variables.api_result.email" },
            sessionCount: { $sum: 1 }
          }
        },
        {
          $project: {
            _id: 0,
            crewIgCode: "$_id",
            crewname: 1,
            crewBase: 1,
            sessionCount: 1,
            email: "$email"   // ✅ Always include email
          }
        }
      ]).toArray();

      results.forEach(r => {
        finalData.push({
          Date: label,
          CrewName: r.crewname || null,
          CrewIgCode: r.crewIgCode || null,   // ✅ fixed case
          CrewBase: r.crewBase || null,
          Email: r.email || null
        });
      });
    }

    // Create Excel
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Chat Sessions Daily');

    worksheet.columns = [
      { header: 'Date', key: 'Date', width: 12 },
      { header: 'Crew Name', key: 'CrewName', width: 25 },
      { header: 'Crew IG Code', key: 'CrewIgCode', width: 18 },
      { header: 'Crew Base', key: 'CrewBase', width: 15 },
      { header: 'Email', key: 'Email', width: 30 }
    ];

    finalData.forEach(row => worksheet.addRow(row));

    await workbook.xlsx.writeFile('Chat_Sessions_Report_Sep_2024c.xlsx');
    console.log('✅ Excel file created: Chat_Sessions_Report_Sep_2024.xlsx');
  } catch (err) {
    console.error('❌ Error:', err);
  } finally {
    await client.close();
  }
}

fetchDataAndCreateExcel();
