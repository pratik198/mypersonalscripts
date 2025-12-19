const { MongoClient } = require('mongodb');
const ExcelJS = require('exceljs');

async function exportToExcel() {
  const uri = 'mongodb://reader:Re5ads54LdIds!!@10.1.49.127:27017/voicegenie-saasProdDB?authSource=voicegenie-saasProdDB'; // Replace with your MongoDB URI
  const client = new MongoClient(uri);
  
  try {
    await client.connect();
    const db = client.db('voicegenie-saasProdDB'); // Replace with your DB name
    const collection = db.collection('PhoneNumbers');

    // Fetch only number and dialerType fields
    const data = await collection.find({}, {
      projection: { _id: 0, number: 1, dialerType: 1 }
    }).toArray();

    // Create Excel Workbook & Worksheet
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('PhoneNumbers');

    // Add Header
    worksheet.columns = [
      { header: 'Number', key: 'number', width: 20 },
      { header: 'Dialer Type', key: 'dialerType', width: 20 },
    ];

    // Add rows from MongoDB
    worksheet.addRows(data);

    // Save to Excel File
    await workbook.xlsx.writeFile('PhoneNumbers.xlsx');
    console.log('Exported to PhoneNumbers.xlsx');
  } catch (err) {
    console.error('Error:', err);
  } finally {
    await client.close();
  }
}

exportToExcel();
