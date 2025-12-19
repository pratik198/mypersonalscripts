const MongoClient = require('mongodb').MongoClient;
const { ObjectId } = require('mongodb');
const ExcelJS = require('exceljs');

// MongoDB connection details
const MONGO_URI = 'mongodb://reader:Re5ads54LdIds!!@10.1.49.127:27017/voicegenie-saasProdDB?authSource=voicegenie-saasProdDB'; // Change to your MongoDB URI
const DB_NAME = 'voicegenie-saasProdDB'; // Change to your database name
const COLLECTION_NAME = 'CallSessionHistories';

async function exportToExcel() {
  let client;
  
  try {
    // Connect to MongoDB
    client = await MongoClient.connect(MONGO_URI, { 
      useNewUrlParser: true, 
      useUnifiedTopology: true 
    });
    
    console.log('Connected to MongoDB');
    
    const db = client.db(DB_NAME);
    const collection = db.collection(COLLECTION_NAME);
    
    // Your query
    const query = {
      campaignId: "demo",
      _id: {
        $gte: ObjectId("68dc21a80000000000000000"),
        $lt: ObjectId("68ee96a80000000000000000")
      }
    };
    
    const projection = {
      campaignType: 1,
      phoneNumber: 1
    };
    
    console.log('Fetching data...');
    
    const data = await collection
      .find(query, { projection })
      .sort({ _id: -1 })
      .toArray();
    
    console.log(`Found ${data.length} records`);
    
    if (data.length === 0) {
      console.log('No data found for the given criteria');
      return;
    }
    
    // Create Excel workbook
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Campaign Demo Data');
    
    // Define columns
    worksheet.columns = [
      { header: 'ID', key: '_id', width: 30 },
      { header: 'Campaign Type', key: 'campaignType', width: 20 },
      { header: 'Phone Number', key: 'phoneNumber', width: 20 }
    ];
    
    // Style header row
    worksheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    worksheet.getRow(1).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF4472C4' }
    };
    worksheet.getRow(1).alignment = { vertical: 'middle', horizontal: 'center' };
    
    // Add data rows
    data.forEach(record => {
      worksheet.addRow({
        _id: record._id.toString(),
        campaignType: record.campaignType || '',
        phoneNumber: record.phoneNumber || ''
      });
    });
    
    // Auto-fit and alignment
    worksheet.columns.forEach(column => {
      column.alignment = { vertical: 'middle', horizontal: 'left' };
    });
    
    // Add borders to all cells
    worksheet.eachRow((row, rowNumber) => {
      row.eachCell((cell) => {
        cell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' }
        };
      });
    });
    
    // Generate filename with timestamp
    const timestamp = new Date().toISOString().replace(/[:.]/g, '-').split('T')[0];
    const filename = `campaign_demo_${timestamp}.xlsx`;
    
    // Save file
    await workbook.xlsx.writeFile(filename);
    
    console.log(`✓ Excel file created successfully: ${filename}`);
    console.log(`✓ Total records exported: ${data.length}`);
    
  } catch (error) {
    console.error('Error:', error);
  } finally {
    if (client) {
      await client.close();
      console.log('MongoDB connection closed');
    }
  }
}

// Run the export
exportToExcel();