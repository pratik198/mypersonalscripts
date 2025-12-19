const { MongoClient } = require('mongodb');
const XLSX = require('xlsx');
const fs = require('fs');

// MongoDB connection configuration
const MONGO_URI = 'mongodb://reader:Re5ads54LdIds!!@10.1.49.127:27017/voicegenie-saasProdDB?authSource=voicegenie-saasProdDB'; // replace with your MongoDB URI
const DB_NAME = 'voicegenie-saasProdDB'; // Update with your database name
const CAMPAIGN_ID = '0e73f380-336d-475c-ab92-71314d882ece';

async function exportCallsToExcel() {
  const client = new MongoClient(MONGO_URI);
  
  try {
    // Connect to MongoDB
    await client.connect();
    console.log('Connected to MongoDB');
    
    const db = client.db(DB_NAME);
    const collection = db.collection('CallSessionHistories');
    
    // Fetch all calls for the campaign
    const calls = await collection.find(
      { campaignId: CAMPAIGN_ID },
      {
        projection: {
          'dialerCallObject.Duration': 1
        }
      }
    )
    .sort({ _id: -1 })
    .toArray();
    
    console.log(`Found ${calls.length} calls`);
    
    // Format data for Excel
    const excelData = calls.map((call, index) => ({
      'Sr. No': index + 1,
      'Duration (seconds)': call.dialerCallObject?.Duration || 0
    }));
    
    // Create workbook and worksheet
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(excelData);
    
    // Auto-size columns
    const colWidths = [
      { wch: 10 },  // Sr. No
      { wch: 20 }   // Duration
    ];
    ws['!cols'] = colWidths;
    
    // Add worksheet to workbook
    XLSX.utils.book_append_sheet(wb, ws, 'Campaign Calls');
    
    // Generate filename with timestamp
    const timestamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, -5);
    const filename = `campaign_calls_${CAMPAIGN_ID}_${timestamp}.xlsx`;
    
    // Write to file
    XLSX.writeFile(wb, filename);
    
    console.log(`✅ Excel file created successfully: ${filename}`);
    console.log(`Total calls exported: ${calls.length}`);
    
  } catch (error) {
    console.error('Error:', error);
  } finally {
    await client.close();
    console.log('MongoDB connection closed');
  }
}

// Run the export
exportCallsToExcel();