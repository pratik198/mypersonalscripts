const { MongoClient } = require('mongodb');
const XLSX = require('xlsx');
const fs = require('fs');

// MongoDB connection URI
const uri = 'mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev';
const client = new MongoClient(uri);

async function fetchAdminUsers() {
  try {
    await client.connect();
    const db = client.db('ori-vodafone-dev');
    const collection = db.collection('adminusers');

    const users = await collection.find(
      { isDeleted: false },
      {
        projection: {
          _id: 0,
          pseudoName: 1,
          role: 1,
          firstName: 1,
          lastName: 1,
          email: 1
        }
      }
    )
    .sort({ _id: -1 })
    .limit(2000)
    .toArray();

    // ✅ Convert to Excel
    const worksheet = XLSX.utils.json_to_sheet(users);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, 'AdminUsers');

    const filePath = 'admin_users.xlsx';
    XLSX.writeFile(workbook, filePath);

    console.log(`✅ Excel file generated: ${filePath}`);
  } catch (error) {
    console.error('❌ Error fetching admin users:', error);
  } finally {
    await client.close();
  }
}

fetchAdminUsers();
