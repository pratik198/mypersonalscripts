const { MongoClient } = require('mongodb');
const XLSX = require('xlsx');

// MongoDB connection details
const uri = "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";
const dbName = 'ori-vodafone-dev';
const collectionName = 'intents';

async function exportToExcel() {
    const client = new MongoClient(uri, { useNewUrlParser: true, useUnifiedTopology: true });

    try {
        // Connect to MongoDB
        await client.connect();
        console.log('Connected to MongoDB');

        const database = client.db(dbName);
        const collection = database.collection(collectionName);

        // Query to get documents with both 'intent' and 'tag' fields
        const query = { 
            intent: { $exists: true },
            tag: { $exists: true }
        };
        
        // Projection to include only 'intent' and 'tag'
        const projection = { 
            projection: { 
                intent: 1, 
                tag: 1, 
                _id: 0 
            } 
        };

        // Execute query
        const cursor = collection.find(query, projection);
        const results = await cursor.toArray();

        // Create Excel workbook and worksheet
        const worksheet = XLSX.utils.json_to_sheet(results);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, 'Intents');

        // Write to file
        XLSX.writeFile(workbook, 'intents_export.xlsx');
        console.log('Export completed successfully!');

    } catch (err) {
        console.error('Error:', err);
    } finally {
        // Close the connection
        await client.close();
        console.log('Connection closed');
    }
}

exportToExcel();