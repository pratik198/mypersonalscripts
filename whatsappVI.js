const { MongoClient, ObjectId } = require('mongodb');
const ExcelJS = require('exceljs');

// Step 1: Connect to MongoDB
async function connectToMongoDB(uri, dbName) {
    const client = new MongoClient(uri);
    await client.connect();
    console.log("Connected to MongoDB");
    return client.db(dbName);
}

// Step 2: Execute the Aggregation Query
async function executeAggregationQuery(db, collectionName, platformNames) {
    const pipeline = [
        {
            $match: {
                _id: {
                    $gte: ObjectId("67d718a80000000000000000"),
                    $lte: ObjectId("67d86a280000000000000000")
                },
                platformName: { $in: platformNames } // Match multiple platform names
            }
        },
        {
            $project: {
                "context_variables.phone_no": 1,
                "context_variables.language": 1,
                "context_variables.circle": 1,
                platformName: 1 // Include platformName in the output
            }
        }
    ];
    const collection = db.collection(collectionName);
    const result = await collection.aggregate(pipeline).toArray();
    return result;
}

// Step 3: Export Data to Excel
async function exportToExcel(data, filePath) {
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Chat Sessions');

    // Add headers
    worksheet.columns = [
        // { header: '_id', key: '_id', width: 30 },
        { header: 'phone_no', key: 'phone_no', width: 20 },
        { header: 'Language', key: 'language', width: 20 },
        { header: 'Circle', key: 'circle', width: 20 },
        { header: 'Platform Name', key: 'platformName', width: 20 } // Add platformName column
    ];

    // Add rows
    data.forEach(doc => {
        worksheet.addRow({
            _id: doc._id.toString(), // Convert ObjectId to string
            phone_no: doc.context_variables?.phone_no || null,
            language: doc.context_variables?.language || null,
            circle: doc.context_variables?.circle || null,
            platformName: doc.platformName || null // Include platformName in the row
        });
    });

    // Write to file
    await workbook.xlsx.writeFile(filePath);
    console.log(`Data successfully exported to ${filePath}`);
}

// Main Function
(async () => {
    try {
        // MongoDB connection details
        const MONGO_URI = "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev"; // Replace with your MongoDB URI
        const DATABASE_NAME = "ori-vodafone-dev";   // Replace with your database name
        const COLLECTION_NAME = "chat_sessions";      // Replace with your collection name

        // File path for the Excel output
        const OUTPUT_FILE_PATH = "Chatbot 17 march.xlsx";

        // List of platform names to include in the report
        const PLATFORM_NAMES = ["android", "website", "ios"]; // Add more platforms as needed

        // Connect to MongoDB
        const db = await connectToMongoDB(MONGO_URI, DATABASE_NAME);

        // Execute the aggregation query with multiple platform names
        const queryResult = await executeAggregationQuery(db, COLLECTION_NAME, PLATFORM_NAMES);

        // Export data to Excel
        await exportToExcel(queryResult, OUTPUT_FILE_PATH);
    } catch (error) {
        console.error("Error:", error);
    }
})();