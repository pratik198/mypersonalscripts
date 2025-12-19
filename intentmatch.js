const XLSX = require('xlsx');
const { MongoClient } = require('mongodb');

// MongoDB Connection URI
const MONGO_URI = "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev"; // Change this if needed
const DB_NAME = "ori-vodafone-dev"; // Replace with your database name
const COLLECTION_NAME = "intents"; // Replace with your collection name
const FILE_PATH = "/home/ydvrahul19/Desktop/Repo/personal/sample.xlsx";
const OUTPUT_FILE_PATH = "/home/ydvrahul19/Desktop/Repo/personal/updated_sample.xlsx"; // Save to a new file

async function updateExcel() {
    const client = new MongoClient(MONGO_URI, { useNewUrlParser: true, useUnifiedTopology: true });

    try {
        console.log("Connecting to MongoDB...");
        await client.connect();
        // console.log("Connected to MongoDB successfully.");

        const db = client.db(DB_NAME);
        const collection = db.collection(COLLECTION_NAME);

        // Load the Excel file
        // console.log("Reading Excel file...");
        const workbook = XLSX.readFile(FILE_PATH);
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];

        // Convert Excel to JSON
        let jsonData = XLSX.utils.sheet_to_json(worksheet);
        // console.log("Parsed JSON Data:", jsonData);

        // Fetch all intents from the database
        // console.log("Fetching intents from MongoDB...");
        const intentDocs = await collection.find({}, { projection: { intent: 1, intentUniqueId: 1 } }).toArray();
        // console.log("Fetched Intents from Database:", intentDocs);

        // Create a mapping of intent names to intentUniqueIds
        const intentMap = {};
        intentDocs.forEach(doc => {
            intentMap[doc.intent.toLowerCase()] = doc.intentUniqueId;
        });
        // console.log("Intent Mapping:", intentMap);

        // Update the JSON data with intentUniqueId
        jsonData.forEach((row, index) => {
            if (row.IntentLabel) {
                const lowerCaseIntentLabel = row.IntentLabel.toLowerCase();
                if (intentMap[lowerCaseIntentLabel]) {
                    row.IntentUniqueId = intentMap[lowerCaseIntentLabel];
                    // console.log(`Row ${index + 1}: Updated IntentUniqueId for IntentLabel '${row.IntentLabel}'`);
                } else {
                    // console.warn(`Row ${index + 1}: No matching intent found for IntentLabel '${row.IntentLabel}'`);
                }
            }
        });

        // Convert back to worksheet and save
        // console.log("Saving updated Excel file...");
        const newWorksheet = XLSX.utils.json_to_sheet(jsonData);
        const newWorkbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(newWorkbook, newWorksheet, sheetName);
        XLSX.writeFile(newWorkbook, OUTPUT_FILE_PATH);

        // console.log("Excel file updated successfully!");
    } catch (error) {
        console.error("Error:", error);
    } finally {
        await client.close();
        console.log("MongoDB connection closed.");
    }
}

updateExcel();