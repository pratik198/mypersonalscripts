const { MongoClient, ObjectId } = require('mongodb');
const ExcelJS = require('exceljs');

// Configuration
const mongoUri = 'mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev';
const dbName = 'ori-vodafone-dev';
const outputFile = 'utterance-intent-13.xlsx';

async function exportToExcel() {
    const client = new MongoClient(mongoUri);

    try {
        await client.connect();
        const db = client.db(dbName);
        
        // Define aggregation pipeline
        const pipeline = [
            {
                "$match": {
                    "_id": {
                        "$gte": ObjectId("67dc5ea80000000000000000"),
                        "$lte": ObjectId("67ddb0280000000000000000")
                    },
                    "platformName": { "$in": ["website", "android"] }
                }
            },
            {
                "$lookup": {
                    "from": "chat_logs",
                    "localField": "sessionId",
                    "foreignField": "sessionId",
                    "as": "chat_data"
                }
            },
            { "$unwind": "$chat_data" },
            {
                "$unwind": {
                    "path": "$chat_data.message.result.messages",
                    "preserveNullAndEmptyArrays": true
                }
            },
            {
                "$match": {
                    "chat_data.sender": "customer"  // Only messages from the customer
                }
            },
            {
                "$project": {
                    "sessionId": 1,
                    "platform": "$platformName",
                    "text": "$chat_data.message.result.messages.payload.text",
                    "intent_matched": { "$ifNull": ["$chat_data.intent_matched", "N/A"] } // Handle missing values
                }
            }
        ];

        // Execute aggregation
        const results = await db.collection('session-info').aggregate(pipeline).toArray();
        
        if (results.length === 0) {
            console.log("No data found matching the criteria.");
            return;
        }

        // Log data for debugging
        console.log("Fetched Data:", JSON.stringify(results, null, 2));

        // Create Excel workbook
        const workbook = new ExcelJS.Workbook();
        const worksheet = workbook.addWorksheet('Customer Messages');
        
        // Add headers
        worksheet.columns = [
            { header: 'Session ID', key: 'sessionId', width: 30 },
            { header: 'Platform', key: 'platform', width: 15 },
            { header: 'Message Text', key: 'text', width: 50 },
            { header: 'Intent Matched', key: 'intent_matched', width: 30 }
        ];
        
        // Add rows
        results.forEach(doc => {
            worksheet.addRow({
                sessionId: doc.sessionId.toString(),
                platform: doc.platform,
                text: doc.text,
                intent_matched: doc.intent_matched
            });
        });

        // Save Excel file
        await workbook.xlsx.writeFile(outputFile);
        console.log(`Successfully exported ${results.length} records to ${outputFile}`);

    } catch (err) {
        console.error('Error:', err);
    } finally {
        await client.close();
    }
}

exportToExcel();