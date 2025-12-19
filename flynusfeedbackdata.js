const { MongoClient, ObjectId } = require('mongodb'); // Import MongoClient and ObjectId
const xlsx = require('xlsx'); // For exporting data to Excel

// Database connection details
const uri = 'mongodb://reader:asFLkljdlna34!_L!@10.0.0.103:27017/flynasProdDB?authSource=flynasProdDB'; // Replace with your MongoDB connection string
const dbName = 'flynasProdDB'; // Replace with your database name
const collectionName = 'feedbacks'; // Replace with your collection name

// Output Excel file name
const outputFileName = 'aggregated_feedback_data.xlsx';

async function main() {
    const client = new MongoClient(uri, { useNewUrlParser: true, useUnifiedTopology: true });

    try {
        // Connect to MongoDB
        await client.connect();
        console.log('Connected to MongoDB');

        const db = client.db(dbName);
        const collection = db.collection(collectionName);

        // Define the aggregation pipeline
        const pipeline = [
            // Stage 1: Match documents based on _id range
            {
                $match: {
                    _id: {
                        $gte: ObjectId("67eadf280000000000000000"), // Start _id
                        $lte: ObjectId("68053d280000000000000000")  // End _id
                    }
                }
            },
            // Stage 2: Project only the required fields
            {
                $project: {
                    sessionId: 1,         // Include sessionId
                    rating: 1,           // Include rating
                    createdAt: 1,        // Include createdAt
                    updatedAt: 1,        // Include updatedAt
                    comments: 1,         // Include comments
                    customFeedbackId: 1, // Include customFeedbackId
                    _id: 0               // Exclude the default `_id` field
                }
            },
            // Stage 3: Sort by createdAt in ascending order
            
        ];

        // Execute the aggregation pipeline
        const results = await collection.aggregate(pipeline).toArray();

        if (results.length === 0) {
            console.log('No data found for the specified _id range.');
            return;
        }

        // Transform the data into an array of objects for Excel
        const excelData = results.map(doc => ({
            SessionId: doc.sessionId ? doc.sessionId.toString() : 'N/A', // Convert ObjectId to string
            Rating: doc.rating,
            CreatedAt: formatDate(doc.createdAt), // Format date as MM/DD/YYYY
            UpdatedAt: doc.updatedAt ? formatDate(doc.updatedAt) : 'N/A', // Format date as MM/DD/YYYY
            Comments: doc.comments || 'N/A', // Include comments, or 'N/A' if missing
            CustomFeedbackId: doc.customFeedbackId || 'N/A' // Include customFeedbackId, or 'N/A' if missing
        }));

        // Create a worksheet and workbook
        const worksheet = xlsx.utils.json_to_sheet(excelData);
        const workbook = xlsx.utils.book_new();
        xlsx.utils.book_append_sheet(workbook, worksheet, 'Feedback Data');

        // Write the workbook to a file
        xlsx.writeFile(workbook, outputFileName);
        console.log(`Excel file created successfully: ${outputFileName}`);
    } catch (error) {
        console.error('Error:', error);
    } finally {
        // Close the MongoDB connection
        await client.close();
        console.log('MongoDB connection closed');
    }
}

/**
 * Helper function to format a Date object as MM/DD/YYYY
 * @param {Date} date - The date to format
 * @returns {string} - Formatted date string (MM/DD/YYYY)
 */
function formatDate(date) {
    if (!date) return 'N/A';
    const month = date.getMonth() + 1; // Months are zero-based
    const day = date.getDate();
    const year = date.getFullYear();
    return `${month}/${day}/${year}`;
}

main();