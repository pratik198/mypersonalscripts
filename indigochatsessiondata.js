const { MongoClient, ObjectId } = require('mongodb');
const XLSX = require('xlsx');

async function exportToExcel() {
    const uri = 'mongodb://reader:qMAf1aQTSvpe_5gu!q@10.0.51.206:27017/indigoProdDB?authSource=indigoProdDB&retryWrites=true&w=majority';
    
    const client = new MongoClient(uri, {
        useNewUrlParser: true,
        useUnifiedTopology: true,
        connectTimeoutMS: 30000,
        socketTimeoutMS: 30000,
        serverSelectionTimeoutMS: 30000
    });

    try {
        console.log('Connecting to MongoDB...');
        await client.connect();
        console.log('Connected successfully!');
        
        const database = client.db('indigoProdDB');
        const collection = database.collection('chat_sessions');

        const pipeline = [
            {
                $match: {
                    _id: {
                        $gte: new ObjectId("66aa82a80000000000000000"),
                        $lt: new ObjectId("677438280000000000000000")
                    }
                }
            },
            {
                $project: {
                    _id: 0,
                    crewname: "$context_variables.crewname",
                    crewIgcode: "$context_variables.crewIgCode",
                    crewBase: "$context_variables.crewBase",
                    sessionCreatedAt: {
                        $dateToString: {
                            format: "%Y-%m-%dT%H:%M:%S.%LZ",
                            date: { $add: ["$createdAt", 19800000] }  // IST conversion
                        }
                    }
                }
            }
        ];

        console.log('Executing aggregation pipeline...');
        const results = await collection.aggregate(pipeline).toArray();

        if (results.length === 0) {
            console.log('No documents found matching the criteria');
            return;
        }

        // Create Excel file
        const ws = XLSX.utils.json_to_sheet(results);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'Chat Sessions');
        XLSX.writeFile(wb, 'chat_sessions.xlsx');
        
        console.log(`Excel file created successfully with ${results.length} records!`);

    } catch (error) {
        console.error('Error occurred:', error);
    } finally {
        await client.close();
        console.log('MongoDB connection closed');
    }
}

exportToExcel();