const { MongoClient, ObjectId } = require("mongodb");
const ExcelJS = require("exceljs");

async function exportToExcel() {
    const uri = 'mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev';
    const client = new MongoClient(uri, { useUnifiedTopology: true }); // Added recommended option

    try {
        await client.connect();
        const dbName = 'ori-vodafone-dev';
        const db = client.db(dbName); // ✅ FIXED: initialize db
        const collection = db.collection("session-info");

        const pipeline = [
            {
                $match: {
                    _id: {
                        $gte: ObjectId("67c200a80000000000000000"),
                        $lt: ObjectId("67eadf280000000000000000"),
                    },
                    firstInqueueTime: { $exists: true }
                },
            },
            {
                $count: "count",
            },
        ];

        const result = await collection.aggregate(pipeline).toArray();

        // Create Excel Workbook
        const workbook = new ExcelJS.Workbook();
        const worksheet = workbook.addWorksheet("Session Count");

        // Add headers
        worksheet.columns = [
            { header: "Count", key: "count", width: 15 },
        ];

        // Add data
        result.forEach(row => {
            worksheet.addRow(row);
        });

        // Save to file
        await workbook.xlsx.writeFile("mar session_count.xlsx");
        console.log("✅ Excel file saved: mar session_count.xlsx");

    } catch (err) {
        console.error("❌ Error:", err);
    } finally {
        await client.close();
    }
}

exportToExcel();
