const { MongoClient } = require("mongodb");
const XLSX = require("xlsx");

// --- MongoDB Connection URI ---
const uri = "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";

// --- Date Range ---
const startDate = new Date("2025-12-06T00:00:00.000Z");
const endDate = new Date("2025-12-09T23:59:59.999Z");

// --- Main Function ---
async function generateReport() {
    const client = new MongoClient(uri);

    try {
        await client.connect();
        console.log("Connected to MongoDB");

        const db = client.db("ori-vodafone-dev");
        const collection = db.collection("event_logs");

        // --- Aggregation Pipeline ---
        const pipeline = [
            {
                $match: {
                    level: "custom",
                    createdAt: { $gte: startDate, $lte: endDate }
                }
            },
            {
                $group: {
                    _id: {
                        day: { $dateToString: { format: "%Y-%m-%d", date: "$createdAt" } },
                        tag: "$tag"
                    },
                    count: { $sum: 1 }
                }
            },
            {
                $group: {
                    _id: "$_id.day",
                    buttons: {
                        $push: {
                            tag: "$_id.tag",
                            count: "$count"
                        }
                    },
                    dayTotal: { $sum: "$count" }
                }
            },
            { $sort: { _id: 1 } }
        ];

        const result = await collection.aggregate(pipeline).toArray();
        console.log("Aggregation completed!");

        // --- Convert result to Excel rows ---
        let rows = [];

        result.forEach(day => {
            rows.push({
                Date: day._id,
                Button: "TOTAL",
                Count: day.dayTotal
            });

            day.buttons.forEach(btn => {
                rows.push({
                    Date: day._id,
                    Button: btn.tag,
                    Count: btn.count
                });
            });

            rows.push({}); // Blank row for readability
        });

        // --- Create Excel Workbook ---
        const workbook = XLSX.utils.book_new();
        const worksheet = XLSX.utils.json_to_sheet(rows);

        XLSX.utils.book_append_sheet(workbook, worksheet, "Button Clicks");
        XLSX.writeFile(workbook, "button_clicks_6_to_9_dec.xlsx");

        console.log("Excel file generated: button_clicks_6_to_9_dec.xlsx");

    } catch (err) {
        console.error("Error:", err);
    } finally {
        await client.close();
    }
}

// Run script
generateReport();
