const XLSX = require("xlsx");
const { MongoClient } = require("mongodb");
const { ObjectId } = require("mongodb");


// MongoDB connection details
const MONGO_URI = "mongodb://reader:or!Tker97de-re82!@10.0.51.81:27017/tvs-oneBotProdDB?authSource=tvs-oneBotProdDB";
 const DB_NAME = "tvs-oneBotProdDB";
const COLLECTION_NAME = "AiApiLogs";

// Output Excel file name
const OUTPUT_FILE = "aggregated_data.xlsx";

// Connect to MongoDB and fetch data
async function fetchAndGenerateExcel() {
  const client = new MongoClient(MONGO_URI);

  try {
    await client.connect();
    console.log("Connected to MongoDB");

    const db = client.db(DB_NAME);
    const collection = db.collection(COLLECTION_NAME);

    // Define date range dynamically
    // const startDate = new Date("2025-02-20T00:00:00Z");
    // const endDate = new Date("2025-02-20T23:59:59Z");

    // Fetch aggregation data
    const results = await collection.aggregate([
      {
        "$match": {
            //"sessionId": ObjectId("67c1b275b908953f2057872d"),
            "_id": {
                "$gte": ObjectId("67b623280000000000000000"), // Equivalent to 2025-01-01T00:00:00Z
                "$lte": ObjectId("67bcbaa80000000000000000") // Equivalent to 2025-01-01T23:59:59Z
              },
            "request.url": {
              "$in": [
                "http://tvs-onebot-ai.oriserve.com/whatsapp",
                "http://tvs-onebot-ai.oriserve.com/genai"
              ],
          },
        },
      },
      {
        $project: {
          _id: 0, // Exclude `_id`
          createdAt: 1,
          sessionId: 1,
          "response.message": 1,
          "response.matchedSentence": 1,
          "request.data": 1,
          "response.response": 1,
        },
      },
      {
        $sort: { createdAt: -1 }, // Sort by most recent first
      },
    ]).toArray();

    console.log(`Fetched ${results.length} documents`);

    // Transform data for Excel
    const formattedData = results.map((doc) => {
      let requestData;
      try {
        requestData = JSON.parse(doc.request.data); // Parse request.data JSON string
      } catch (error) {
        console.warn("Failed to parse request.data:", error.message);
        requestData = {};
      }

      // Extract prvMsg array and format it as a complete chat history
      const chatHistory = requestData.prvMsg
        ? requestData.prvMsg
            .map((msg) => `User: ${msg.user}\nBot: ${msg.bot}`)
            .join("\n\n") // Separate each user-bot pair with two newlines
        : "";

      return {
        Date: doc.createdAt.toISOString(), // Convert to ISO string for Excel compatibility
        "Session ID": String(doc.sessionId),
        "User Message": doc.response?.message || "",
        "Bot Message": doc.response?.response || "",
        "Chat History": chatHistory, // Complete chat history
        "Matched Sentence": (doc.response?.matchedSentence || []).join("\n"),
      };
    });

    console.log("Formatted data for Excel");

    // Convert JSON to Excel
    const worksheet = XLSX.utils.json_to_sheet(formattedData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "AggregatedData");
    XLSX.writeFile(workbook, OUTPUT_FILE);

    console.log(`Excel file generated: ${OUTPUT_FILE}`);
  } catch (err) {
    console.error("Error:", err);
  } finally {
    await client.close();
    console.log("MongoDB connection closed");
  }
}

// Run the function
fetchAndGenerateExcel();