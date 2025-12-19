const XLSX = require("xlsx");
const { MongoClient } = require("mongodb");
const { ObjectId } = require("mongodb");


// MongoDB connection details
const MONGO_URI = "mongodb://reader:or!Tker97de-re82!@10.0.51.81:27017/tvs-oneBotProdDB?authSource=tvs-oneBotProdDB"; // Change to your MongoDB URI
const DB_NAME = "tvs-oneBotProdDB"; // Change to your database name
const COLLECTION_NAME = "AiApiLogs"; // Change to your collection name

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

    // Fetch aggregation data (Modify aggregation pipeline as needed)
    const results = await collection.aggregate([
        {
          "$match": {
            //"sessionId": ObjectId("67c1b275b908953f2057872d"),
            "_id": {
                "$gte": ObjectId("67b623280000000000000000"), // Equivalent to 2025-01-01T00:00:00Z
                "$lte": ObjectId("67b774a80000000000000000") // Equivalent to 2025-01-01T23:59:59Z
              },
            "request.url": {
              "$in": [
                "http://tvs-onebot-ai.oriserve.com/whatsapp",
                "http://tvs-onebot-ai.oriserve.com/genai"
              ]
            }
          }
        },
        {
          "$project": {
            "_id": 0,  // Exclude `_id`
            "createdAt": 1,
            "sessionId": 1,
            "response.message": 1,
            "response.matchedSentence": 1,
            "request.data": 1,
            "response.response": 1
          }
        },
        {
          "$sort": { "createdAt": -1 }
        }
      ]
      ).toArray();

      //console.log(results)

    // Transform data for Excel
    const formattedData = results.map((doc) => {
      let requestData;
      try {
        requestData = JSON.parse(doc.request.data);
        //console.log(requestData)
      } catch (error) {
        requestData = {}; // Handle parsing errors
      }

      const prvMessages = requestData.prvMsg ? requestData.prvMsg.map(msg => msg.user) : [];
    //   console.log(doc.sessionId)

      return {
        Date: doc?.createdAt,
        "Session Id": String(doc.sessionId),
        UserMessage: doc?.response?.message || "",
        "Bot Message": doc?.response?.response,
        ChatHistory: prvMessages.join(" | "),
        "Matched Sentence" : (doc.response?.matchedSentence || []).join("\n")
        //...Object.fromEntries(prvMessages.map((msg, index) => [`prvMsg_${index + 1}`, msg])) // prvMsg columns
      };
    });
    console.log(formattedData);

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
  }
}

// Run the function
fetchAndGenerateExcel();