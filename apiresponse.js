const { MongoClient, ObjectId } = require('mongodb');

async function get500ErrorCount() {
  const uri = "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";
  const client = new MongoClient(uri, { useUnifiedTopology: true });

  try {
    await client.connect();
    console.log('Connected to MongoDB');

    const database = client.db('ori-vodafone-dev');
    const collection = database.collection('apiresponses');

    const pipeline = [
      {
        $match: {
          _id: {
            $gte: ObjectId("68754ca80000000000000000"),
            $lte: ObjectId("68769e280000000000000000")
          },
          "request.url": {
            $regex: "^https://dxlgateway.vodafoneidea.com/dxl/customerBill/v3/customerBill/"
          },
          "response.statusCode": 500
        }
      },
      {
        $count: "error500Count"
      }
    ];

    const result = await collection.aggregate(pipeline).toArray();
    const count = result.length > 0 ? result[0].error500Count : 0;

    console.log(`❌ Total 500 errors for customerMarketingProductAPI: ${count}`);
  } catch (error) {
    console.error("Error:", error);
  } finally {
    await client.close();
    console.log("Disconnected from MongoDB");
  }
}

get500ErrorCount();
