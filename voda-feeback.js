const { MongoClient, ObjectId } = require("mongodb");

const MONGO_URI = "mongodb://reader:_!vodFonEor!0914_@10.0.52.57:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";
const DB_NAME = "ori-vodafone-dev";
const COLLECTION_NAME = "session-info"; // using your collection

// Convert ISO date string to ObjectId
function objectIdFromDate(dateStr) {
  const timestamp = Math.floor(new Date(dateStr).getTime() / 1000);
  return new ObjectId(timestamp.toString(16) + "0000000000000000");
}

// Generate 1-day intervals for April 2025
function generateAprilIntervals() {
  const intervals = [];
  const year = 2025;
  const month = 6; // April (0-based index)

  for (let day = 1; day <= 30; day++) {
    const start = new Date(Date.UTC(year, month, day));
    const end = new Date(Date.UTC(year, month, day + 1));
    intervals.push({
      start,
      end,
      label: `${start.toISOString().slice(0, 10)}`
    });
  }

  return intervals;
}

async function fetchFeedbackBreakdown() {
  const client = new MongoClient(MONGO_URI, { useUnifiedTopology: true });

  try {
    await client.connect();
    const db = client.db(DB_NAME);
    const collection = db.collection(COLLECTION_NAME);

    const intervals = generateAprilIntervals();

    for (const { start, end, label } of intervals) {
      const objectIdStart = objectIdFromDate(start);
      const objectIdEnd = objectIdFromDate(end);

      const pipeline = [
        {
          $match: {
            _id: { $gte: objectIdStart, $lt: objectIdEnd },
            endConversation: true
          }
        },
        {
          $group: {
            _id: null,
            totalSessions: { $sum: 1 },

            // Recommendation breakdown
            recommendationProctor: {
              $sum: { $cond: [{ $eq: ["$feedback.recommendation", 5] }, 1, 0] }
            },
            recommendationDetractor: {
              $sum: {
                $cond: [{ $in: ["$feedback.recommendation", [1, 2, 3]] }, 1, 0]
              }
            },

            // CEIS breakdown
            ceisProctor: {
              $sum: { $cond: [{ $eq: ["$feedback.ceis", 5] }, 1, 0] }
            },
            ceisDetractor: {
              $sum: {
                $cond: [{ $in: ["$feedback.ceis", [1, 2, 3]] }, 1, 0]
              }
            },

            // Adviser rating breakdown
            adviserProctor: {
              $sum: { $cond: [{ $eq: ["$feedback.adviserRating", 5] }, 1, 0] }
            },
            adviserDetractor: {
              $sum: {
                $cond: [
                  { $in: ["$feedback.adviserRating", [1, 2, 3]] },
                  1,
                  0
                ]
              }
            }
          }
        }
      ];

      const results = await collection.aggregate(pipeline).toArray();

      console.log(`📅 ${label}`);
      if (results.length === 0) {
        console.log("  No data found.");
      } else {
        const r = results[0];
        console.log(`  Total Sessions: ${r.totalSessions}`);
        console.log(
          `  Recommendation → Proctor: ${r.recommendationProctor}, Detractor: ${r.recommendationDetractor}`
        );
        console.log(
          `  CEIS → Proctor: ${r.ceisProctor}, Detractor: ${r.ceisDetractor}`
        );
        console.log(
          `  Adviser → Proctor: ${r.adviserProctor}, Detractor: ${r.adviserDetractor}`
        );
      }
    }

    console.log("✅ Completed feedback breakdown for April 2025.");
  } catch (err) {
    console.error("❌ Error during aggregation:", err);
  } finally {
    await client.close();
    console.log("🔌 MongoDB connection closed.");
  }
}

fetchFeedbackBreakdown();