const { MongoClient } = require("mongodb");
const { ObjectId } = require("mongodb");
const moment = require("moment");

// MongoDB connection details
const MONGO_URI = "mongodb://reader:asFLkljdlna34!_L!@10.0.0.103:27017/flynasProdDB?authSource=flynasProdDB";
const DB_NAME = "flynasProdDB";

async function countNoReplyAfterAgent() {
  const client = new MongoClient(MONGO_URI);
  
  try {
    await client.connect();
    console.log("Connected to MongoDB");

    const db = client.db(DB_NAME);
    
    // First, get sessions where agents were active
    console.log("Fetching sessions with agent activity...");
    const agentSessions = await db.collection("agentActivityLogs").aggregate([
        {
            $match: {
                _id: {
                    $gte: ObjectId("68c9aca80000000000000000"),
                    $lt: ObjectId("68cafe280000000000000000")
                }
            }
        },
        {
            $group: {
                _id: "$sessionId",
                agentPsid: { $first: "$agentPsid" },
                firstAgentActivity: { $min: "$createdAt" },
                lastAgentActivity: { $max: "$createdAt" }
            }
        }
    ]).toArray();

    console.log(`Found ${agentSessions.length} sessions with agent activity`);

    let noReplyCount = 0;
    let totalSessionsProcessed = 0;
    let noReplySessions = [];

    // Process each session with agent activity
    for (let agentSession of agentSessions) {
        const sessionId = agentSession._id;
        
        // Get chat logs for this session
        const chatLogs = await db.collection("chat_logs").find({
            sessionId: sessionId
        }).sort({ createdAt: 1 }).toArray();

        if (chatLogs.length === 0) continue;

        totalSessionsProcessed++;
        
        // Find agent messages and customer responses
        let agentMessages = [];
        let customerMessages = [];
        
        chatLogs.forEach(log => {
            if (log.sender === 'admin') {
                agentMessages.push({
                    timestamp: log.createdAt,
                    agentName: log.message?.result?.bot_messages?.[0]?.senderInfo?.pseudoName || 
                              log.message?.result?.bot_messages?.[0]?.senderInfo?.firstName || 'Unknown Agent'
                });
            } else if (log.sender === 'customer') {
                customerMessages.push({
                    timestamp: log.createdAt,
                    message: log.message?.result?.messages?.[0]?.payload?.text || 'Message content not available'
                });
            }
        });

        // Check if customer replied after any agent message
        let customerRepliedAfterAgent = false;
        let lastAgentMessageTime = null;
        let lastAgentName = 'Unknown';

        if (agentMessages.length > 0) {
            // Get the last agent message
            const lastAgentMessage = agentMessages[agentMessages.length - 1];
            lastAgentMessageTime = lastAgentMessage.timestamp;
            lastAgentName = lastAgentMessage.agentName;

            // Check if any customer message came after the last agent message
            for (let customerMsg of customerMessages) {
                if (new Date(customerMsg.timestamp) > new Date(lastAgentMessageTime)) {
                    customerRepliedAfterAgent = true;
                    break;
                }
            }

            // If no customer reply after agent, count it
            if (!customerRepliedAfterAgent) {
                noReplyCount++;
                
                // Get session info for additional details
                const sessionInfo = await db.collection("session-info").findOne({ _id: sessionId });
                
                noReplySessions.push({
                    sessionId: sessionId,
                    date: sessionInfo ? moment(sessionInfo.createdAt).format('DD/MM/YYYY') : 'Unknown',
                    agentName: lastAgentName,
                    lastAgentMessageTime: moment(lastAgentMessageTime).format('DD/MM/YYYY HH:mm:ss'),
                    totalAgentMessages: agentMessages.length,
                    totalCustomerMessages: customerMessages.length,
                    customerInfo: sessionInfo?.userInfo || {}
                });
            }
        }

        // Progress indicator
        if (totalSessionsProcessed % 100 === 0) {
            console.log(`Processed ${totalSessionsProcessed} sessions...`);
        }
    }

    // Display results
    console.log("\n=== ANALYSIS RESULTS ===");
    console.log(`Total sessions with agent activity: ${agentSessions.length}`);
    console.log(`Sessions processed with chat logs: ${totalSessionsProcessed}`);
    console.log(`Sessions where customer didn't reply after agent: ${noReplyCount}`);
    console.log(`Percentage: ${totalSessionsProcessed > 0 ? ((noReplyCount/totalSessionsProcessed) * 100).toFixed(2) : 0}%`);
    
    console.log("\n=== DETAILED BREAKDOWN ===");
    console.log(`Sessions with no customer reply after agent connection: ${noReplyCount}`);
    
    if (noReplySessions.length > 0) {
        console.log("\n=== SAMPLE SESSIONS WITH NO CUSTOMER REPLY ===");
        // Show first 10 sessions as sample
        const sampleSessions = noReplySessions.slice(0, 10);
        
        sampleSessions.forEach((session, index) => {
            console.log(`${index + 1}. SessionId: ${session.sessionId}`);
            console.log(`   Date: ${session.date}`);
            console.log(`   Agent: ${session.agentName}`);
            console.log(`   Last Agent Message: ${session.lastAgentMessageTime}`);
            console.log(`   Agent Messages: ${session.totalAgentMessages}, Customer Messages: ${session.totalCustomerMessages}`);
            console.log(`   Customer Info: ${JSON.stringify(session.customerInfo)}`);
            console.log("   ---");
        });
        
        if (noReplySessions.length > 10) {
            console.log(`\n... and ${noReplySessions.length - 10} more sessions`);
        }
    }

    return {
        totalSessionsWithAgent: agentSessions.length,
        sessionsProcessed: totalSessionsProcessed,
        noReplyAfterAgent: noReplyCount,
        percentage: totalSessionsProcessed > 0 ? ((noReplyCount/totalSessionsProcessed) * 100).toFixed(2) : 0,
        noReplySessions: noReplySessions
    };

  } catch (err) {
    console.error("Error:", err);
    throw err;
  } finally {
    await client.close();
  }
}

// Run the function
countNoReplyAfterAgent()
  .then(result => {
    console.log("\n=== FINAL SUMMARY ===");
    console.log("Analysis completed successfully!");
  })
  .catch(err => {
    console.error("Script failed:", err);
  });