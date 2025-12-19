const XLSX = require("xlsx");
const { MongoClient } = require("mongodb");
const { ObjectId } = require("mongodb");
const moment = require("moment");
const MAX_EXCEL_CELL_LENGTH = 32767;

// MongoDB connection details
const MONGO_URI = 'mongodb://reader:asFLkljdlna34!_L!@10.0.0.103:27017/flynasProdDB?authSource=flynasProdDB';
const DB_NAME = 'flynasProdDB';
const COLLECTION_NAME = "session-info";
const OUTPUT_FILE = "chatlog.xlsx";

async function fetchAndGenerateExcel() {
  const client = new MongoClient(MONGO_URI);

  try {
    await client.connect();
    console.log("Connected to MongoDB");

    const db = client.db(DB_NAME);
    const collection = db.collection(COLLECTION_NAME);

    const cursor = collection.aggregate([
      {
        $match: {
          _id: {
            $gte: ObjectId("685d91a80000000000000000"),
            $lt: ObjectId("685ee3280000000000000000")
          },
          "firstInqueueTime": { $exists: true },
          "status"  : "answered"
          
        }
      },
      {
        $addFields: {
          date: {
            $dateToString: {
              format: "%d/%m/%Y",
              date: "$createdAt",
              timezone: "+05:30"
            }
          }
        }
      },
      {
        $lookup: {
          from: "chat_logs",
          localField: "sessionId",
          foreignField: "sessionId",
          as: "logs"
        }
      },
      {
        $project: {
          date: 1,
          sessionId: 1,
          platformName:1,
          sessionFlowEvents: 1,
          logs: 1
        }
      }
    ]);

    const results = [];

    await cursor.forEach(e => {
        // console.log(`Processing sessionId: ${e.sessionId}`);
      let logs = e.logs || [];
      let chatTranscript = '';
      let agent = '';

      logs.forEach(log => {
        

        const createdAt = moment(log.createdAt).format('LTS');

        if (log.sender !== 'chatbot') {
          if (log.sender === 'customer' && log.message?.result?.messages?.[0]?.payload?.text) {
            chatTranscript += `${createdAt} Customer: ${log.message.result.messages[0].payload.text}\n`;
          } else if (log.sender === 'admin') {
            if (!agent) {
              agent = log?.message?.result?.bot_messages?.[0]?.senderInfo?.pseudoName ?? '';
            }
            if (log.message?.result?.bot_messages?.[0]?.payload?.text) {
              chatTranscript += `${createdAt} Agent: ${log.message.result.bot_messages[0].payload.text}\n`;
            }
          }
        // } else {
        //   if (log.intent_matched !== 'switch_workflow' && log.intent_matched !== 'userLastIntentContinueConfirmation') {
        //     const botMessage = log.message?.result?.bot_messages?.[0];
        //     if (!botMessage) return;

        //     if (botMessage.type === 'carousel') {
        //       let mess = botMessage.payload.title || botMessage.payload.subtitle || '';
        //       if (botMessage.payload.options) {
        //         mess += "\n";
        //         botMessage.payload.options.forEach((opt, i) => {
        //           mess += `${i + 1}. ${opt.subtitle || opt.text}\n`;
        //         });
        //       }
        //       chatTranscript += `${createdAt} Chatbot: ${mess}\n`;
        //     } else if (botMessage.type === 'text_with_buttons') {
        //       let mess = botMessage.payload.text || botMessage.payload.subtitle || '';
        //       mess += "\nButtons:\n";
        //       botMessage.payload.buttons?.forEach((btn, i) => {
        //         mess += `${i + 1}. ${btn.text}\n`;
        //       });
        //       chatTranscript += `${createdAt} Chatbot: ${mess}\n`;
        //     } else {
        //       const text = botMessage.payload?.text || botMessage.payload?.subtitle || '';
        //       chatTranscript += `${createdAt} Chatbot: ${text}\n`;
        //     }
        //   }
        }
      });

      results.push({
        date: e.date,
        sessionId: String(e.sessionId),
        platform : e.platformName || 'Unknown',
        "Session Flow Events": String(e.sessionFlowEvents) || 'N/A',
        "Agent": agent,
        "Chat Transcript": chatTranscript.length > MAX_EXCEL_CELL_LENGTH
        ? chatTranscript.substring(0, MAX_EXCEL_CELL_LENGTH - 50) + '\n...[TRUNCATED]'
        : chatTranscript
      });
    });

    // Convert JSON to Excel
    const worksheet = XLSX.utils.json_to_sheet(results);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "AggregatedData");
    XLSX.writeFile(workbook, OUTPUT_FILE);

    console.log(`✅ Excel file generated: ${OUTPUT_FILE}`);
  } catch (err) {
    console.error("❌ Error:", err);
  } finally {
    await client.close();
  }
}

fetchAndGenerateExcel();