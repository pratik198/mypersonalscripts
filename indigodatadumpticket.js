const XLSX = require("xlsx");
const { MongoClient } = require("mongodb");
const { ObjectId } = require("mongodb");
const moment = require("moment");



// MongoDB connection details
const MONGO_URI = "mongodb://reader:qMAf1aQTSvpe_5gu!q@10.0.51.206:27017/indigoProdDB?authSource=indigoProdDB"; // Change to your MongoDB URI
const DB_NAME = "indigoProdDB"; // Change to your database name
const COLLECTION_NAME = "session-info"; // Change to your collection name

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
    const resp = await collection.aggregate([
        {
            $match:{
                _id:{
                    $gte:ObjectId("67d718a80000000000000000"),
                    $lt:ObjectId("67d86a280000000000000000")
                }
            }
        },        {
            $addFields: {
                date: {
                    $dateToString: {
                        format: "%d/%m/%Y",
                        date: "$createdAt",
                        timezone: "+05:30",
                    }
                },
            }
        }, {
            $lookup: {
                from: "chat_logs",
          localField: "sessionId",
          foreignField: "sessionId",
          as: "logs"

            }
        },
        {
            $project:{
                date: 1,
                sessionId:1,
                crewName: "$userInfo.crewname" ,
                crewIgCode: "$userInfo.crewIgCode" ,
                crewBase:"$chatLogs.snapshot.context_snapshot.crewBase",
                logs:1
            }
        }]).toArray()


        // console.log(resp)

      resp.forEach(e => {
        
        let logs = e.logs;
        let chatTranscript = ''
        let crewBase = ""
        let agent = ""
        logs.forEach(log => {
            console.log(log)
            //console.log(crewBase,logs?.snapshot?.context_snapshot?.crewBase)
            if(crewBase== "") {
                crewBase = log?.snapshot?.context_snapshot?.crewBase ?? ""
            }
            if (log.sender !== 'chatbot') {
                // console.log("log", JSON.stringify(log.message))
                if (log.sender === 'customer') {
                    if (log.message.result.messages?.[0].payload?.text) {
                        chatTranscript += moment(log.createdAt).format('LTS')+" "+ 'Customer :' + log.message.result.messages[0].payload.text + '\n'
                    }
                }else if(log.sender === 'admin'){
                    if(agent== "") {
                        agent = log?.message?.result?.bot_messages[0]?.senderInfo?.pseudoName ?? ""
                    }


                    if (log.message.result.bot_messages[0].payload.text) {
                        // console.log(log.message.result.bot_messages[0].payload.text)
                        chatTranscript += moment(log.createdAt).format('LTS')+" "+ 'Agent :' + log.message.result.bot_messages[0].payload.text + '\n'
                    }
                }
            }else{
                if (log.intent_matched != 'switch_workflow' && log.intent_matched != 'userLastIntentContinueConfirmation') {
                    
                if (log?.message?.result?.bot_messages?.[0].type == 'carousel') {
                    let mess = log.message.result.bot_messages[0].payload.title ? log.message.result.bot_messages[0].payload.title : log.message.result.bot_messages[0].payload.subtitle;
                    
                    mess =  `${mess}\n`
                    // console.log('Sender : ', log.sender, 'message : ', log.message.result.bot_messages[0].payload)
                    for (let j = 0; j < log.message.result.bot_messages?.[0].payload.options.length; j++) {
                      let mess = log.message.result.bot_messages?.[0].payload.options[j].subtitle
                      
                      mess += `${j + 1}. ${mess}\n`
                    }
                    chatTranscript += moment(log.createdAt).format('LTS')+" "+ 'Chatbot :' + mess + '\n'
                  } else if (log.message.result.bot_messages?.[0].type == 'text_with_buttons') {
                    
                    
                    let messa = log.message.result.bot_messages?.[0].payload.text ? log.message.result.bot_messages[0].payload.text : log.message.result.bot_messages[0].payload.subtitle
                    messa += "\n Buttons : \n"
                    
                    // console.log('Sender : ', log.sender, 'message : ', log.message.result.bot_messages[0].payload)
                    for (let j = 0; j < log.message.result.bot_messages?.[0].payload.buttons.length; j++) {
                      let mess = log.message.result.bot_messages?.[0].payload.buttons[j].text
                      
                      messa+=`${j + 1}. ${mess}\n`
                    }
                    chatTranscript +=  moment(log.createdAt).format('LTS')+" "+ 'Chatbot :' + messa + '\n'
                    
                  }else{
                    chatTranscript += moment(log.createdAt).format('LTS')+" "+ 'ChatBot :' + log.message?.result?.messages?.[0]?.payload?.text ?? log.message?.result?.messages?.[0]?.payload?.subtititle  + '\n'
                  }

            }}
        })
        e['chat'] = chatTranscript;
        e['Crew Base'] = crewBase
        e['Agent'] = agent ?? ""
        e["sessionid"] = String(e.sessionId)

        // console.log(chatTranscript)
    })


    // console.log(resp)

    // Transform data for Excel


    // Convert JSON to Excel
    const worksheet = XLSX.utils.json_to_sheet(resp);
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