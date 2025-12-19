const mongoose = require('mongoose')
const ExcelJS = require('exceljs')
const workbook = new ExcelJS.Workbook();
const worksheet = workbook.addWorksheet("Sample")
const moment = require('moment-timezone');
const Schema = mongoose.Schema;

const ongoing_intents = new Schema(
  {
    intent_name: String,
    node_variable: String,
    workflowName: String,
    wid_continuity: Boolean,
    nodeId: Number,
    wid: Number,
    node_visit: Number,
    workflowAliasName : String,
    workflowAliasNameTemp : Object
  },
  {
    minimize: false,
    timestamps: true,
    usePushEach: true,
  },
);

const ChatSessionSchema = new Schema(
  {
    psid: {
      type: String,
      required: true,
      index: true,
    },
    reviewStatus: { type: String, enum: ['pending', 'started', 'complete'], default: 'pending' },
    blockedStatus: { type: String, default: 'false' },
    platformSessionId: { type: Schema.Types.ObjectId, ref: 'PlatformSession' },
    // current_session_id: { type: String },
    // HTTP_ORIGIN: { type: String },
    // navigator_userAgent:   String,
    // navigator_platform:   {type:String},
    // chatLogs: { type: Array},
    // feedback: { type: Array},
    // ip: {type:String},
    // event_logs: {type:Array},
    ongoing_intents: [ongoing_intents],
    // chat_logs: [chat_logs],
    // current_intent: {type:String},
    current_wid: { type: Number },
    lastUserMessageDetails: {
      type: Object,
      default: {
        lastUserMessage: null,
        lastUserMessageTimestamp: null,
      },
    },
    userReqVariables: {
      type: Object,
      default: {
      // type: 'text',
        variable_name: '',
        send_variable_to_apiai: false,
        sendVariableToLS: false,
        skipLS: false,
      },
    },
    sessionStatus: {
      type: Object,
      default: {
        totalFallbackMsgCount: 0,
        continuousFallbackMsgCount: 0,
      },
    },
    log_info: { type: Object, default: {} },
    transaction_logs: {
      type: Schema.Types.Mixed,
      default: {
        recharge_logs: {},
        paymentLogs: {},
      },
    },
    brand_specific_data: {
      type: Schema.Types.Mixed,
      default: {
        form_submissions: [],
      },
    },
    platformName: { type: String },
    current_bot: { type: String, default: null },
    primaryBotSessionId: { type: Schema.Types.ObjectId },
    isNetcore: { type: Boolean }, //only used in netcore channel
    isOtherVendor:{ type: Boolean },
    otherVendorName:{ type: String },
    adSegment:{ type:String }, // only used in maruti channel
    bannerWidth:{ type:String }, // only used in maruti channel
    bannerHeight:{ type:String }, // only used in maruti channel
    brandData: {type:Object, default : {} }, //only used in reliant
    screenHeight:{type:String}, //only used in reliant
    screenWidth:{type:String}, //only used in reliant
    variationId: { type: String }, // only used in abTesting
    custom_chatlog_fields: { type: Object}, //only used in DMS 
    brand: { type: String },
    // context_variables default values overwritten in createNewSessionInDbAndUpdateToPlatformSess func
    context_variables: {
      type: Object,
      default: {
        auth_status: 'false',
        auth_timestamp: moment().valueOf(),
      },
    },
    userInfo: { type: Object, default: {} },
    auditRequired: { type: String },
    userIdentity: { type: String, default: 'unknown' },
    primaryIdentifier: { type: String },
    escalate: { type: Boolean, default: false },
    tag: { type: [], default: [] },
    gbmContext : {type: Object},
    templateSent: { type: Boolean }, 
    // When this key will be present, round robin assignment will be skipped, and this agent will be directly assigned the chat
    agentToAssignPsid: { type: String },
    createdForTicketId: { type: String },
    stallCount: {
      type: Object,
      default: {
        customerStallCount: 0,
      }
    }, 
    pending_dms_operations:{
      type: Object , 
      default:{
        entities_to_slot:[],
      }
    },
    genTriggered: { type: Boolean },
    generativeSentimentVerdict: { type: String, enum: ["positive", "negative", "neutral"] },
    generativeSentimentVerdictMetadata: { type: Object },
    testCaseId: { type: Schema.Types.ObjectId }
  },
  {
    minimize: false,
    timestamps: true,
    usePushEach: true
    // versionKey: false
  },
);
ChatSessionSchema.index({createdAt: 1});

ChatSessionSchema.statics.findOneOrCreate = async function findOneOrCreate(condition, doc) {
  return new Promise((resolve, reject) => {
    try {
      console.log('findOneOrCreate start ChatSessionSchema--', new Date());
      const self = this;
      self.findOne(condition, (err, result) => {
        if (err) {
          console.log('an error has occurred in ChatSessionSchema.statics.findOneOrCreate for condition-', condition);
          return;
        }
        return result ?
          (function () {
            console.log('found ChatSessionSchema');
            const resultR = {
              chatSession: result,
              createdFlag: false,
            };
            resolve(resultR);
          }())
          :
          self.create(doc, (err, result) => {
            if (err) {
              console.log('error occurred while creating PlatformSessionSchema doc for user.');
              return reject(err);
            }
            console.log('created PlatformSessionSchema');
            const resultR = {
              chatSession: result,
              createdFlag: true,
            };
            resolve(resultR);
          });
      });
    } catch (err) {
      console.log('An error has occurred--', err);
    }
  });
};


const ChatSession = mongoose.model('ChatSession', ChatSessionSchema, 'chat_sessions');



let takeAction = async (sDate, eDate, endDate) => {
    try {
        console.time("a")
        let result = await ChatSession.aggregate([
            {
                $match: {
                    createdAt: {
                        $gte: new Date(sDate),
                        $lt: new Date(eDate)
                    },
                    platformName: "whatsapp",
                    "context_variables.userRecommendRating": { $exists: true }
                }
            },
            {
                $project: {
                    psid: 1,
                    "Email": "$context_variables.Email",
                    "WorkPhone": "$context_variables.WorkPhone",
                    "Pnr": "$context_variables.Pnr",
                    "language": "$context_variables.language",
                    "userRecommendRating": "$context_variables.userRecommendRating"
                }
            },
            {
                $lookup: {
                    from: "chat_logs",
                    let: { sessionId: "$_id" },
                    pipeline: [
                        {
                            $match: {
                                $expr: {
                                    $eq: ["$sessionId", "$$sessionId"]
                                }
                            }
                        },
                        {
                            $sort: { createdAt: 1 } // Ascending order
                        }
                    ],
                    as: "chatLogs"
                }
            }
        ]).allowDiskUse(true)
        console.timeEnd("a")

        // Log worksheet state
        console.log(`Working on worksheet: ${worksheet.name}`)
        console.log(`Initial row count: ${worksheet.rowCount}`)

        console.log("result --->", result.length)

        let processedCount = 0
        let rows = []

        let arr = ['1', '١', '2', '٢', '3', '٣', '4', '٤', '5', '٥', '6', '٦', '7', '٧', '8', '٨', '9', '٩', '10', '١٠'];

        // Prepare all rows first
        for (let data of result) {
            let chatlogs = data["chatLogs"]
            let flag = "false"
            let userMessage;
            let chatFlag = false
            for (let chat of chatlogs) {
                const sender = chat.sender ?? ""
                if (chatFlag) {
                    if (sender === "customer") {
                        let message = chat?.message?.result?.messages?.[0]?.replyInfo?.messageText ?? ""
                        userMessage = chat?.message?.result?.messages?.[0]?.payload?.text ?? ""
                        if (message === 'مدى احتمالية أن توصي بشركة طيران ناس لصديق أو زميل ؟ اختر من 1 إلى 10<br><b>(1 غير راضي, راضي 10)</b>' || message === "How likely are you to recommend flynas to a friend or colleague, on a scale 1 to 10?<br>(<b>1</b> being <b>Not at all likely</b> & <b>10</b> being <b>Extremely likely</b>)") {
                            flag = "true"
                        }else if(arr.includes(userMessage)){
                        }else{
                            console.log("rajkumar")
                            chatFlag = false
                        }
                        break;
                    }else{
                        console.log("amrit")
                        chatFlag = false
                        break
                    }
                } else {
                    if (sender === "chatbot") {
                        const botMessage = chat?.message?.result?.bot_messages?.[0]?.payload?.subtitle ?? ""
                        if (botMessage === 'مدى احتمالية أن توصي بشركة طيران ناس لصديق أو زميل ؟ اختر من 1 إلى 10<br><b>(1 غير راضي, راضي 10)</b>' || botMessage === "How likely are you to recommend flynas to a friend or colleague, on a scale 1 to 10?<br>(<b>1</b> being <b>Not at all likely</b> & <b>10</b> being <b>Extremely likely</b>)") {
                            chatFlag = true
                        }
                    }
                }
            }
            if (chatFlag) {
                let wrongRating = "false"
                if(userMessage?.toString()?.toLowerCase() === data.userRecommendRating?.toString()?.toLowerCase() && flag === "false"){
                    wrongRating = "true"
                }
                rows.push([endDate, data._id, data.Email, data.WorkPhone, data.Pnr, userMessage, data.userRecommendRating, data.language, flag, wrongRating])
            } else {
                console.log("need attention -->", data._id)

            }
            processedCount++
        }

        // Add all rows at once
        for (const rowData of rows) {
            const row = worksheet.addRow(rowData)
            await row.commit()
        }

        // Log final state
        console.log(`Final row count: ${worksheet.rowCount}`)
        console.log(`Successfully processed ${processedCount} records for period ${sDate} to ${eDate}`)

    } catch (error) {
        console.log("error in takeAction", error);
        throw error; // Re-throw to let the caller handle it
    }
}

const getData = async () => {
    try {
        // Connect to MongoDB once at the beginning
        await mongoose.connect('mongodb://reader:asFLkljdlna34!_L!@10.0.0.103:27017/flynasProdDB?authSource=flynasProdDB')
        // Add headers and commit
        const headerRow = worksheet.addRow(["Date", "sessionId", "Email", "WorkPhone", "Pnr", "userMessage", "userRecommendRating", "language", "buttonSelectionFlag", "wrongRating"])
        await headerRow.commit()
        let startDate = "2025-01-30" // prev month lastday - 1
        let endDate = "2025-01-31" // prev month last day
        for (let i = 1; i <= 28; i++) {
            startDate = moment(startDate).add(1, 'days').format("YYYY-MM-DD")
            endDate = moment(endDate).add(1, 'days').format("YYYY-MM-DD")

            let sDate = startDate + "T18:30:00.000Z"
            let eDate = endDate + "T18:30:00.000Z"
            console.log("startDate", sDate)
            console.log("endDate", eDate)

            await takeAction(sDate, eDate, endDate)
            console.log(`Completed processing for ${endDate}`)
        }

        // Close the connection after all operations are complete
        await mongoose.connection.close()
        console.log("MongoDB connection closed")
    } catch (error) {
        console.log("Error in getData:", error)
        // Ensure connection is closed even if there's an error
        if (mongoose.connection.readyState === 1) {
            await mongoose.connection.close()
        }
        throw error
    }
}

getData().then(async () => {
    console.log("Preparing to save workbook...")
    console.log(`Total worksheets: ${workbook.worksheets.length}`)
    for (const worksheet of workbook.worksheets) {
        console.log(`Worksheet '${worksheet.name}' has ${worksheet.rowCount} rows`)
    }

    await workbook
        .xlsx
        .writeFile("npsData" + '.xlsx')
        .then(() => {
            console.log("Excel file saved successfully");
        })
        .catch((err) => {
            console.log("Error saving Excel file:", err);
        });
}).catch((err) => {
    console.log("Error in main process:", err)
})