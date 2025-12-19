const { MongoClient } = require('mongodb');
const XLSX = require('xlsx');

async function exportToExcel() {
    const uri = 'mongodb://reader:qMAf1aQTSvpe_5gu!q@10.0.51.206:27017/indigoProdDB?authSource=indigoProdDB'; // Replace with your MongoDB URI
        const client = new MongoClient(uri, { useNewUrlParser: true, useUnifiedTopology: true });
        const dbName = 'indigoProdDB'; // Replace with your database name

    try {
        await client.connect();
        const db = client.db(dbName);
        
        const pipeline = [
            {
                $match: { email: { $ne: "superadmin1" } }
            },
            {
                $lookup: {
                    from: "role",
                    localField: "roleId",
                    foreignField: "_id",
                    as: "roleData"
                }
            },
            { 
                $unwind: { 
                    path: "$roleData", 
                    preserveNullAndEmptyArrays: true 
                } 
            },
            {
                $lookup: {
                    from: "agent_analytics_testings",
                    let: { userPsid: "$psid" },
                    pipeline: [
                        {
                            $match: {
                                $expr: { $eq: ["$agentId", "$$userPsid"] },
                                activity: "login"
                            }
                        },
                        { $sort: { createdAt: -1 } },
                        { $limit: 1 }
                    ],
                    as: "loginData"
                }
            },
            {
                $addFields: {
                    lastLoginAttemptAt: {
                        $cond: {
                            if: { $gt: [{ $size: "$loginData" }, 0] },
                            then: { $arrayElemAt: ["$loginData.createdAt", 0] },
                            else: null
                        }
                    }
                }
            },
            {
                $project: {
                    pseudoName: 1,
                    isDeleted: 1,
                    isVerified: 1,
                    isActive: 1,
                    _id: 0,
                    email: 1,
                    roleId: 1,
                    roleName: "$roleData.name",
                    lastLoginAttemptAt: {
                        $cond: {
                            if: { $ifNull: ["$lastLoginAttemptAt", false] },
                            then: {
                                $dateToString: {
                                    format: "%m/%d/%Y %H:%M:%S",
                                    date: "$lastLoginAttemptAt",
                                    timezone: "+05:30"
                                }
                            },
                            else: ""
                        }
                    },
                    createdAt: {
                        $cond: {
                            if: { $ifNull: ["$createdAt", false] }, 
                            then: {
                                $dateToString: {
                                    format: "%m/%d/%Y %H:%M:%S",
                                    date: "$createdAt",
                                    timezone: "+05:30"
                                }
                            },
                            else: "" 
                        }
                    }
                }
            }
        ];

        const data = await db.collection('adminusers').aggregate(pipeline).toArray();
        
        // Convert to Excel
        const worksheet = XLSX.utils.json_to_sheet(data);
        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, 'Admin Users');
        XLSX.writeFile(workbook, 'admin_users.xlsx');
        
        console.log('Excel file created successfully!');
    } finally {
        await client.close();
    }
}

exportToExcel().catch(console.error);