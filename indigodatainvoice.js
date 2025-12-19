// install dependencies before running:
// npm install mongodb exceljs

const { MongoClient } = require("mongodb");
const ExcelJS = require("exceljs");

async function exportAdminUsersToExcel() {
  const uri = "mongodb://reader:qMAf1aQTSvpe_5gu!q@10.0.51.206:27017/indigoProdDB?authSource=indigoProdDB"; // Change to your MongoDB URI
  const dbName = "indigoProdDB";       // Change to your DB name

  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db(dbName);

    const results = await db.collection("adminusers").aggregate([
      {
        $match: {
          email: { $ne: "superadmin1" }
        }
      },
      {
        $lookup: {
          from: "role",
          localField: "roleId",
          foreignField: "_id",
          as: "roleData"
        }
      },
      { $unwind: { path: "$roleData", preserveNullAndEmptyArrays: true } },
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
          roleName: "$roleData.name",
          roleId: 1,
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
    ]).toArray();

    // Create workbook & worksheet
    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet("Admin Users");

    // Add header row
    if (results.length > 0) {
      worksheet.columns = Object.keys(results[0]).map(key => ({
        header: key,
        key: key,
        width: 25
      }));
    }

    // Add data rows
    results.forEach(row => {
      worksheet.addRow(row);
    });

    // Save Excel file
    const filePath = "./admin_users.xlsx";
    await workbook.xlsx.writeFile(filePath);

    console.log(`✅ Excel file created successfully at: ${filePath}`);
  } catch (err) {
    console.error("❌ Error exporting data:", err);
  } finally {
    await client.close();
  }
}

exportAdminUsersToExcel();
