const { MongoClient, ObjectId } = require('mongodb');
const ExcelJS = require('exceljs');

const uri = 'mongodb://reader:Re5ads54LdIds!!@10.1.49.127:27017/voicegenie-saasProdDB?authSource=voicegenie-saasProdDB'; // replace with your MongoDB URI
const dbName = 'voicegenie-saasProdDB';       // replace with your DB name

async function exportUsersToExcel() {
  const client = new MongoClient(uri);

  try {
    await client.connect();
    const db = client.db(dbName);
    const users = db.collection('users');

    const pipeline = [
      {
        $match: {
          "_id": {
            "$gte": ObjectId("680a83280000000000000000"),
            "$lte": ObjectId("682a27280000000000000000")
          }
        }
      },
      {
        $project: {
          userId: 1,
          nickname: 1,
          email: 1,
          email_verified: 1,
          phoneNumberVerified: 1,
          "productOnboardingStates.signedUp": 1,
          "productOnboardingStates.everCreatedAssistant": 1,
          "productOnboardingStates.everCreatedPhoneNumber": 1,
          "productOnboardingStates.everCreatedContactList": 1,
          "productOnboardingStates.everStartedCampaign": 1,
          "surveyInfo.source": 1,
          "surveyInfo.otherSource": 1,
          "surveyInfo.sourcePartnerText": 1,
          "surveyInfo.useCase": 1,
          "surveyInfo.otherUseCase": 1,
          "surveyInfo.painPoint": 1,
          "surveyInfo.websiteUrl": 1,
          createdAt: 1,
          phoneNumber: 1
        }
      }
    ];

    const cursor = users.aggregate(pipeline);
    const results = await cursor.toArray();

    const workbook = new ExcelJS.Workbook();
    const worksheet = workbook.addWorksheet('Users');

    worksheet.columns = [
      { header: 'User ID', key: 'userId', width: 20 },
      { header: 'Nickname', key: 'nickname', width: 20 },
      { header: 'Email', key: 'email', width: 30 },
      { header: 'Email Verified', key: 'email_verified', width: 15 },
      { header: 'Phone Verified', key: 'phoneNumberVerified', width: 15 },
      { header: 'Signed Up', key: 'signedUp', width: 15 },
      { header: 'Created Assistant', key: 'everCreatedAssistant', width: 18 },
      { header: 'Created Phone #', key: 'everCreatedPhoneNumber', width: 18 },
      { header: 'Created Contact List', key: 'everCreatedContactList', width: 20 },
      { header: 'Started Campaign', key: 'everStartedCampaign', width: 20 },
      { header: 'Source', key: 'source', width: 15 },
      { header: 'Other Source', key: 'otherSource', width: 20 },
      { header: 'Source Partner Text', key: 'sourcePartnerText', width: 25 },
      { header: 'Use Case', key: 'useCase', width: 20 },
      { header: 'Other Use Case', key: 'otherUseCase', width: 20 },
      { header: 'Pain Point', key: 'painPoint', width: 25 },
      { header: 'Website URL', key: 'websiteUrl', width: 30 },
      { header: 'Created At', key: 'createdAt', width: 20 },
      { header: 'Phone Number', key: 'phoneNumber', width: 20 }
    ];

    results.forEach(doc => {
      worksheet.addRow({
        userId: doc.userId || '',
        nickname: doc.nickname || '',
        email: doc.email || '',
        email_verified: doc.email_verified,
        phoneNumberVerified: doc.phoneNumberVerified,
        signedUp: doc.productOnboardingStates?.signedUp,
        everCreatedAssistant: doc.productOnboardingStates?.everCreatedAssistant,
        everCreatedPhoneNumber: doc.productOnboardingStates?.everCreatedPhoneNumber,
        everCreatedContactList: doc.productOnboardingStates?.everCreatedContactList,
        everStartedCampaign: doc.productOnboardingStates?.everStartedCampaign,
        source: doc.surveyInfo?.source,
        otherSource: doc.surveyInfo?.otherSource,
        sourcePartnerText: doc.surveyInfo?.sourcePartnerText,
        useCase: doc.surveyInfo?.useCase,
        otherUseCase: doc.surveyInfo?.otherUseCase,
        painPoint: doc.surveyInfo?.painPoint,
        websiteUrl: doc.surveyInfo?.websiteUrl,
        createdAt: doc.createdAt,
        phoneNumber: doc.phoneNumber
      });
    });

    await workbook.xlsx.writeFile('users_export.xlsx');
    console.log('✅ Excel file created: users_export.xlsx');

  } catch (err) {
    console.error('❌ Error:', err);
  } finally {
    await client.close();
  }
}

exportUsersToExcel();
