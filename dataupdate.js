const { MongoClient } = require("mongodb");

const MONGO_URI = "mongodb://ori-yashikachauhanRW:PranT_!70aZKz_!!@13.235.184.203:27017/ori-vodafone-dev?authSource=ori-vodafone-dev";
const DB_NAME = "ori-vodafone-dev";
const COLLECTION_NAME = "messages";

// Define all old-to-new URL mappings
const oldToNewLinks = {
  "https://vi.app.link/ViUHiW": "https://viapp.onelink.me/bSC3/ViUHiW"
};

async function main() {
  const client = new MongoClient(MONGO_URI, { useNewUrlParser: true, useUnifiedTopology: true });

  try {
    await client.connect();
    console.log("✅ Connected to MongoDB");

    const db = client.db(DB_NAME);
    const collection = db.collection(COLLECTION_NAME);

    for (const [oldUrl, newUrl] of Object.entries(oldToNewLinks)) {
      const regex = new RegExp(oldUrl.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g');

      // 1. Update top-level `text` field
      const textDocs = await collection.find({ text: { $regex: regex } }).toArray();
      let updatedTextCount = 0;
      for (const doc of textDocs) {
        const newText = doc.text.replace(regex, newUrl);
        await collection.updateOne({ _id: doc._id }, { $set: { text: newText } });
        updatedTextCount++;
      }
      console.log(`📝 Updated 'text' field in ${updatedTextCount} documents.`);

      // 2. Update buttons[].url
      const buttonDocs = await collection.find({ "buttons.url": oldUrl }).toArray();
      let updatedButtonsCount = 0;
      for (const doc of buttonDocs) {
        const updatedButtons = doc.buttons.map(button => {
          if (button.url === oldUrl) {
            return { ...button, url: newUrl };
          }
          return button;
        });
        await collection.updateOne({ _id: doc._id }, { $set: { buttons: updatedButtons } });
        updatedButtonsCount++;
      }
      console.log(`🔘 Updated 'buttons[].url' in ${updatedButtonsCount} documents.`);

      // 3. Update channels.buttons.{key}.url
      const channelButtonDocs = await collection.find({ "channels.buttons": { $exists: true } }).toArray();
      let updatedChannelButtonsCount = 0;
      for (const doc of channelButtonDocs) {
        const updatedButtons = { ...doc.channels.buttons };
        let updated = false;

        for (const [key, button] of Object.entries(updatedButtons)) {
          if (button?.url === oldUrl) {
            updatedButtons[key].url = newUrl;
            updated = true;
          }
        }

        if (updated) {
          await collection.updateOne({ _id: doc._id }, { $set: { "channels.buttons": updatedButtons } });
          updatedChannelButtonsCount++;
        }
      }
      console.log(`📦 Updated 'channels.buttons.*.url' in ${updatedChannelButtonsCount} documents.`);

      // 4. Update channels.android.text
      const androidDocs = await collection.find({ "channels.android.text": { $regex: regex } }).toArray();
      let updatedAndroidTextCount = 0;
      for (const doc of androidDocs) {
        const currentText = doc.channels.android.text;
        const newText = currentText.replace(regex, newUrl);
        await collection.updateOne({ _id: doc._id }, { $set: { "channels.android.text": newText } });
        updatedAndroidTextCount++;
      }
      console.log(`📱 Updated 'channels.android.text' in ${updatedAndroidTextCount} documents.`);
    }

    console.log("🎉 All URL updates completed successfully.");
  } catch (err) {
    console.error("❌ Error:", err);
  } finally {
    await client.close();
    console.log("🔌 MongoDB connection closed.");
  }
}

main();
