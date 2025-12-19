const XLSX = require('xlsx');
const axios = require('axios');

// Configuration
const INPUT_FILE = 'input.xlsx';
const OUTPUT_FILE = '/home/ydvrahul19/Desktop/Repo/personal/oupdated_sample.xlsx';
const API_URL = 'http://asus-ai.oriserve.com/results';
const MAX_RETRIES = 3; // Retry up to 3 times
const TIMEOUT_MS = 15000; // Increased timeout to 15 seconds
const REQUEST_DELAY = 1000; // 1 second delay between requests

async function testIntents() {
    try {
        const workbook = XLSX.readFile(INPUT_FILE);
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const data = XLSX.utils.sheet_to_json(worksheet);

        const results = [];
        
        for (const [index, row] of data.entries()) {
            const text = row.Text;
            const expectedIntent = row.IntentLabel;

            let retries = 0;
            let success = false;
            
            while (retries <= MAX_RETRIES && !success) {
                try {
                    // Add delay between requests
                    if (index > 0) await new Promise(resolve => setTimeout(resolve, REQUEST_DELAY));

                    const response = await axios.post(API_URL, { message: text }, {
                        headers: { 'Content-Type': 'application/json' },
                        timeout: TIMEOUT_MS
                    });

                    const predictedIntent = response.data.intent?.name || 'UNKNOWN';
                    const confidence = response.data.intent?.confidence || 0;
                    const match = predictedIntent === expectedIntent;

                    results.push({
                        ...row,
                        PredictedIntent: predictedIntent,
                        Confidence: confidence.toFixed(4),
                        Match: match ? 'Yes' : 'No',
                        Retries: retries
                    });

                    success = true;
                    console.log(`✅ Processed "${text}" (Attempt ${retries + 1})`);

                } catch (error) {
                    retries++;
                    if (retries > MAX_RETRIES) {
                        console.error(`❌ Failed "${text}" after ${MAX_RETRIES} retries:`, error.message);
                        results.push({
                            ...row,
                            PredictedIntent: 'ERROR',
                            Confidence: '0',
                            Match: 'No',
                            Retries: MAX_RETRIES
                        });
                    } else {
                        console.warn(`⚠️ Retry ${retries} for "${text}"...`);
                    }
                }
            }
        }

        // Create output Excel
        const outputSheet = XLSX.utils.json_to_sheet(results);
        const outputWorkbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(outputWorkbook, outputSheet, 'Results');
        XLSX.writeFile(outputWorkbook, OUTPUT_FILE);

        console.log(`✅ Testing completed. Results saved to ${OUTPUT_FILE}`);

    } catch (error) {
        console.error('❌ Fatal error:', error.message);
    }
}

testIntents();