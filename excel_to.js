const fs = require('fs');
const xlsx = require('xlsx');

// Load the JSON data from the text file
const filePath = "/home/ydvrahul19/Downloads/hi.txt"; // Replace with the actual path to your file
let fileContent;
try {
    fileContent = fs.readFileSync(filePath, 'utf-8');
} catch (error) {
    console.error("Error reading the file:", error.message);
    process.exit(1);
}

// Preprocess the file content to make it valid JSON
let cleanedContent;
try {
    // Remove any trailing commas and wrap the content in an array if necessary
    cleanedContent = `[${fileContent.trim().replace(/}\s*,\s*$/, '}')}]`;
} catch (error) {
    console.error("Error cleaning up the JSON content:", error.message);
    process.exit(1);
}

// Parse the JSON data
let records;
try {
    records = JSON.parse(cleanedContent); // Parse the cleaned JSON string
} catch (error) {
    console.error("Error parsing JSON:", error.message);
    process.exit(1);
}

// Convert to worksheet
const worksheet = xlsx.utils.json_to_sheet(records);

// Create a new workbook and append the worksheet
const workbook = xlsx.utils.book_new();
xlsx.utils.book_append_sheet(workbook, worksheet, 'FeedbackData');

// Save to Excel file
const outputFilePath = './output11.xlsx';
xlsx.writeFile(workbook, outputFilePath);

console.log(`Excel file '${outputFilePath}' has been created successfully.`);