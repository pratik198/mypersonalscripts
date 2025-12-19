const ExcelJS = require("exceljs");
const he = require("he"); // for decoding HTML entities

// Function to remove HTML tags and decode entities
function cleanText(str) {
  if (!str || typeof str !== "string") return "";
  let text = str.replace(/<[^>]+>/g, " "); // remove HTML tags
  text = he.decode(text);                   // decode HTML entities
  text = text.replace(/\s+/g, " ").trim(); // normalize spaces
  return text;
}

async function cleanChatExcel(inputFile, outputFile) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(inputFile);

  const worksheet = workbook.worksheets[0]; // assuming first sheet
  const chatCol = worksheet.getRow(1).values.indexOf("Chat"); // find column index of "Chat"
  if (chatCol === -1) {
    console.error("❌ 'Chat' column not found!");
    return;
  }

  // Loop through all rows (skip header)
  worksheet.eachRow({ includeEmpty: false }, function (row, rowNumber) {
    if (rowNumber === 1) return; // skip header
    const cell = row.getCell(chatCol);
    cell.value = cleanText(cell.value);
  });

  await workbook.xlsx.writeFile(outputFile);
  console.log(`✅ Cleaned Excel saved as: ${outputFile}`);
}

// Usage
const inputFile = "combined_output.xlsx";       // replace with your file
const outputFile = "cleaned.xlsx";    // output file

cleanChatExcel(inputFile, outputFile).catch(console.error);
