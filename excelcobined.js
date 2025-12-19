const fs = require('fs');
const path = require('path');
const XLSX = require('xlsx');

// Configuration
const inputDir = './excel_filess'; 
const outputFilePath = './combined_output.xlsx';
const MAX_CELL_LENGTH = 32767; // Excel's maximum cell length

// 1. Process all files and extract data
const files = fs.readdirSync(inputDir)
  .filter(file => file.endsWith('.xlsx') || file.endsWith('.xls'))
  .map(file => {
    const filePath = path.join(inputDir, file);
    const workbook = XLSX.readFile(filePath);
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    
    const data = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
    const headers = data[0];
    const rows = data.slice(1);

    return {
      filename: file,
      headers: headers,
      rows: rows
    };
  });

// 2. Combine all data
let allData = [];
let mainHeaders = [];

files.forEach(file => {
  if (file.rows.length === 0) return;

  if (mainHeaders.length === 0) {
    mainHeaders = file.headers;
  }

  // Process each row to check cell lengths
  const processedRows = file.rows.map(row => {
    return row.map(cell => {
      if (typeof cell === 'string' && cell.length > MAX_CELL_LENGTH) {
        console.warn(`Truncated cell in ${file.filename}: ${cell.slice(0, 50)}...`);
        return cell.slice(0, MAX_CELL_LENGTH);
      }
      return cell;
    });
  });

  allData.push(...processedRows);
});

// 3. Prepare final data structure
const finalData = [
  mainHeaders,
  ...allData
];

// 4. Create and save new Excel file
if (finalData.length > 0) {
  const newWorkbook = XLSX.utils.book_new();
  const newWorksheet = XLSX.utils.aoa_to_sheet(finalData);
  
  // Auto-fit columns
  newWorksheet['!cols'] = mainHeaders.map(() => ({ wch: 20 }));
  
  XLSX.utils.book_append_sheet(newWorkbook, newWorksheet, 'Combined Data');
  XLSX.writeFile(newWorkbook, outputFilePath);
  
  console.log(`\nCombined ${files.length} files into: ${outputFilePath}`);
} else {
  console.log('No data to process');
}