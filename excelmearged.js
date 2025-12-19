const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');

// 👇 Add your Excel file paths here
const inputFiles = [
  './template_counts10-15.xlsx',
  './template_counts1-10.xlsx',
  './template_counts15-20.xlsx',
  './template_counts20-25.xlsx',
  './template_counts25-31.xlsx'
];

const outputFile = './merged_templates.xlsx';

async function mergeExcelFiles() {
  const templateCounts = new Map();

  for (const file of inputFiles) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(file);
    const sheet = workbook.worksheets[0];

    sheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
      if (rowNumber === 1) return; // Skip header
      const template = row.getCell(1).text.trim();
      const count = parseInt(row.getCell(2).value, 10) || 0;

      if (templateCounts.has(template)) {
        templateCounts.set(template, templateCounts.get(template) + count);
      } else {
        templateCounts.set(template, count);
      }
    });
  }

  // 🔄 Write merged data to new Excel
  const outWorkbook = new ExcelJS.Workbook();
  const outSheet = outWorkbook.addWorksheet('Merged Templates');

  // Headers
  outSheet.columns = [
    { header: 'Template', key: 'template', width: 30 },
    { header: 'Count', key: 'count', width: 15 }
  ];

  // Data
  for (const [template, count] of templateCounts.entries()) {
    outSheet.addRow({ template, count });
  }

  await outWorkbook.xlsx.writeFile(outputFile);
  console.log(`✅ Merged Excel created: ${outputFile}`);
}

mergeExcelFiles().catch(console.error);
