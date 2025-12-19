// install: npm install exceljs fs path

const ExcelJS = require("exceljs");
const fs = require("fs");
const path = require("path");

async function mergeExcelFiles() {
  // folder where your Excel files are stored
  const folderPath = "./effiles"; // change to your folder
  const files = fs.readdirSync(folderPath).filter(f => f.endsWith(".xlsx"));

  const finalWorkbook = new ExcelJS.Workbook();

  for (const file of files) {
    const workbook = new ExcelJS.Workbook();
    const filePath = path.join(folderPath, file);
    await workbook.xlsx.readFile(filePath);

    // take the first sheet of each file (or loop through all if needed)
    workbook.eachSheet((sheet, sheetId) => {
      // create a new sheet in the final workbook
      const newSheet = finalWorkbook.addWorksheet(
        path.basename(file, ".xlsx") + "_" + sheet.name // keep original sheet name
      );

      // copy rows
      sheet.eachRow({ includeEmpty: true }, (row, rowNumber) => {
        const newRow = newSheet.getRow(rowNumber);
        row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
          newRow.getCell(colNumber).value = cell.value;
        });
        newRow.commit();
      });
    });
  }

  // save merged workbook
  await finalWorkbook.xlsx.writeFile("excel_mergerda;;.xlsx");
  console.log("✅ Merged file saved as merged_excels.xlsx");
}

mergeExcelFiles();
