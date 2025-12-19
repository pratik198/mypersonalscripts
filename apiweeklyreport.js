const fs = require("fs");
const path = require("path");
const xlsx = require("xlsx");

// Directory containing Excel files
const excelDir = "/home/ydvrahul19/Desktop/Repo/personal/excel_files"; // Update this path to your directory

// Output file name
const outputFileName = "Weekly_Report.xlsx";

// Function to process a single Excel file
function processExcelFile(filePath) {
  const workbook = xlsx.readFile(filePath);
  const sheetName = workbook.SheetNames[0]; // Assuming data is in the first sheet
  const worksheet = workbook.Sheets[sheetName];
  const jsonData = xlsx.utils.sheet_to_json(worksheet); // Convert sheet to JSON

  // Extract relevant columns
  return jsonData.map((row) => ({
    API: row.URL,
    SuccessCount: row["Success Count"],
    FailureCount: row["Failure Count"],
    TotalCount: row["Total Count"],
    FailurePercentage: row["Failure Count %"],
    Error502: row["502 Error Code"] || 0,
    Error500: row["500 Error Code"] || 0,
    Error400: row["400 Error Code"] || 0,
    Error422: row["422 Error Code"] || 0,
    TimeoutError: row["Timeout Error Code"] || 0,
    UndefinedError: row.Undefined || 0,
  }));
}

// Main function to consolidate data
function generateWeeklyReport() {
  const files = fs.readdirSync(excelDir); // Get all files in the directory
  const allData = [];

  files.forEach((file) => {
    if (path.extname(file).toLowerCase() === ".xlsx") {
      const filePath = path.join(excelDir, file);
      const fileData = processExcelFile(filePath);
      allData.push(...fileData); // Append data from each file
    }
  });

  // Aggregate data by API endpoint
  const aggregatedData = {};
  allData.forEach((row) => {
    if (!aggregatedData[row.API]) {
      aggregatedData[row.API] = {
        API: row.API,
        TotalHits: 0,
        SuccessCount: 0,
        FailureCount: 0,
        Error502: 0,
        Error500: 0,
        Error400: 0,
        Error422: 0,
        TimeoutError: 0,
        UndefinedError: 0,
        FailurePercentage: 0,
      };
    }

    aggregatedData[row.API].TotalHits += row.TotalCount || 0;
    aggregatedData[row.API].SuccessCount += row.SuccessCount || 0;
    aggregatedData[row.API].FailureCount += row.FailureCount || 0;
    aggregatedData[row.API].Error502 += row.Error502 || 0;
    aggregatedData[row.API].Error500 += row.Error500 || 0;
    aggregatedData[row.API].Error400 += row.Error400 || 0;
    aggregatedData[row.API].Error422 += row.Error422 || 0;
    aggregatedData[row.API].TimeoutError += row.TimeoutError || 0;
    aggregatedData[row.API].UndefinedError += row.UndefinedError || 0;

    // Recalculate failure percentage
    const total = aggregatedData[row.API].TotalHits;
    const failures = aggregatedData[row.API].FailureCount;
    aggregatedData[row.API].FailurePercentage =
      total > 0 ? ((failures / total) * 100).toFixed(2) + "%" : "0%";
  });

  // Convert aggregated data to an array
  const finalData = Object.values(aggregatedData);

  // Add SNO to each row
  finalData.forEach((row, index) => {
    row.SNO = index + 1;
  });

  // Create a new workbook and write the data
  const wsData = finalData.map((row) => ({
    SNO: row.SNO,
    API: row.API,
    "Total Hits": row.TotalHits,
    "API Success Count": row.SuccessCount,
    "API Failure Count": row.FailureCount,
    "API Failure Percentage": row.FailurePercentage,
    "502 Error Code": row.Error502,
    "500 Error Code": row.Error500,
    "400 Error Code": row.Error400,
    "422 Error Code": row.Error422,
    "Timeout Error Code": row.TimeoutError,
    "Undefined Error": row.UndefinedError,
  }));

  const worksheet = xlsx.utils.json_to_sheet(wsData);
  const workbook = xlsx.utils.book_new();
  xlsx.utils.book_append_sheet(workbook, worksheet, "Weekly Report");

  // Write the output file
  xlsx.writeFile(workbook, outputFileName);
  console.log(`Weekly report generated successfully: ${outputFileName}`);
}

// Run the script
generateWeeklyReport();