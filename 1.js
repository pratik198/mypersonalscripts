const XLSX = require('xlsx');
const fs = require('fs');

// Read the Excel file
const INPUT_FILE = 'campaign_calls.xlsx'; // Replace with your actual filename

function analyzeDurations() {
  try {
    // Read Excel file
    const workbook = XLSX.readFile(INPUT_FILE);
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    
    // Convert to JSON
    const data = XLSX.utils.sheet_to_json(worksheet);
    
    // Initialize counters for each duration range
    const ranges = {
      '1-30 sec': 0,
      '30-45 sec': 0,
      '45-60 sec': 0,
      '60-75 sec': 0,
      '75-100 sec': 0,
      '100-150 sec': 0,
      '150-200 sec': 0,
      '200-250 sec': 0,
      '250-300 sec': 0,
      '300+ sec': 0
    };
    
    // Count calls in each range
    data.forEach(row => {
      const duration = row['Duration (seconds)'];
      
      if (duration >= 1 && duration <= 30) {
        ranges['1-30 sec']++;
      } else if (duration > 30 && duration <= 45) {
        ranges['30-45 sec']++;
      } else if (duration > 45 && duration <= 60) {
        ranges['45-60 sec']++;
      } else if (duration > 60 && duration <= 75) {
        ranges['60-75 sec']++;
      } else if (duration > 75 && duration <= 100) {
        ranges['75-100 sec']++;
      } else if (duration > 100 && duration <= 150) {
        ranges['100-150 sec']++;
      } else if (duration > 150 && duration <= 200) {
        ranges['150-200 sec']++;
      } else if (duration > 200 && duration <= 250) {
        ranges['200-250 sec']++;
      } else if (duration > 250 && duration <= 300) {
        ranges['250-300 sec']++;
      } else if (duration > 300) {
        ranges['300+ sec']++;
      }
    });
    
    // Display results
    console.log('\n📊 Call Duration Analysis Report');
    console.log('=' .repeat(50));
    console.log(`Total Calls: ${data.length}\n`);
    
    // Prepare data for Excel export
    const reportData = [];
    
    Object.entries(ranges).forEach(([range, count]) => {
      const percentage = ((count / data.length) * 100).toFixed(2);
      console.log(`${range.padEnd(15)} : ${count.toString().padStart(4)} calls (${percentage}%)`);
      
      reportData.push({
        'Duration Range': range,
        'Call Count': count,
        'Percentage': `${percentage}%`
      });
    });
    
    console.log('=' .repeat(50));
    
    // Create Excel report
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.json_to_sheet(reportData);
    
    // Auto-size columns
    ws['!cols'] = [
      { wch: 20 },  // Duration Range
      { wch: 12 },  // Call Count
      { wch: 12 }   // Percentage
    ];
    
    XLSX.utils.book_append_sheet(wb, ws, 'Duration Analysis');
    
    // Generate filename with timestamp
    const timestamp = new Date().toISOString().replace(/[:.]/g, '-').slice(0, -5);
    const outputFile = `duration_analysis_${timestamp}.xlsx`;
    
    XLSX.writeFile(wb, outputFile);
    
    console.log(`\n✅ Analysis report saved to: ${outputFile}`);
    
  } catch (error) {
    console.error('Error:', error.message);
    console.log('\nMake sure the Excel file exists and the filename is correct.');
  }
}

// Run the analysis
analyzeDurations();