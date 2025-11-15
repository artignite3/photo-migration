// STEP 4: Final Report & Summary
// Run: node step4_finalReport.js

import XLSX from 'xlsx';
import dotenv from 'dotenv';
import fs from 'fs';

dotenv.config();

// ============ CONFIGURATION ============
const INPUT_EXCEL = process.env.INPUT_EXCEL_STEP4 || 'step3_verification_report.xlsx';
const FINAL_REPORT = 'FINAL_MIGRATION_REPORT.xlsx';
const SUMMARY_JSON = 'migration_summary.json';

// ============ READ EXCEL ============
function readExcelFile() {
  try {
    console.log(`📂 Reading verification report: ${INPUT_EXCEL}\n`);
    
    if (!fs.existsSync(INPUT_EXCEL)) {
      throw new Error(`File not found: ${INPUT_EXCEL}`);
    }
    
    const workbook = XLSX.readFile(INPUT_EXCEL);
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(worksheet);
    
    console.log(`✅ Loaded ${data.length} rows\n`);
    
    return data;
    
  } catch (error) {
    console.error('❌ Error reading file:', error.message);
    throw error;
  }
}

// ============ ANALYZE DATA ============
function analyzeData(data) {
  const analysis = {
    totalRecords: data.length,
    successful: 0,
    failed: 0,
    partialSuccess: 0,
    urlAccessible: 0,
    urlNotAccessible: 0,
    missingData: 0,
    
    // Details
    successfulRows: [],
    failedRows: [],
    urlIssues: [],
    
    // File sizes
    totalSize: 0,
    avgSize: 0,
    
    // Timing
    startTime: null,
    endTime: null
  };
  
  data.forEach(row => {
    // Count by status
    if (row.verificationStatus === '✅ Perfect') {
      analysis.successful++;
      analysis.successfulRows.push({
        id: row.id,
        name: row.name,
        url: row.photoUrl
      });
    } else if (row.verificationStatus === '⚠️ Minor Issues') {
      analysis.partialSuccess++;
    } else {
      analysis.failed++;
      analysis.failedRows.push({
        id: row.id,
        name: row.name,
        issues: row.issues,
        error: row.blobError || row.urlError
      });
    }
    
    // URL accessibility
    if (row.urlAccessible === 'Yes') {
      analysis.urlAccessible++;
    } else if (row.photoUrl && row.photoUrl.trim() !== '') {
      analysis.urlNotAccessible++;
      analysis.urlIssues.push({
        id: row.id,
        name: row.name,
        url: row.photoUrl,
        error: row.urlError
      });
    }
    
    // Missing data
    if (!row.name || !row.photoBase64 || !row.photoUrl) {
      analysis.missingData++;
    }
    
    // Calculate sizes
    if (row.uploadedSize && row.uploadedSize.includes('KB')) {
      const size = parseFloat(row.uploadedSize);
      if (!isNaN(size)) {
        analysis.totalSize += size;
      }
    }
  });
  
  analysis.avgSize = analysis.totalRecords > 0 
    ? (analysis.totalSize / analysis.urlAccessible).toFixed(2) 
    : 0;
  
  // Success rate
  analysis.successRate = ((analysis.successful / analysis.totalRecords) * 100).toFixed(2);
  analysis.urlSuccessRate = ((analysis.urlAccessible / analysis.totalRecords) * 100).toFixed(2);
  
  return analysis;
}

// ============ GENERATE SUMMARY SHEET ============
function generateSummarySheet(analysis) {
  const summary = [
    { Metric: '📊 OVERALL STATISTICS', Value: '' },
    { Metric: 'Total Records Processed', Value: analysis.totalRecords },
    { Metric: 'Successfully Migrated', Value: analysis.successful },
    { Metric: 'Failed', Value: analysis.failed },
    { Metric: 'Partial Success', Value: analysis.partialSuccess },
    { Metric: 'Missing Data', Value: analysis.missingData },
    { Metric: '', Value: '' },
    
    { Metric: '🔗 URL VERIFICATION', Value: '' },
    { Metric: 'URLs Accessible', Value: analysis.urlAccessible },
    { Metric: 'URLs Not Accessible', Value: analysis.urlNotAccessible },
    { Metric: 'URL Success Rate', Value: analysis.urlSuccessRate + '%' },
    { Metric: '', Value: '' },
    
    { Metric: '📈 SUCCESS METRICS', Value: '' },
    { Metric: 'Overall Success Rate', Value: analysis.successRate + '%' },
    { Metric: 'Total Data Uploaded', Value: analysis.totalSize.toFixed(2) + ' KB' },
    { Metric: 'Average File Size', Value: analysis.avgSize + ' KB' },
    { Metric: '', Value: '' },
    
    { Metric: '✅ RESULT', Value: '' },
    {
      Metric: 'Migration Status',
      Value: analysis.successRate >= 90 ? '🎉 Excellent' :
             analysis.successRate >= 70 ? '✅ Good' :
             analysis.successRate >= 50 ? '⚠️ Moderate' :
             '❌ Needs Attention'
    }
  ];
  
  return summary;
}

// ============ MAIN REPORT GENERATION ============
async function generateFinalReport() {
  try {
    console.log('🚀 STEP 4: Generating Final Report\n');
    console.log('='.repeat(60));
    
    const data = readExcelFile();
    
    console.log('📊 Analyzing data...\n');
    const analysis = analyzeData(data);
    
    // Create workbook with multiple sheets
    const workbook = XLSX.utils.book_new();
    
    // Sheet 1: Summary
    console.log('📄 Creating Summary sheet...');
    const summaryData = generateSummarySheet(analysis);
    const summarySheet = XLSX.utils.json_to_sheet(summaryData);
    XLSX.utils.book_append_sheet(workbook, summarySheet, 'Summary');
    
    // Sheet 2: Successful Records
    console.log('📄 Creating Successful Records sheet...');
    const successfulSheet = XLSX.utils.json_to_sheet(
      data.filter(r => r.verificationStatus === '✅ Perfect')
    );
    XLSX.utils.book_append_sheet(workbook, successfulSheet, 'Successful');
    
    // Sheet 3: Failed Records
    console.log('📄 Creating Failed Records sheet...');
    const failedData = data.filter(r => 
      r.verificationStatus === '❌ URL Failed' || 
      r.verificationStatus === '❌ Failed'
    );
    if (failedData.length > 0) {
      const failedSheet = XLSX.utils.json_to_sheet(failedData);
      XLSX.utils.book_append_sheet(workbook, failedSheet, 'Failed');
    }
    
    // Sheet 4: All Data
    console.log('📄 Creating Complete Data sheet...');
    const allDataSheet = XLSX.utils.json_to_sheet(data);
    XLSX.utils.book_append_sheet(workbook, allDataSheet, 'Complete Data');
    
    // Save workbook
    console.log('\n💾 Saving final report...\n');
    XLSX.writeFile(workbook, FINAL_REPORT);
    console.log(`✅ Final report saved: ${FINAL_REPORT}\n`);
    
    // Save JSON summary
    const jsonSummary = {
      generatedAt: new Date().toISOString(),
      statistics: {
        total: analysis.totalRecords,
        successful: analysis.successful,
        failed: analysis.failed,
        partialSuccess: analysis.partialSuccess,
        successRate: analysis.successRate + '%'
      },
      urlVerification: {
        accessible: analysis.urlAccessible,
        notAccessible: analysis.urlNotAccessible,
        successRate: analysis.urlSuccessRate + '%'
      },
      dataVolume: {
        totalSize: analysis.totalSize.toFixed(2) + ' KB',
        averageSize: analysis.avgSize + ' KB'
      },
      successfulUrls: analysis.successfulRows.map(r => r.url),
      failedRecords: analysis.failedRows
    };
    
    fs.writeFileSync(SUMMARY_JSON, JSON.stringify(jsonSummary, null, 2));
    console.log(`✅ JSON summary saved: ${SUMMARY_JSON}\n`);
    
    // Console Report
    console.log('='.repeat(60));
    console.log('🎉 FINAL MIGRATION REPORT');
    console.log('='.repeat(60));
    console.log('');
    
    console.log('📊 OVERALL STATISTICS:');
    console.log(`   Total Records: ${analysis.totalRecords}`);
    console.log(`   ✅ Successful: ${analysis.successful} (${analysis.successRate}%)`);
    console.log(`   ❌ Failed: ${analysis.failed}`);
    console.log(`   ⚠️  Partial: ${analysis.partialSuccess}`);
    console.log('');
    
    console.log('🔗 URL VERIFICATION:');
    console.log(`   Accessible: ${analysis.urlAccessible}`);
    console.log(`   Not Accessible: ${analysis.urlNotAccessible}`);
    console.log(`   Success Rate: ${analysis.urlSuccessRate}%`);
    console.log('');
    
    console.log('📈 DATA VOLUME:');
    console.log(`   Total Uploaded: ${analysis.totalSize.toFixed(2)} KB`);
    console.log(`   Average Size: ${analysis.avgSize} KB`);
    console.log('');
    
    console.log('='.repeat(60));
    
    // Final verdict
    const verdict = analysis.successRate >= 90 ? '🎉 EXCELLENT!' :
                    analysis.successRate >= 70 ? '✅ GOOD!' :
                    analysis.successRate >= 50 ? '⚠️ MODERATE' :
                    '❌ NEEDS ATTENTION';
    
    console.log(`MIGRATION STATUS: ${verdict}`);
    console.log('='.repeat(60));
    console.log('');
    
    // Show issues if any
    if (analysis.failedRows.length > 0) {
      console.log('⚠️  FAILED RECORDS:\n');
      analysis.failedRows.slice(0, 10).forEach(r => {
        console.log(`   - ${r.name || 'Unknown'} (ID: ${r.id})`);
        console.log(`     Issues: ${r.issues}`);
        console.log(`     Error: ${r.error || 'N/A'}`);
        console.log('');
      });
      
      if (analysis.failedRows.length > 10) {
        console.log(`   ... and ${analysis.failedRows.length - 10} more (check Excel)\n`);
      }
    }
    
    // Next steps
    console.log('📋 FILES GENERATED:');
    console.log(`   1. ${FINAL_REPORT} - Complete Excel report`);
    console.log(`   2. ${SUMMARY_JSON} - JSON summary for API/integration`);
    console.log('');
    
    console.log('✨ NEXT STEPS:');
    if (analysis.successRate >= 90) {
      console.log('   ✅ Migration successful!');
      console.log('   👉 You can now use the photoUrl column in your application');
      console.log('   👉 Consider backing up the original Excel files');
    } else if (analysis.failedRows.length > 0) {
      console.log('   ⚠️  Some records failed');
      console.log('   👉 Check "Failed" sheet in Excel report');
      console.log('   👉 Fix issues and re-run step2_base64ToBlob.js for failed rows');
    }
    
    console.log('');
    console.log('='.repeat(60));
    console.log('🏁 ALL STEPS COMPLETE!');
    console.log('='.repeat(60));
    console.log('');
    
  } catch (error) {
    console.error('\n💥 FATAL ERROR:', error.message);
    throw error;
  }
}

// ============ RUN ============
generateFinalReport()
  .then(() => {
    console.log('✅ Final report generated successfully!');
    process.exit(0);
  })
  .catch(() => {
    console.error('❌ Report generation failed!');
    process.exit(1);
  });