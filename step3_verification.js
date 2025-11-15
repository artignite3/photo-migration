// STEP 3: Verification & Error Check
// Run: node step3_verification.js

import XLSX from 'xlsx';
import dotenv from 'dotenv';
import fs from 'fs';
import https from 'https';

dotenv.config();

// ============ CONFIGURATION ============
const INPUT_EXCEL = process.env.INPUT_EXCEL_STEP3 || 'step2_output.xlsx';
const OUTPUT_EXCEL = process.env.OUTPUT_EXCEL_STEP3 || 'step3_verification_report.xlsx';

// ============ READ EXCEL ============
function readExcelFile() {
  try {
    console.log(`📂 Reading Excel: ${INPUT_EXCEL}\n`);
    
    if (!fs.existsSync(INPUT_EXCEL)) {
      throw new Error(`File not found: ${INPUT_EXCEL}`);
    }
    
    const workbook = XLSX.readFile(INPUT_EXCEL);
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(worksheet);
    
    console.log(`✅ Found ${data.length} rows\n`);
    
    return { data, workbook, sheetName };
    
  } catch (error) {
    console.error('❌ Error reading Excel:', error.message);
    throw error;
  }
}

// ============ CHECK URL ACCESSIBILITY ============
function checkUrlAccessibility(url) {
  return new Promise((resolve) => {
    if (!url || url.trim() === '') {
      resolve({
        accessible: false,
        error: 'Empty URL',
        statusCode: null
      });
      return;
    }
    
    const timeout = 10000; // 10 seconds
    
    const req = https.get(url, { timeout }, (res) => {
      const statusCode = res.statusCode;
      
      if (statusCode >= 200 && statusCode < 300) {
        resolve({
          accessible: true,
          error: null,
          statusCode: statusCode
        });
      } else {
        resolve({
          accessible: false,
          error: `HTTP ${statusCode}`,
          statusCode: statusCode
        });
      }
      
      // Abort to save bandwidth
      res.destroy();
    });
    
    req.on('error', (error) => {
      resolve({
        accessible: false,
        error: error.message,
        statusCode: null
      });
    });
    
    req.on('timeout', () => {
      req.destroy();
      resolve({
        accessible: false,
        error: 'Timeout',
        statusCode: null
      });
    });
  });
}

// ============ VERIFY SINGLE ROW ============
async function verifyRow(row, index) {
  const rowNumber = index + 2;
  
  const checks = {
    hasName: !!row.name && row.name.trim() !== '',
    hasBase64: !!row.photoBase64 && row.photoBase64.trim() !== '',
    hasUrl: !!row.photoUrl && row.photoUrl.trim() !== '',
    blobStatus: row.blobStatus || 'Unknown',
    urlAccessible: false,
    urlError: '',
    statusCode: null
  };
  
  // Check URL accessibility
  if (checks.hasUrl) {
    const urlCheck = await checkUrlAccessibility(row.photoUrl);
    checks.urlAccessible = urlCheck.accessible;
    checks.urlError = urlCheck.error || '';
    checks.statusCode = urlCheck.statusCode;
  } else {
    checks.urlError = 'No URL';
  }
  
  // Overall status
  let overallStatus = 'Unknown';
  let issues = [];
  
  if (!checks.hasName) issues.push('Missing name');
  if (!checks.hasBase64) issues.push('No Base64');
  if (!checks.hasUrl) issues.push('No URL');
  if (checks.hasUrl && !checks.urlAccessible) issues.push('URL not accessible');
  
  if (issues.length === 0 && checks.urlAccessible) {
    overallStatus = '✅ Perfect';
  } else if (checks.hasUrl && checks.urlAccessible) {
    overallStatus = '⚠️ Minor Issues';
  } else if (checks.hasUrl && !checks.urlAccessible) {
    overallStatus = '❌ URL Failed';
  } else {
    overallStatus = '❌ Failed';
  }
  
  return {
    ...row,
    verificationStatus: overallStatus,
    hasName: checks.hasName ? 'Yes' : 'No',
    hasBase64: checks.hasBase64 ? 'Yes' : 'No',
    hasUrl: checks.hasUrl ? 'Yes' : 'No',
    urlAccessible: checks.urlAccessible ? 'Yes' : 'No',
    urlStatusCode: checks.statusCode || 'N/A',
    issues: issues.join(', ') || 'None',
    verifiedAt: new Date().toISOString()
  };
}

// ============ MAIN VERIFICATION ============
async function runVerification() {
  try {
    console.log('🚀 STEP 3: Verification & Error Check\n');
    console.log('='.repeat(60));
    
    const { data, workbook, sheetName } = readExcelFile();
    
    console.log('🔍 Starting verification...\n');
    console.log('This may take a while (checking URLs)...\n');
    
    const results = [];
    const stats = {
      perfect: 0,
      minorIssues: 0,
      urlFailed: 0,
      failed: 0
    };
    
    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const rowNumber = i + 2;
      
      console.log(`[${i + 1}/${data.length}] Row ${rowNumber}: ${row.name || 'Unknown'}`);
      
      const verified = await verifyRow(row, i);
      results.push(verified);
      
      // Update stats
      if (verified.verificationStatus === '✅ Perfect') {
        stats.perfect++;
        console.log('  ✅ Perfect - All checks passed');
      } else if (verified.verificationStatus === '⚠️ Minor Issues') {
        stats.minorIssues++;
        console.log(`  ⚠️  Minor Issues: ${verified.issues}`);
      } else if (verified.verificationStatus === '❌ URL Failed') {
        stats.urlFailed++;
        console.log(`  ❌ URL Failed: ${verified.urlError}`);
      } else {
        stats.failed++;
        console.log(`  ❌ Failed: ${verified.issues}`);
      }
      
      console.log('');
      
      // Small delay to avoid overwhelming
      await new Promise(resolve => setTimeout(resolve, 200));
    }
    
    // Save verification report
    console.log('💾 Saving verification report...\n');
    
    const newWorksheet = XLSX.utils.json_to_sheet(results);
    workbook.Sheets[sheetName] = newWorksheet;
    XLSX.writeFile(workbook, OUTPUT_EXCEL);
    
    console.log(`✅ Report saved: ${OUTPUT_EXCEL}\n`);
    
    // Detailed Summary
    console.log('='.repeat(60));
    console.log('🎉 STEP 3 COMPLETE - VERIFICATION REPORT');
    console.log('='.repeat(60));
    console.log(`📊 Total Rows Verified: ${data.length}`);
    console.log(`✅ Perfect (No Issues): ${stats.perfect}`);
    console.log(`⚠️  Minor Issues: ${stats.minorIssues}`);
    console.log(`❌ URL Not Accessible: ${stats.urlFailed}`);
    console.log(`❌ Failed Completely: ${stats.failed}`);
    console.log('='.repeat(60));
    
    // Calculate success rate
    const successRate = ((stats.perfect / data.length) * 100).toFixed(2);
    console.log(`\n📈 Success Rate: ${successRate}%\n`);
    
    // Show issues breakdown
    if (stats.urlFailed > 0 || stats.failed > 0) {
      console.log('⚠️  ISSUES FOUND:\n');
      
      const failedRows = results.filter(r => 
        r.verificationStatus === '❌ URL Failed' || 
        r.verificationStatus === '❌ Failed'
      );
      
      console.log('Failed Rows:');
      failedRows.forEach(r => {
        console.log(`  - Row ${r.id}: ${r.name || 'Unknown'}`);
        console.log(`    Issues: ${r.issues}`);
        console.log(`    URL Error: ${r.urlError || 'N/A'}`);
        console.log('');
      });
    }
    
    console.log('📋 Verification Report Columns:');
    console.log('  - verificationStatus: Overall status');
    console.log('  - hasName: Name present?');
    console.log('  - hasBase64: Base64 data present?');
    console.log('  - hasUrl: Vercel URL present?');
    console.log('  - urlAccessible: URL working?');
    console.log('  - urlStatusCode: HTTP status code');
    console.log('  - issues: List of issues found');
    console.log('  - verifiedAt: Verification timestamp');
    
    console.log('\n✨ Next Step:');
    console.log('👉 Run: node step4_finalReport.js\n');
    
  } catch (error) {
    console.error('\n💥 FATAL ERROR:', error.message);
    throw error;
  }
}

// ============ RUN ============
runVerification()
  .then(() => {
    console.log('✅ Verification completed!');
    process.exit(0);
  })
  .catch(() => {
    console.error('❌ Verification failed!');
    process.exit(1);
  });