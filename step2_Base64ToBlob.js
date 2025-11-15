// STEP 2: Base64 to Vercel Blob Migration
// Run: node step2_base64ToBlob.js

import { put } from '@vercel/blob';
import XLSX from 'xlsx';
import dotenv from 'dotenv';
import fs from 'fs';

dotenv.config();

// ============ CONFIGURATION ============
const BLOB_TOKEN = process.env.BLOB_READ_WRITE_TOKEN;
const INPUT_EXCEL = process.env.INPUT_EXCEL || 'step1_output.xlsx';
const OUTPUT_EXCEL = process.env.OUTPUT_EXCEL_STEP2 || 'step2_output.xlsx';

// ============ VALIDATION ============
function validateConfig() {
  const errors = [];
  
  if (!BLOB_TOKEN) {
    errors.push('❌ BLOB_READ_WRITE_TOKEN missing in .env');
  }
  
  if (!fs.existsSync(INPUT_EXCEL)) {
    errors.push(`❌ Input Excel not found: ${INPUT_EXCEL}`);
  }
  
  if (errors.length > 0) {
    console.error('\n🚨 CONFIGURATION ERRORS:\n');
    errors.forEach(err => console.error(err));
    console.error('\n');
    process.exit(1);
  }
}

// ============ READ EXCEL ============
function readExcelFile() {
  try {
    console.log(`📂 Reading Excel: ${INPUT_EXCEL}\n`);
    
    const workbook = XLSX.readFile(INPUT_EXCEL);
    const sheetName = workbook.SheetNames[0];
    const worksheet = workbook.Sheets[sheetName];
    const data = XLSX.utils.sheet_to_json(worksheet);
    
    console.log(`✅ Found ${data.length} rows\n`);
    
    // Check for photoBase64 column
    if (data.length > 0 && !data[0].photoBase64) {
      throw new Error('Column "photoBase64" not found in Excel!');
    }
    
    return { data, workbook, sheetName };
    
  } catch (error) {
    console.error('❌ Error reading Excel:', error.message);
    throw error;
  }
}

// ============ PARSE BASE64 ============
function parseBase64(base64String) {
  try {
    if (!base64String || base64String.trim() === '') {
      return { success: false, error: 'Empty base64 string' };
    }
    
    const matches = base64String.match(/^data:(.+);base64,(.+)$/);
    
    if (!matches) {
      return { success: false, error: 'Invalid base64 format' };
    }
    
    const mimeType = matches[1];
    const base64Data = matches[2];
    const extension = mimeType.split('/')[1] || 'jpg';
    const buffer = Buffer.from(base64Data, 'base64');
    
    if (buffer.length === 0) {
      return { success: false, error: 'Empty buffer' };
    }
    
    return {
      success: true,
      buffer,
      mimeType,
      extension,
      size: buffer.length
    };
    
  } catch (error) {
    return { success: false, error: error.message };
  }
}

// ============ UPLOAD TO BLOB ============
async function uploadToBlob(buffer, filename, mimeType) {
  try {
    const blob = await put(filename, buffer, {
      access: 'public',
      contentType: mimeType,
      token: BLOB_TOKEN,
    });
    
    return { success: true, url: blob.url };
    
  } catch (error) {
    let errorMsg = error.message;
    
    if (error.message.includes('token')) {
      errorMsg = 'Invalid token';
    } else if (error.message.includes('size')) {
      errorMsg = 'File too large';
    } else if (error.message.includes('network')) {
      errorMsg = 'Network error';
    }
    
    return { success: false, error: errorMsg };
  }
}

// ============ MAIN MIGRATION ============
async function migrateToBlob() {
  try {
    console.log('🚀 STEP 2: Base64 to Vercel Blob Migration\n');
    console.log('='.repeat(60));
    
    validateConfig();
    
    const { data, workbook, sheetName } = readExcelFile();
    
    console.log('📊 Starting migration...\n');
    
    const results = [];
    let successCount = 0;
    let failCount = 0;
    let skipCount = 0;
    
    for (let i = 0; i < data.length; i++) {
      const row = data[i];
      const rowNumber = i + 2; // Excel row (1-indexed + header)
      
      console.log(`[${i + 1}/${data.length}] Row ${rowNumber}: ${row.name || row.filename || 'Unknown'}`);
      
      try {
        // Check if already has status = 'Failed'
        if (row.status && row.status.startsWith('Failed')) {
          console.log('  ⚠️  Previously failed - skipping\n');
          results.push({
            ...row,
            photoUrl: '',
            blobStatus: 'Skipped (previous error)',
            blobError: row.status
          });
          skipCount++;
          continue;
        }
        
        // Check if no base64
        if (!row.photoBase64 || row.photoBase64.trim() === '') {
          console.log('  ⚠️  No photo data - skipping\n');
          results.push({
            ...row,
            photoUrl: '',
            blobStatus: 'Skipped',
            blobError: 'No photo data'
          });
          skipCount++;
          continue;
        }
        
        // Parse base64
        console.log('  📦 Parsing Base64...');
        const parsed = parseBase64(row.photoBase64);
        
        if (!parsed.success) {
          throw new Error(parsed.error);
        }
        
        const sizeKB = (parsed.size / 1024).toFixed(2);
        console.log(`  ✅ Parsed: ${sizeKB} KB`);
        
        // Create filename
        const timestamp = Date.now();
        const safeName = (row.name || row.filename || `photo_${i}`)
          .replace(/[^a-zA-Z0-9]/g, '_')
          .substring(0, 30);
        const filename = `photos/${safeName}_${timestamp}.${parsed.extension}`;
        
        // Upload
        console.log('  ☁️  Uploading to Vercel Blob...');
        const upload = await uploadToBlob(parsed.buffer, filename, parsed.mimeType);
        
        if (!upload.success) {
          throw new Error(upload.error);
        }
        
        console.log('  ✅ Uploaded!');
        console.log(`  🔗 ${upload.url.substring(0, 70)}...`);
        
        results.push({
          ...row,
          photoUrl: upload.url,
          blobStatus: 'Success',
          blobError: '',
          uploadedSize: sizeKB + ' KB',
          uploadedAt: new Date().toISOString()
        });
        
        successCount++;
        console.log('  ✅ Success!\n');
        
        // Rate limiting
        await new Promise(resolve => setTimeout(resolve, 500));
        
      } catch (error) {
        console.error(`  ❌ Error: ${error.message}\n`);
        
        results.push({
          ...row,
          photoUrl: '',
          blobStatus: 'Failed',
          blobError: error.message,
          uploadedSize: '',
          uploadedAt: ''
        });
        
        failCount++;
      }
    }
    
    // Save updated Excel
    console.log('💾 Saving updated Excel...\n');
    
    const newWorksheet = XLSX.utils.json_to_sheet(results);
    workbook.Sheets[sheetName] = newWorksheet;
    XLSX.writeFile(workbook, OUTPUT_EXCEL);
    
    console.log(`✅ Excel saved: ${OUTPUT_EXCEL}\n`);
    
    // Summary
    console.log('='.repeat(60));
    console.log('🎉 STEP 2 COMPLETE!');
    console.log('='.repeat(60));
    console.log(`📊 Total Rows: ${data.length}`);
    console.log(`✅ Successfully Uploaded: ${successCount}`);
    console.log(`❌ Failed: ${failCount}`);
    console.log(`⚠️  Skipped: ${skipCount}`);
    console.log('='.repeat(60));
    
    console.log('\n📋 New Columns Added:');
    console.log('  - photoUrl: Public Vercel Blob URL');
    console.log('  - blobStatus: Success/Failed/Skipped');
    console.log('  - blobError: Error details (if any)');
    console.log('  - uploadedSize: File size uploaded');
    console.log('  - uploadedAt: Upload timestamp');
    
    console.log('\n✨ Next Step:');
    console.log('👉 Run: node step3_verification.js\n');
    
  } catch (error) {
    console.error('\n💥 FATAL ERROR:', error.message);
    throw error;
  }
}

// ============ RUN ============
migrateToBlob()
  .then(() => {
    console.log('✅ Script completed!');
    process.exit(0);
  })
  .catch(() => {
    console.error('❌ Script failed!');
    process.exit(1);
  });