import { put, list } from '@vercel/blob';
import dotenv from 'dotenv';

dotenv.config();

async function testToken() {
  try {
    console.log('🔍 Testing Vercel Token...\n');
    
    // Test 1: List blobs
    console.log('Test 1: Checking token validity...');
    const { blobs } = await list({
      token: process.env.BLOB_READ_WRITE_TOKEN,
    });
    console.log('✅ Token is valid!');
    console.log(`📊 Blobs found: ${blobs.length}\n`);
    
    // Test 2: Upload test file
    console.log('Test 2: Testing upload permission...');
    const testData = 'Hello from photo-migration!';
    const blob = await put('test-file.txt', testData, {
      access: 'public',
      token: process.env.BLOB_READ_WRITE_TOKEN,
    });
    console.log('✅ Upload successful!');
    console.log(`🔗 Test file URL: ${blob.url}\n`);
    
    console.log('🎉 All tests passed! Token is working correctly.\n');
    
  } catch (error) {
    console.error('❌ Token test failed!');
    console.error('Error:', error.message);
    console.error('\n💡 Possible issues:');
    console.error('   1. Token is invalid or expired');
    console.error('   2. Token not set in .env file');
    console.error('   3. Wrong token format\n');
  }
}

testToken();