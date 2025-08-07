#!/usr/bin/env node

const fs = require('fs');
const path = require('path');
const fetch = require('node-fetch');

// Colors for console output
const colors = {
  red: '\x1b[31m',
  green: '\x1b[32m',
  yellow: '\x1b[33m',
  blue: '\x1b[34m',
  reset: '\x1b[0m'
};

function log(message, color = 'reset') {
  console.log(`${colors[color]}${message}${colors.reset}`);
}

async function validateURLs() {
  log('🔍 Validating URLs in Teams App Manifest...', 'blue');
  
  const manifestPath = path.join(__dirname, '..', 'src', 'manifest', 'manifest.json');
  
  if (!fs.existsSync(manifestPath)) {
    log('❌ Manifest file not found!', 'red');
    process.exit(1);
  }

  try {
    const manifestContent = fs.readFileSync(manifestPath, 'utf8');
    const manifest = JSON.parse(manifestContent);

    // Extract all URLs from the manifest
    const urls = [];
    
    function extractUrls(obj, prefix = '') {
      Object.keys(obj).forEach(key => {
        const value = obj[key];
        if (typeof value === 'string' && (value.startsWith('http://') || value.startsWith('https://'))) {
          urls.push({ url: value, path: `${prefix}${key}` });
        } else if (typeof value === 'object' && value !== null && Array.isArray(value)) {
          value.forEach((item, index) => {
            if (typeof item === 'object' && item !== null) {
              extractUrls(item, `${prefix}${key}[${index}].`);
            }
          });
        } else if (typeof value === 'object' && value !== null) {
          extractUrls(value, `${prefix}${key}.`);
        }
      });
    }

    extractUrls(manifest);

    if (urls.length === 0) {
      log('⚠️  No URLs found in manifest', 'yellow');
      return;
    }

    log(`🔍 Found ${urls.length} URL(s) to validate`, 'blue');

    let allValid = true;
    const results = [];

    for (const { url, path } of urls) {
      try {
        log(`🔍 Checking: ${path} = ${url}`, 'blue');
        
        // Skip localhost URLs during validation
        if (url.includes('localhost') || url.includes('127.0.0.1')) {
          log(`⚠️  Skipping localhost URL: ${url}`, 'yellow');
          results.push({ url, path, status: 'skipped', reason: 'localhost' });
          continue;
        }

        // Skip ngrok URLs during validation (they might be temporary)
        if (url.includes('ngrok')) {
          log(`⚠️  Skipping ngrok URL: ${url}`, 'yellow');
          results.push({ url, path, status: 'skipped', reason: 'ngrok' });
          continue;
        }

        const response = await fetch(url, { 
          method: 'HEAD',
          timeout: 10000,
          headers: {
            'User-Agent': 'Mozilla/5.0 (compatible; Teams-App-Validator/1.0)'
          }
        });

        if (response.ok) {
          log(`✅ URL accessible: ${url} (${response.status})`, 'green');
          results.push({ url, path, status: 'success', code: response.status });
        } else {
          log(`❌ URL not accessible: ${url} (${response.status})`, 'red');
          results.push({ url, path, status: 'error', code: response.status });
          allValid = false;
        }

      } catch (error) {
        log(`❌ URL error: ${url} - ${error.message}`, 'red');
        results.push({ url, path, status: 'error', error: error.message });
        allValid = false;
      }
    }

    // Summary
    log('\n📊 URL Validation Summary:', 'blue');
    const successCount = results.filter(r => r.status === 'success').length;
    const errorCount = results.filter(r => r.status === 'error').length;
    const skippedCount = results.filter(r => r.status === 'skipped').length;

    log(`✅ Successful: ${successCount}`, 'green');
    log(`❌ Errors: ${errorCount}`, errorCount > 0 ? 'red' : 'green');
    log(`⚠️  Skipped: ${skippedCount}`, 'yellow');

    // Check for HTTPS compliance
    log('\n🔒 Checking HTTPS compliance...', 'blue');
    const nonHttpsUrls = urls.filter(({ url }) => 
      !url.startsWith('https://') && !url.includes('localhost')
    );

    if (nonHttpsUrls.length > 0) {
      log(`⚠️  Found ${nonHttpsUrls.length} non-HTTPS URL(s):`, 'yellow');
      nonHttpsUrls.forEach(({ url, path }) => {
        log(`   ${path}: ${url}`, 'yellow');
      });
    } else {
      log('✅ All URLs use HTTPS or localhost', 'green');
    }

    if (allValid) {
      log('🎉 All accessible URLs are valid!', 'green');
    } else {
      log('❌ Some URLs are not accessible', 'red');
      process.exit(1);
    }

  } catch (error) {
    log(`❌ Error validating URLs: ${error.message}`, 'red');
    process.exit(1);
  }
}

// Run validation
validateURLs(); 