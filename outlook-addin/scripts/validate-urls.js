#!/usr/bin/env node

const fs = require('fs');
const path = require('path');
const { DOMParser } = require('xmldom');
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
  log('🔍 Validating URLs in manifest...', 'blue');
  
  const manifestPath = path.join(__dirname, '..', 'manifest.xml');
  
  if (!fs.existsSync(manifestPath)) {
    log('❌ Manifest file not found!', 'red');
    process.exit(1);
  }

  try {
    const manifestContent = fs.readFileSync(manifestPath, 'utf8');
    const parser = new DOMParser();
    const doc = parser.parseFromString(manifestContent, 'text/xml');

    // Extract all URLs from the manifest
    const urlElements = [];
    
    // Get all elements with DefaultValue attributes
    const allElements = doc.getElementsByTagName('*');
    for (let i = 0; i < allElements.length; i++) {
      const element = allElements[i];
      const tagName = element.tagName;
      
      if (['SourceLocation', 'IconUrl', 'HighResolutionIconUrl', 'SupportUrl'].includes(tagName)) {
        urlElements.push(element);
      }
    }

    const urls = [];
    urlElements.forEach(element => {
      const url = element.getAttribute('DefaultValue') || element.textContent;
      if (url && url.trim()) {
        urls.push(url.trim());
      }
    });

    if (urls.length === 0) {
      log('⚠️  No URLs found in manifest', 'yellow');
      return;
    }

    log(`🔍 Found ${urls.length} URL(s) to validate`, 'blue');

    let allValid = true;
    const results = [];

    for (const url of urls) {
      try {
        log(`🔍 Checking: ${url}`, 'blue');
        
        // Skip localhost URLs during validation
        if (url.includes('localhost') || url.includes('127.0.0.1')) {
          log(`⚠️  Skipping localhost URL: ${url}`, 'yellow');
          results.push({ url, status: 'skipped', reason: 'localhost' });
          continue;
        }

        // Skip ngrok URLs during validation (they might be temporary)
        if (url.includes('ngrok')) {
          log(`✅ Skipping ngrok URL (development): ${url}`, 'green');
          results.push({ url, status: 'skipped', reason: 'ngrok_development' });
          continue;
        }

        const response = await fetch(url, { 
          method: 'HEAD',
          timeout: 10000,
          headers: {
            'User-Agent': 'Mozilla/5.0 (compatible; Outlook-Addin-Validator/1.0)'
          }
        });

        if (response.ok) {
          log(`✅ URL accessible: ${url} (${response.status})`, 'green');
          results.push({ url, status: 'success', code: response.status });
        } else {
          log(`❌ URL not accessible: ${url} (${response.status})`, 'red');
          results.push({ url, status: 'error', code: response.status });
          allValid = false;
        }

      } catch (error) {
        log(`❌ URL error: ${url} - ${error.message}`, 'red');
        results.push({ url, status: 'error', error: error.message });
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
    log(`✅ Development URLs (ngrok/localhost): ${skippedCount}`, 'green');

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