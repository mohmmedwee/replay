#!/usr/bin/env node

const fs = require('fs');
const path = require('path');
const { DOMParser } = require('xmldom');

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

function validateManifest() {
  log('🔍 Validating Outlook Add-in Manifest...', 'blue');
  
  const manifestPath = path.join(__dirname, '..', 'manifest.xml');
  
  if (!fs.existsSync(manifestPath)) {
    log('❌ Manifest file not found!', 'red');
    process.exit(1);
  }

  try {
    const manifestContent = fs.readFileSync(manifestPath, 'utf8');
    const parser = new DOMParser();
    const doc = parser.parseFromString(manifestContent, 'text/xml');

    // Check for parsing errors
    const errors = doc.getElementsByTagName('parsererror');
    if (errors.length > 0) {
      log('❌ XML parsing errors found:', 'red');
      for (let i = 0; i < errors.length; i++) {
        log(`   ${errors[i].textContent}`, 'red');
      }
      process.exit(1);
    }

    // Validate required elements
    const requiredElements = [
      'Id', 'Version', 'ProviderName', 'DefaultLocale', 
      'DisplayName', 'Description', 'IconUrl', 'HighResolutionIconUrl'
    ];

    log('✅ XML syntax is valid', 'green');
    log('🔍 Checking required elements...', 'blue');

    let allValid = true;
    requiredElements.forEach(elementName => {
      const element = doc.getElementsByTagName(elementName)[0];
      if (!element) {
        log(`❌ Missing required element: ${elementName}`, 'red');
        allValid = false;
      } else {
        log(`✅ Found ${elementName}`, 'green');
      }
    });

    // Validate Hosts
    const hosts = doc.getElementsByTagName('Host');
    if (hosts.length === 0) {
      log('❌ No Host elements found', 'red');
      allValid = false;
    } else {
      log(`✅ Found ${hosts.length} Host element(s)`, 'green');
    }

    // Validate Requirements
    const requirements = doc.getElementsByTagName('Requirements');
    if (requirements.length === 0) {
      log('❌ No Requirements element found', 'red');
      allValid = false;
    } else {
      log('✅ Requirements element found', 'green');
    }

    // Validate FormSettings
    const formSettings = doc.getElementsByTagName('FormSettings');
    if (formSettings.length === 0) {
      log('❌ No FormSettings element found', 'red');
      allValid = false;
    } else {
      log('✅ FormSettings element found', 'green');
    }

    // Validate VersionOverrides
    const versionOverrides = doc.getElementsByTagName('VersionOverrides');
    if (versionOverrides.length === 0) {
      log('⚠️  No VersionOverrides element found (optional but recommended)', 'yellow');
    } else {
      log('✅ VersionOverrides element found', 'green');
    }

    // Check for HTTPS URLs
    log('🔍 Checking URL security...', 'blue');
    
    const urlElements = [];
    const allElements = doc.getElementsByTagName('*');
    for (let i = 0; i < allElements.length; i++) {
      const element = allElements[i];
      const tagName = element.tagName;
      
      if (['SourceLocation', 'IconUrl', 'HighResolutionIconUrl'].includes(tagName)) {
        urlElements.push(element);
      }
    }
    
    urlElements.forEach(element => {
      const url = element.getAttribute('DefaultValue') || element.textContent;
      if (url && !url.startsWith('https://') && !url.startsWith('http://localhost')) {
        log(`⚠️  Non-HTTPS URL found: ${url}`, 'yellow');
      }
    });

    if (allValid) {
      log('🎉 Manifest validation passed!', 'green');
      log('✅ All required elements are present', 'green');
      log('✅ XML syntax is valid', 'green');
      log('✅ Basic structure is correct', 'green');
    } else {
      log('❌ Manifest validation failed!', 'red');
      process.exit(1);
    }

  } catch (error) {
    log(`❌ Error validating manifest: ${error.message}`, 'red');
    process.exit(1);
  }
}

// Run validation
validateManifest(); 