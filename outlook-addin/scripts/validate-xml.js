#!/usr/bin/env node

const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');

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

function validateXML() {
  log('🔍 Validating XML syntax...', 'blue');
  
  const manifestPath = path.join(__dirname, '..', 'manifest.xml');
  
  if (!fs.existsSync(manifestPath)) {
    log('❌ Manifest file not found!', 'red');
    process.exit(1);
  }

  try {
    // Try to use xmllint if available
    try {
      const result = execSync(`xmllint --noout "${manifestPath}"`, { encoding: 'utf8' });
      log('✅ XML syntax is valid (xmllint)', 'green');
    } catch (xmllintError) {
      // Fallback to basic XML validation
      log('⚠️  xmllint not available, using basic validation', 'yellow');
      
      const content = fs.readFileSync(manifestPath, 'utf8');
      
      // Basic XML validation checks
      const checks = [
        { name: 'XML Declaration', regex: /^<\?xml version="1\.0" encoding="UTF-8"\?>/ },
        { name: 'Root Element', regex: /<OfficeApp[^>]*>/ },
        { name: 'Closing Root Element', regex: /<\/OfficeApp>/ },
        { name: 'No Unclosed Tags', regex: /<[^>]*>[^<]*$/m, shouldNotMatch: true },
        { name: 'No Invalid Characters', regex: /[<>&]/, shouldNotMatch: true }
      ];

      let allValid = true;
      checks.forEach(check => {
        const matches = content.match(check.regex);
        if (check.shouldNotMatch) {
          if (matches) {
            log(`❌ ${check.name} validation failed`, 'red');
            allValid = false;
          } else {
            log(`✅ ${check.name} validation passed`, 'green');
          }
        } else {
          if (matches) {
            log(`✅ ${check.name} validation passed`, 'green');
          } else {
            log(`❌ ${check.name} validation failed`, 'red');
            allValid = false;
          }
        }
      });

      if (!allValid) {
        process.exit(1);
      }
    }

    log('🎉 XML validation completed successfully!', 'green');
    
  } catch (error) {
    log(`❌ Error during XML validation: ${error.message}`, 'red');
    process.exit(1);
  }
}

// Run validation
validateXML(); 