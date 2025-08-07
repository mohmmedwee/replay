#!/usr/bin/env node

const fs = require('fs');
const path = require('path');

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
  log('🔍 Validating Teams App Manifest...', 'blue');
  
  const manifestPath = path.join(__dirname, '..', 'src', 'manifest', 'manifest.json');
  
  if (!fs.existsSync(manifestPath)) {
    log('❌ Manifest file not found!', 'red');
    process.exit(1);
  }

  try {
    const manifestContent = fs.readFileSync(manifestPath, 'utf8');
    const manifest = JSON.parse(manifestContent);

    log('✅ JSON syntax is valid', 'green');
    log('🔍 Checking required fields...', 'blue');

    let allValid = true;

    // Required top-level fields
    const requiredFields = [
      '$schema', 'manifestVersion', 'version', 'id', 'packageName',
      'developer', 'name', 'description', 'icons', 'accentColor'
    ];

    requiredFields.forEach(field => {
      if (!manifest[field]) {
        log(`❌ Missing required field: ${field}`, 'red');
        allValid = false;
      } else {
        log(`✅ Found ${field}`, 'green');
      }
    });

    // Validate developer object
    if (manifest.developer) {
      const developerFields = ['name', 'websiteUrl', 'privacyUrl', 'termsOfUseUrl'];
      developerFields.forEach(field => {
        if (!manifest.developer[field]) {
          log(`⚠️  Missing developer field: ${field}`, 'yellow');
        } else {
          log(`✅ Found developer.${field}`, 'green');
        }
      });
    }

    // Validate name object
    if (manifest.name) {
      if (!manifest.name.short || !manifest.name.full) {
        log('❌ Name object must have both short and full properties', 'red');
        allValid = false;
      } else {
        log('✅ Name object is valid', 'green');
      }
    }

    // Validate description object
    if (manifest.description) {
      if (!manifest.description.short || !manifest.description.full) {
        log('❌ Description object must have both short and full properties', 'red');
        allValid = false;
      } else {
        log('✅ Description object is valid', 'green');
      }
    }

    // Validate icons
    if (manifest.icons) {
      if (!manifest.icons.outline || !manifest.icons.color) {
        log('❌ Icons object must have both outline and color properties', 'red');
        allValid = false;
      } else {
        log('✅ Icons object is valid', 'green');
      }
    }

    // Validate staticTabs
    if (manifest.staticTabs && Array.isArray(manifest.staticTabs)) {
      log(`✅ Found ${manifest.staticTabs.length} static tab(s)`, 'green');
      manifest.staticTabs.forEach((tab, index) => {
        if (!tab.entityId || !tab.name || !tab.contentUrl) {
          log(`❌ Static tab ${index} missing required fields`, 'red');
          allValid = false;
        }
      });
    }

    // Validate bots
    if (manifest.bots && Array.isArray(manifest.bots)) {
      log(`✅ Found ${manifest.bots.length} bot(s)`, 'green');
      manifest.bots.forEach((bot, index) => {
        if (!bot.botId || !bot.scopes) {
          log(`❌ Bot ${index} missing required fields`, 'red');
          allValid = false;
        }
      });
    }

    // Validate composeExtensions
    if (manifest.composeExtensions && Array.isArray(manifest.composeExtensions)) {
      log(`✅ Found ${manifest.composeExtensions.length} compose extension(s)`, 'green');
      manifest.composeExtensions.forEach((ext, index) => {
        if (!ext.botId || !ext.commands) {
          log(`❌ Compose extension ${index} missing required fields`, 'red');
          allValid = false;
        }
      });
    }

    // Validate permissions
    if (manifest.permissions && Array.isArray(manifest.permissions)) {
      log(`✅ Found ${manifest.permissions.length} permission(s)`, 'green');
    }

    // Validate validDomains
    if (manifest.validDomains && Array.isArray(manifest.validDomains)) {
      log(`✅ Found ${manifest.validDomains.length} valid domain(s)`, 'green');
    }

    // Validate webApplicationInfo
    if (manifest.webApplicationInfo) {
      if (!manifest.webApplicationInfo.id || !manifest.webApplicationInfo.resource) {
        log('❌ webApplicationInfo missing required fields', 'red');
        allValid = false;
      } else {
        log('✅ webApplicationInfo is valid', 'green');
      }
    }

    // Check for HTTPS URLs
    log('🔍 Checking URL security...', 'blue');
    const urlFields = ['contentUrl', 'websiteUrl', 'resource'];
    
    function checkUrls(obj, prefix = '') {
      Object.keys(obj).forEach(key => {
        const value = obj[key];
        if (typeof value === 'string' && (value.startsWith('http://') || value.startsWith('https://'))) {
          if (!value.startsWith('https://') && !value.includes('localhost')) {
            log(`⚠️  Non-HTTPS URL found: ${prefix}${key} = ${value}`, 'yellow');
          }
        } else if (typeof value === 'object' && value !== null) {
          checkUrls(value, `${prefix}${key}.`);
        }
      });
    }

    checkUrls(manifest);

    if (allValid) {
      log('🎉 Manifest validation passed!', 'green');
      log('✅ All required fields are present', 'green');
      log('✅ JSON syntax is valid', 'green');
      log('✅ Basic structure is correct', 'green');
    } else {
      log('❌ Manifest validation failed!', 'red');
      process.exit(1);
    }

  } catch (error) {
    if (error instanceof SyntaxError) {
      log(`❌ JSON syntax error: ${error.message}`, 'red');
    } else {
      log(`❌ Error validating manifest: ${error.message}`, 'red');
    }
    process.exit(1);
  }
}

// Run validation
validateManifest(); 