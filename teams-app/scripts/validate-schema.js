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

async function validateSchema() {
  log('🔍 Validating Teams App Manifest Schema...', 'blue');
  
  const manifestPath = path.join(__dirname, '..', 'src', 'manifest', 'manifest.json');
  
  if (!fs.existsSync(manifestPath)) {
    log('❌ Manifest file not found!', 'red');
    process.exit(1);
  }

  try {
    const manifestContent = fs.readFileSync(manifestPath, 'utf8');
    const manifest = JSON.parse(manifestContent);

    // Check if $schema is present and valid
    if (!manifest.$schema) {
      log('❌ Missing $schema field', 'red');
      process.exit(1);
    }

    log(`✅ Found schema: ${manifest.$schema}`, 'green');

    // Validate schema URL
    try {
      const schemaUrl = manifest.$schema;
      log(`🔍 Validating schema URL: ${schemaUrl}`, 'blue');
      
      const response = await fetch(schemaUrl, {
        method: 'HEAD',
        timeout: 10000,
        headers: {
          'User-Agent': 'Mozilla/5.0 (compatible; Teams-App-Validator/1.0)'
        }
      });

      if (response.ok) {
        log('✅ Schema URL is accessible', 'green');
      } else {
        log(`⚠️  Schema URL returned status: ${response.status}`, 'yellow');
      }
    } catch (error) {
      log(`⚠️  Could not validate schema URL: ${error.message}`, 'yellow');
    }

    // Validate manifest version
    const validVersions = ['1.0', '1.1', '1.2', '1.3', '1.4', '1.5', '1.6', '1.7', '1.8', '1.9', '1.10', '1.11', '1.12', '1.13', '1.14'];
    if (!manifest.manifestVersion || !validVersions.includes(manifest.manifestVersion)) {
      log(`❌ Invalid manifestVersion: ${manifest.manifestVersion}. Must be one of: ${validVersions.join(', ')}`, 'red');
      process.exit(1);
    } else {
      log(`✅ Valid manifestVersion: ${manifest.manifestVersion}`, 'green');
    }

    // Validate ID format (GUID)
    const guidRegex = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
    if (!manifest.id || !guidRegex.test(manifest.id)) {
      log('❌ Invalid ID format. Must be a valid GUID', 'red');
      process.exit(1);
    } else {
      log('✅ Valid ID format', 'green');
    }

    // Validate version format
    const versionRegex = /^\d+\.\d+\.\d+$/;
    if (!manifest.version || !versionRegex.test(manifest.version)) {
      log('❌ Invalid version format. Must be in format: x.y.z', 'red');
      process.exit(1);
    } else {
      log(`✅ Valid version format: ${manifest.version}`, 'green');
    }

    // Validate package name
    if (!manifest.packageName || !/^[a-z0-9.-]+$/.test(manifest.packageName)) {
      log('❌ Invalid packageName. Must contain only lowercase letters, numbers, dots, and hyphens', 'red');
      process.exit(1);
    } else {
      log(`✅ Valid packageName: ${manifest.packageName}`, 'green');
    }

    // Validate accent color
    const colorRegex = /^#[0-9a-f]{6}$/i;
    if (!manifest.accentColor || !colorRegex.test(manifest.accentColor)) {
      log('❌ Invalid accentColor. Must be a valid hex color (e.g., #667eea)', 'red');
      process.exit(1);
    } else {
      log(`✅ Valid accentColor: ${manifest.accentColor}`, 'green');
    }

    // Validate bot IDs if present
    if (manifest.bots && Array.isArray(manifest.bots)) {
      manifest.bots.forEach((bot, index) => {
        if (bot.botId && !guidRegex.test(bot.botId)) {
          log(`❌ Invalid botId in bot ${index}: ${bot.botId}`, 'red');
          process.exit(1);
        }
      });
      log('✅ All bot IDs are valid', 'green');
    }

    // Validate webApplicationInfo ID if present
    if (manifest.webApplicationInfo && manifest.webApplicationInfo.id) {
      if (!guidRegex.test(manifest.webApplicationInfo.id)) {
        log('❌ Invalid webApplicationInfo.id format', 'red');
        process.exit(1);
      } else {
        log('✅ Valid webApplicationInfo.id', 'green');
      }
    }

    log('🎉 Schema validation completed successfully!', 'green');
    log('✅ All schema requirements are met', 'green');

  } catch (error) {
    if (error instanceof SyntaxError) {
      log(`❌ JSON syntax error: ${error.message}`, 'red');
    } else {
      log(`❌ Error during schema validation: ${error.message}`, 'red');
    }
    process.exit(1);
  }
}

// Run validation
validateSchema(); 