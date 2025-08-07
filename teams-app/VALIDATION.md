# Teams App Manifest Validation

This document describes how to validate the Teams app manifest using the provided validation scripts.

## Available Validation Scripts

### 1. Complete Validation
```bash
npm run validate:all
```
Runs all validation checks in sequence:
- JSON syntax validation
- Schema validation
- URL accessibility validation
- Teams Toolkit validation

### 2. Individual Validation Scripts

#### JSON Syntax Validation
```bash
npm run validate:json
```
- Validates JSON syntax and structure
- Checks for required fields and proper formatting
- Validates nested objects and arrays
- Ensures proper data types

#### Schema Validation
```bash
npm run validate:schema
```
- Validates against Teams app manifest schema
- Checks manifest version compatibility
- Validates GUID formats for IDs
- Ensures proper version and package name formats
- Validates color codes and other format requirements

#### URL Validation
```bash
npm run validate:urls
```
- Checks accessibility of all URLs in the manifest
- Skips localhost and ngrok URLs (development URLs)
- Validates HTTPS compliance
- Provides detailed status for each URL

#### Teams Toolkit Validation
```bash
npm run validate
```
- Uses Microsoft Teams Toolkit for official validation
- Provides comprehensive schema validation
- Checks against current Teams app requirements
- Validates bot configurations and permissions

## Validation Checks

### Required Fields
- `$schema` - Schema reference URL
- `manifestVersion` - Manifest version (1.0-1.14)
- `version` - App version (x.y.z format)
- `id` - Unique identifier (GUID format)
- `packageName` - Package identifier (lowercase, dots, hyphens)
- `developer` - Developer information object
- `name` - App name object (short and full)
- `description` - App description object (short and full)
- `icons` - Icon object (outline and color)
- `accentColor` - Accent color (hex format)

### Developer Object
- `name` - Developer name
- `websiteUrl` - Developer website
- `privacyUrl` - Privacy policy URL
- `termsOfUseUrl` - Terms of use URL

### App Components
- `staticTabs` - Personal tabs configuration
- `bots` - Bot configuration and commands
- `composeExtensions` - Message extension configuration
- `permissions` - Required permissions array
- `validDomains` - Valid domains for the app
- `webApplicationInfo` - Web app information

### URL Security
- All production URLs must use HTTPS
- Localhost URLs are allowed for development
- Icon URLs must be accessible
- Developer URLs must be accessible

## Common Issues and Fixes

### JSON Schema Errors
- **Invalid GUID**: Ensure ID follows proper GUID format (8-4-4-4-12 hex digits)
- **Invalid version**: Use semantic versioning (x.y.z)
- **Invalid package name**: Use only lowercase letters, numbers, dots, and hyphens
- **Missing required fields**: Add all required fields listed above

### URL Issues
- **Non-HTTPS URLs**: Convert all production URLs to HTTPS
- **Inaccessible URLs**: Ensure all URLs are publicly accessible
- **Missing icons**: Verify icon files exist and are accessible
- **Invalid domain**: Add domains to validDomains array

### Structure Issues
- **Missing developer info**: Complete all developer object fields
- **Invalid bot configuration**: Ensure botId matches and scopes are correct
- **Invalid permissions**: Use only valid Teams app permissions
- **Missing webApplicationInfo**: Add for apps requiring web app integration

## Testing the Validation

1. **Install dependencies**:
   ```bash
   npm install
   ```

2. **Run validation**:
   ```bash
   npm run validate:all
   ```

3. **Check output**: Look for:
   - ✅ Green checkmarks for passed validations
   - ❌ Red X marks for failed validations
   - ⚠️ Yellow warnings for optional issues

## Integration with Teams Toolkit

The Teams Toolkit provides additional validation capabilities:

```bash
# Validate manifest
npm run validate

# Package app for deployment
npm run package

# Deploy to Teams
npm run deploy
```

## Continuous Integration

Add validation to your CI/CD pipeline:

```yaml
# Example GitHub Actions step
- name: Validate Teams App Manifest
  run: |
    cd teams-app
    npm install
    npm run validate:all
```

## Advanced Validation

### Custom Validation Rules
You can extend the validation scripts to add custom rules:

1. **Business Logic Validation**: Add checks for your specific requirements
2. **Security Validation**: Validate against security policies
3. **Performance Validation**: Check for performance-impacting configurations

### Schema Version Compatibility
- Check manifest version against Teams client versions
- Validate feature compatibility
- Ensure backward compatibility

## Troubleshooting

### Validation Script Not Found
- Ensure you're in the correct directory (`teams-app`)
- Run `npm install` to install dependencies
- Check that scripts directory exists

### JSON Parsing Errors
- Use `npm run validate:json` to identify specific JSON issues
- Check for missing commas, brackets, or quotes
- Validate JSON syntax with online tools

### Schema Validation Failures
- Check manifest version compatibility
- Verify all required fields are present
- Ensure proper data types and formats
- Validate against the Teams app schema

### URL Validation Failures
- Check network connectivity
- Verify URLs are publicly accessible
- Ensure HTTPS is used for production URLs
- Check if URLs require authentication

### Teams Toolkit Issues
- Update Teams Toolkit to latest version
- Check Node.js version compatibility
- Clear cache and reinstall: `npm cache clean --force && npm install`

### Dependencies Issues
- Clear `node_modules` and reinstall: `rm -rf node_modules && npm install`
- Check Node.js version compatibility
- Update dependencies if needed
- Check for conflicting package versions

## Best Practices

1. **Run validation early**: Validate manifests during development, not just before deployment
2. **Use CI/CD**: Automate validation in your build pipeline
3. **Version control**: Keep validation scripts in version control
4. **Documentation**: Document any custom validation rules
5. **Regular updates**: Keep validation scripts updated with new Teams app requirements 