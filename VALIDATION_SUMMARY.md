# Manifest Validation Setup Summary

This document provides an overview of the validation setup for both the Outlook Add-in and Teams App projects.

## Overview

Both projects now include comprehensive manifest validation scripts that check:
- **Syntax validation** (XML for Outlook, JSON for Teams)
- **Schema compliance** (Office Add-in schema, Teams app schema)
- **URL accessibility** (HTTPS compliance, reachability)
- **Required elements** (mandatory fields and structure)

## Outlook Add-in Validation

### Location
- **Project**: `outlook-addin/`
- **Manifest**: `manifest.xml`
- **Scripts**: `scripts/` directory

### Available Commands
```bash
# Complete validation (all checks)
npm run validate:all

# Individual validations
npm run validate:xml      # XML syntax validation
npm run validate:urls     # URL accessibility check
npm run validate          # Comprehensive manifest validation
```

### Key Features
- ✅ XML syntax validation using xmllint (with fallback)
- ✅ Required Office Add-in elements validation
- ✅ URL accessibility and HTTPS compliance
- ✅ Form settings and version overrides validation
- ✅ Color-coded output for easy reading

### Recent Fixes
- ❌ **Fixed**: Invalid `RequestedHeight` elements in `DesktopSettings` and `TabletSettings`
- ❌ **Fixed**: XML schema validation errors
- ✅ **Added**: Comprehensive validation scripts
- ✅ **Added**: URL accessibility checking

## Teams App Validation

### Location
- **Project**: `teams-app/`
- **Manifest**: `src/manifest/manifest.json`
- **Scripts**: `scripts/` directory

### Available Commands
```bash
# Complete validation (all checks)
npm run validate:all

# Individual validations
npm run validate:json     # JSON syntax validation
npm run validate:schema   # Schema compliance check
npm run validate:urls     # URL accessibility check
npm run validate          # Teams Toolkit validation
```

### Key Features
- ✅ JSON syntax and structure validation
- ✅ Teams app schema compliance
- ✅ GUID format validation for IDs
- ✅ Version and package name format validation
- ✅ URL accessibility and HTTPS compliance
- ✅ Integration with Microsoft Teams Toolkit

## Validation Scripts Details

### Common Features
Both validation systems include:
- **Color-coded output** (green ✅, red ❌, yellow ⚠️)
- **Detailed error reporting** with specific line numbers
- **Comprehensive checks** for all required elements
- **URL validation** with HTTPS compliance
- **Skip logic** for development URLs (localhost, ngrok)

### Dependencies Added
- **Outlook Add-in**: `xmllint`, `node-fetch`
- **Teams App**: `node-fetch`

## Testing Results

### Outlook Add-in
```bash
✅ XML syntax is valid (xmllint)
🎉 XML validation completed successfully!
```

### Teams App
```bash
✅ JSON syntax is valid
✅ All required fields are present
✅ Basic structure is correct
🎉 Manifest validation passed!
```

## Integration with Official Tools

### Outlook Add-in
```bash
# Official Office Add-in validation
npx office-addin-manifest validate -p manifest.xml
```

### Teams App
```bash
# Official Teams Toolkit validation
npm run validate  # Uses @microsoft/teams-toolkit
```

## Continuous Integration

Both projects can be integrated into CI/CD pipelines:

```yaml
# Example GitHub Actions
- name: Validate Outlook Add-in
  run: |
    cd outlook-addin
    npm install
    npm run validate:all

- name: Validate Teams App
  run: |
    cd teams-app
    npm install
    npm run validate:all
```

## Documentation

- **Outlook Add-in**: See `outlook-addin/VALIDATION.md`
- **Teams App**: See `teams-app/VALIDATION.md`

## Best Practices

1. **Run validation early** in development cycle
2. **Use CI/CD integration** for automated validation
3. **Check validation output** for all warnings and errors
4. **Update validation scripts** when new requirements are added
5. **Test with official tools** for additional validation

## Troubleshooting

### Common Issues
- **Script not found**: Ensure you're in the correct directory
- **Dependencies missing**: Run `npm install`
- **XML/JSON errors**: Check syntax and structure
- **URL failures**: Verify URLs are accessible and use HTTPS

### Getting Help
- Check the individual validation documentation files
- Review error messages for specific guidance
- Use official Microsoft validation tools as backup
- Check the validation script source code for detailed logic

## Next Steps

1. **Test validation** in your development environment
2. **Integrate into CI/CD** pipeline
3. **Customize validation rules** if needed for your specific requirements
4. **Update validation scripts** as Microsoft updates their schemas
5. **Add custom validation** for business-specific requirements 