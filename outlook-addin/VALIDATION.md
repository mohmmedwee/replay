# Outlook Add-in Manifest Validation

This document describes how to validate the Outlook add-in manifest using the provided validation scripts.

## ✅ Recent Fixes Applied

The following issues have been resolved in the current manifest:

- ✅ **Fixed XML Schema Errors**: Removed invalid `RequestedHeight` elements from `DesktopSettings` and `TabletSettings`
- ✅ **Fixed Icon Size Issues**: Updated icon references to use correct sizes (64x64 for IconUrl, 128x128 for HighResolutionIconUrl)
- ✅ **Generated Proper Icons**: Created SVG icons in all required sizes (16x16, 32x32, 64x64, 80x80, 128x128)
- ✅ **Fixed URL Accessibility**: Using ngrok URLs for development (accessible via tunnel)
- ✅ **Added Support Page**: Created `support.html` for the support URL
- ✅ **Updated Webpack Config**: Added support page and SVG assets to webpack build process
- ✅ **Created Production Template**: Added `manifest-production.xml` for production deployment

## Available Validation Scripts

### 1. Complete Validation
```bash
npm run validate:all
```
Runs all validation checks in sequence:
- XML syntax validation
- URL accessibility validation
- Comprehensive manifest validation

### 2. Individual Validation Scripts

#### XML Syntax Validation
```bash
npm run validate:xml
```
- Validates XML syntax using xmllint (if available) or basic XML checks
- Checks for proper XML declaration, root elements, and closing tags
- Ensures no invalid characters in tag names

#### URL Validation
```bash
npm run validate:urls
```
- Checks accessibility of all URLs in the manifest
- Skips localhost and ngrok URLs (development URLs)
- Validates HTTPS compliance
- Provides detailed status for each URL

#### Comprehensive Manifest Validation
```bash
npm run validate
```
- Validates all required elements and structure
- Checks for proper Office Add-in schema compliance
- Validates form settings, hosts, and requirements
- Ensures proper version overrides structure

## Validation Checks

### Required Elements
- `Id` - Unique identifier (GUID format)
- `Version` - Add-in version
- `ProviderName` - Developer/provider name
- `DefaultLocale` - Default language
- `DisplayName` - Add-in display name
- `Description` - Add-in description
- `IconUrl` - Icon URL
- `HighResolutionIconUrl` - High-resolution icon URL

### Structure Validation
- `Hosts` - Must contain at least one host (Mailbox)
- `Requirements` - Must specify minimum API requirements
- `FormSettings` - Must define read and edit forms with `RequestedHeight`
- `VersionOverrides` - Optional but recommended for modern features

### URL Security
- All production URLs must use HTTPS
- Localhost URLs are allowed for development
- Icon URLs must be accessible
- Support URL must be accessible

## Development vs Production

### Development Manifest (`manifest.xml`)
- Uses `https://[your-ngrok-url].ngrok-free.app` for all URLs
- Includes `RequestedHeight` elements for proper schema compliance
- Includes support page at `https://[your-ngrok-url].ngrok-free.app/support`
- Requires ngrok tunnel to be running for accessibility

### Production Manifest (`manifest-production.xml`)
- Uses `https://your-domain.com` for all URLs
- Replace `your-domain.com` with your actual domain
- All URLs must be publicly accessible
- Must use HTTPS for all URLs

## Common Issues and Fixes

### XML Schema Errors
- ✅ **Fixed**: Removed invalid `RequestedHeight` elements from `DesktopSettings` and `TabletSettings`
- **Missing closing tags**: Ensure all XML elements are properly closed
- **Invalid characters**: Check for special characters in tag names or attributes

### Icon Issues
- ✅ **Fixed**: Updated icon references to use correct sizes
- ✅ **Fixed**: Generated proper SVG icons in all required sizes
- **Icon dimensions**: IconUrl should be 64x64, HighResolutionIconUrl should be 128x128
- **Missing icons**: Ensure all referenced icon files exist and are accessible

### URL Issues
- ✅ **Fixed**: All URLs now use ngrok for development (accessible via tunnel)
- **Non-HTTPS URLs**: Convert all production URLs to HTTPS
- **Inaccessible URLs**: Ensure all URLs are publicly accessible
- **Missing icons**: Verify icon files exist and are accessible
- **Ngrok tunnel**: Ensure ngrok is running and accessible

### Structure Issues
- **Missing required elements**: Add all required elements listed above
- **Invalid GUID**: Ensure ID follows proper GUID format
- **Invalid version**: Use semantic versioning (x.y.z)

## Testing the Validation

1. **Install dependencies**:
   ```bash
   npm install
   ```

2. **Start ngrok tunnel** (if not already running):
   ```bash
   ngrok http 3000
   ```

3. **Start development server**:
   ```bash
   npm run dev
   ```

4. **Run validation**:
   ```bash
   npm run validate:all
   ```

5. **Check output**: Look for:
   - ✅ Green checkmarks for passed validations
   - ❌ Red X marks for failed validations
   - ⚠️ Yellow warnings for optional issues

## Integration with Office Add-in Validation Tool

You can also use the official Office Add-in validation tool:

```bash
npx office-addin-manifest validate -p manifest.xml
```

This provides additional validation beyond our custom scripts.

## Continuous Integration

Add validation to your CI/CD pipeline:

```yaml
# Example GitHub Actions step
- name: Validate Outlook Add-in Manifest
  run: |
    cd outlook-addin
    npm install
    npm run validate:all
```

## Deployment Checklist

Before deploying to production:

1. ✅ **Run validation**: `npm run validate:all`
2. ✅ **Update URLs**: Replace localhost URLs with production domain
3. ✅ **Test locally**: Ensure add-in works with localhost URLs
4. ✅ **Deploy assets**: Upload all files to your web server
5. ✅ **Test production**: Verify add-in works with production URLs
6. ✅ **Submit for review**: Use production manifest for Microsoft review

## Troubleshooting

### Validation Script Not Found
- Ensure you're in the correct directory (`outlook-addin`)
- Run `npm install` to install dependencies
- Check that scripts directory exists

### XML Parsing Errors
- Use `npm run validate:xml` to identify specific XML issues
- Check for malformed XML tags or attributes
- Validate against the Office Add-in schema

### URL Validation Failures
- Check network connectivity
- Verify URLs are publicly accessible
- Ensure HTTPS is used for production URLs
- Check if URLs require authentication

### Dependencies Issues
- Clear `node_modules` and reinstall: `rm -rf node_modules && npm install`
- Check Node.js version compatibility
- Update dependencies if needed

### Development Server Issues
- Ensure port 3000 is available
- Check that webpack dev server is running
- Verify all assets are being served correctly
- Check browser console for any JavaScript errors
- **Ngrok Issues**: Ensure ngrok tunnel is running and accessible
- **URL Updates**: Update manifest URLs if ngrok URL changes 