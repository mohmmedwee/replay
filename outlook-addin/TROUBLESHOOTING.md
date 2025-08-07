# Troubleshooting Outlook Add-in Installation

## 🚨 "Installation failed" Error Solutions

### **Solution 1: Try the Simplified Manifest**
1. Use `manifest-simple.xml` instead of `manifest.xml`
2. This version has fewer complex elements that might cause issues

### **Solution 2: Check Server Status**
```bash
# Verify server is running
curl http://localhost:3000

# Check if files are accessible
curl http://localhost:3000/taskpane/taskpane.html
curl http://localhost:3000/assets/icon-32.png
```

### **Solution 3: Clear Outlook Cache**
1. Close Outlook completely
2. Clear Office cache:
   - **Windows**: Delete `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\`
   - **Mac**: Delete `~/Library/Containers/com.microsoft.Outlook/Data/Library/Caches/`
3. Restart Outlook

### **Solution 4: Try Different Installation Methods**

#### **Method A: Outlook Desktop**
1. File → Get Add-ins → My Add-ins → Add from File
2. Select `manifest-simple.xml`

#### **Method B: Outlook Web**
1. Settings → View all Outlook settings → Mail → Customize actions → Add-ins
2. Add from File → Select `manifest-simple.xml`

#### **Method C: Developer Mode (Recommended)**
1. **Enable Developer Mode in Outlook Desktop:**
   - File → Options → Trust Center → Trust Center Settings
   - Click "Add-ins" → Check "Show Add-in user interface errors"
   - Click "Trusted Add-in Catalogs" → Check "Show in Menu"

2. **Use Sideloading:**
   - File → Get Add-ins → My Add-ins → Add from File
   - Select the manifest file

### **Solution 5: Check Network Access**
1. Ensure Outlook can access `http://localhost:3000`
2. Try accessing the URL in your browser
3. Check if any firewall is blocking the connection

### **Solution 6: Alternative Testing Method**
If installation still fails, you can test the add-in directly:

1. **Open the add-in in browser:**
   ```
   http://localhost:3000/taskpane/taskpane.html
   ```

2. **Test the UI and functionality manually**

### **Solution 7: Use HTTPS (Advanced)**
If HTTP doesn't work, try HTTPS:

1. **Generate SSL certificate:**
   ```bash
   # Create self-signed certificate
   openssl req -x509 -newkey rsa:2048 -keyout key.pem -out cert.pem -days 365 -nodes
   ```

2. **Update webpack.config.js:**
   ```javascript
   devServer: {
     https: {
       key: fs.readFileSync('./key.pem'),
       cert: fs.readFileSync('./cert.pem')
     }
   }
   ```

3. **Update manifest URLs to use HTTPS**

### **Solution 8: Check Manifest Validation**
1. Use the [Office Add-in Validator](https://validationgateway.officeppe.com/)
2. Upload your manifest file
3. Fix any validation errors

## 🔍 Common Error Messages

| Error | Solution |
|-------|----------|
| "Installation failed" | Try simplified manifest, clear cache |
| "Cannot load add-in" | Check server is running, verify URLs |
| "Security warning" | Accept/trust the add-in |
| "Network error" | Check localhost:3000 is accessible |

## 📋 Pre-Installation Checklist

- [ ] Development server running (`npm start`)
- [ ] All files accessible via HTTP
- [ ] Outlook restarted after cache clear
- [ ] Developer mode enabled
- [ ] Manifest file is valid XML
- [ ] No firewall blocking localhost:3000

## 🆘 Still Having Issues?

1. **Check Outlook version compatibility**
2. **Try on a different machine**
3. **Use Outlook Web instead of desktop**
4. **Contact Microsoft support for add-in issues**

## 📞 Quick Test Commands

```bash
# Test server
curl http://localhost:3000

# Test manifest
curl http://localhost:3000/manifest.xml

# Test taskpane
curl http://localhost:3000/taskpane/taskpane.html

# Test assets
curl http://localhost:3000/assets/icon-32.png
``` 