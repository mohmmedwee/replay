# Quick Start Guide - Outlook AI Reply Generator

## ✅ Current Status
The development server is now running successfully on `http://localhost:3000`

## 🚀 Next Steps

### 1. Load the Add-in in Outlook
1. Open Microsoft Outlook (desktop or web)
2. Go to **Get Add-ins** or **Office Add-ins**
3. Choose **My Add-ins** or **Custom Add-ins**
4. Click **Add from File** or **Upload My Add-in**
5. Select the `manifest.xml` file from this directory

### 2. Test the Add-in
1. Open any email in Outlook
2. Look for the add-in in the ribbon or task pane
3. Click to open the AI Reply Generator
4. The add-in should automatically load the current email data

### 3. Generate AI Replies
1. Select your preferred tone (Professional, Friendly, Short, Funny)
2. Click **Generate AI Reply**
3. Review the generated reply
4. Click **Insert Reply** to add it to your email

## 🔧 Development Commands

```bash
# Start development server
npm start

# Build for production
npm run build

# Stop the server
Ctrl+C
```

## 📁 File Structure
```
outlook-addin/
├── manifest.xml          # Add-in manifest
├── src/
│   ├── taskpane/
│   │   ├── taskpane.html # Main UI
│   │   ├── taskpane.js   # Main logic
│   │   └── taskpane.css  # Styles
│   └── utils/            # Utility functions
├── dist/                 # Built files
└── assets/              # Icons
```

## 🌐 Server Information
- **URL**: http://localhost:3000
- **Status**: ✅ Running
- **Manifest**: http://localhost:3000/manifest.xml

## 🐛 Troubleshooting

If you encounter issues:

1. **Server not starting**: Check if port 3000 is available
2. **Add-in not loading**: Verify the manifest.xml URLs point to localhost:3000
3. **API errors**: Check the Dify API key in taskpane.js
4. **Office.js errors**: Ensure you're testing in Outlook environment

## 📝 Notes
- The add-in uses vanilla JavaScript (no ES6 modules) for compatibility
- API calls are made to Dify AI service
- All dependencies are minimal to avoid conflicts
- The server runs on HTTP (not HTTPS) for local development 