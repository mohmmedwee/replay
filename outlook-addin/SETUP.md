# Quick Setup Guide - Outlook Add-in

## ✅ Installation Complete!

The Outlook add-in has been successfully set up and the development server is running.

## 🚀 Next Steps

### 1. Test the Add-in in Outlook

1. **Open Outlook** (desktop or web version)
2. **Load the Add-in**:
   - Go to **Get Add-ins** > **My Add-ins** > **Add Custom Add-in** > **Add from File**
   - Select the `manifest.xml` file from the `outlook-addin` directory
3. **Test the Add-in**:
   - Open any email
   - Look for the **AI Reply Generator** button in the ribbon
   - Click it to open the task pane
   - Try generating a reply with different tones

### 2. Development Workflow

```bash
# Start development server
npm start

# Build for production
npm run build

# Stop the server (Ctrl+C)
```

### 3. Troubleshooting

#### If the add-in doesn't load:
- Make sure the development server is running (`npm start`)
- Check that you're using `http://localhost:3000` (not https)
- Try refreshing Outlook or restarting it

#### If you see errors:
- Check the browser console (F12) for error messages
- Ensure all dependencies are installed (`npm install`)
- Verify the manifest.xml file is in the correct location

#### If the API doesn't work:
- Check your internet connection
- Verify the Dify API key is correct in `src/utils/apiService.js`
- Check the browser console for API error messages

### 4. Customization

#### Change API Key:
Edit `src/utils/apiService.js` and update the `API_KEY` constant.

#### Modify UI:
- Edit `src/taskpane/taskpane.html` for structure
- Edit `src/taskpane/taskpane.css` for styling
- Edit `src/taskpane/taskpane.js` for functionality

#### Add Icons:
Replace the placeholder files in `assets/` with actual PNG icons:
- `icon-16.png` (16x16 pixels)
- `icon-32.png` (32x32 pixels)
- `icon-64.png` (64x64 pixels)
- `icon-80.png` (80x80 pixels)

### 5. Production Deployment

When ready for production:

1. **Build the add-in**:
   ```bash
   npm run build
   ```

2. **Deploy to a web server** with HTTPS

3. **Update URLs** in `manifest.xml` to point to your production server

4. **Package the add-in** for distribution

## 🎯 Features Available

- ✅ **Email Context Extraction**: Automatically reads email content
- ✅ **AI Reply Generation**: 4 tone options (Professional, Friendly, Short, Funny)
- ✅ **One-Click Insertion**: Insert replies directly into emails
- ✅ **Email Summarization**: Summarize long emails
- ✅ **Modern UI**: Clean, responsive interface
- ✅ **Error Handling**: Proper error messages and retry logic

## 📞 Support

If you encounter any issues:
1. Check the troubleshooting section above
2. Review the browser console for error messages
3. Ensure all dependencies are properly installed
4. Verify the development server is running

---

**Happy coding! 🚀** 