# AI Reply Generator - Microsoft Outlook Add-in

A powerful AI-powered email reply generator for Microsoft Outlook that helps you create professional, friendly, and contextually appropriate email responses.

## 🚀 Features

### ✨ Core Functionality
- **AI-Powered Reply Generation** using Dify API
- **Multiple Tone Options**: Professional, Friendly, Short, and Funny
- **Email Context Extraction** from Outlook messages
- **One-Click Insertion** directly into email compose area
- **Message Summarization** for long emails
- **Cross-Platform Support** (Windows, Mac, Web)

### 🌍 Advanced AI Capabilities
- **Multi-language Support**: Arabic, Spanish, French, German, English
- **Context Memory**: Remembers conversation history for better replies
- **Smart Templates**: Industry-specific templates (Sales, Support, HR, Marketing, Legal)
- **Sentiment Analysis**: Detects email tone and suggests appropriate responses
- **Custom AI Models**: Adapts to user's communication style over time

### 🎨 Advanced Interface
- **Dark Mode Support** with theme persistence
- **Keyboard Shortcuts** for power users
- **Voice Commands** using speech recognition
- **Drag & Drop** file upload functionality
- **Real-time Status Indicators** with visual feedback
- **Responsive Design** for all screen sizes

### 🔧 Technical Features
- **Office.js Integration** for seamless Outlook experience
- **Error Handling** with user-friendly messages
- **Loading States** with progress indicators
- **Accessibility Support** for screen readers
- **Modern UI** with Font Awesome icons

## 📋 Requirements

- **Microsoft Outlook** (Desktop or Web)
- **Modern Web Browser** with JavaScript enabled
- **Internet Connection** for AI API calls
- **Microphone** (optional, for voice commands)

## 🛠 Installation

### For Development
1. **Clone the repository**
   ```bash
   git clone https://github.com/mohmmedwee/replay.git
   cd replay/outlook-addin
   ```

2. **Install dependencies**
   ```bash
   npm install
   ```

3. **Start development server**
   ```bash
   npm run dev
   ```

4. **Set up ngrok for external access**
   ```bash
   ngrok http 3000
   ```

5. **Update manifest.xml** with your ngrok URL

### For Production
1. **Build the add-in**
   ```bash
   npm run build
   ```

2. **Deploy to hosting service**
   - Upload `dist/` contents to your hosting service
   - Update manifest URLs to production URLs

3. **Install in Outlook**
   - Open Outlook
   - Go to **Get Add-ins** → **My Add-ins** → **Add a Custom Add-in** → **Add from File**
   - Upload the `manifest.xml` file

## 🎯 Usage Guide

### Basic Usage
1. **Open an email** in Outlook
2. **Click the AI Reply Generator** button in the ribbon
3. **Select your preferred tone** (Professional, Friendly, Short, Funny)
4. **Click "Generate Reply"** to create an AI-powered response
5. **Click "Insert Reply"** to add it to your email

### Advanced Features

#### 🎨 Dark Mode
- **Toggle Theme**: Click the moon/sun icon in the header
- **Auto-save**: Your preference is saved automatically
- **System Preference**: Respects your system's dark mode setting

#### 🌍 Multi-language Support
- **Language Selection**: Choose from 5 languages (English, Arabic, Spanish, French, German)
- **Voice Commands**: Say "Arabic", "Spanish", "French", "German", or "English"
- **Auto-detection**: Automatically detects email language
- **Localized Responses**: Generates replies in the selected language

#### 🧠 Smart Templates
- **Industry Templates**: Sales, Support, HR, Marketing, Legal, General
- **Voice Commands**: Say "sales template", "support template", "HR template"
- **Context-Aware**: Templates adapt to email content and sentiment
- **Professional Standards**: Each template follows industry best practices

#### 📊 Sentiment Analysis
- **Automatic Detection**: Analyzes email tone (positive, negative, neutral)
- **Adaptive Responses**: Adjusts reply tone based on original email sentiment
- **Empathy Focus**: Provides empathetic responses to negative emails
- **Tone Matching**: Maintains positive tone for positive emails

#### 🧠 Context Memory
- **Conversation History**: Remembers previous email interactions
- **Style Learning**: Adapts to your communication style over time
- **Consistency**: Maintains consistent tone across conversations
- **Smart Context**: Uses relevant conversation history for better replies

#### ⌨️ Keyboard Shortcuts
- **Ctrl + G**: Generate Reply
- **Ctrl + R**: Regenerate Reply
- **Ctrl + I**: Insert Reply
- **Ctrl + V**: Voice Commands

#### 🎤 Voice Commands
- **Click the microphone** to start recording
- **Language Commands**: "Arabic", "Spanish", "French", "German", "English"
- **Template Commands**: "sales template", "support template", "HR template"
- **Action Commands**: "generate reply", "insert reply", "summarize email"
- **Tone Commands**: "professional", "friendly", "short", "funny"

#### 📁 Drag & Drop
- **Drag files** to the upload area
- **Supported formats**: .txt, .html, .eml
- **Click to browse** if you prefer file selection

#### 📊 Status Indicators
- **Ready**: Green circle - Add-in is ready
- **Loading**: Yellow spinner - Processing request
- **Error**: Red triangle - Something went wrong
- **Success**: Green checkmark - Operation completed

## 🔧 Configuration

### API Settings
The add-in uses the Dify API for AI responses:
- **Endpoint**: `https://agent-api.arabic.ai/v1/chat-messages`
- **API Key**: `app-NWp9XQRsMvgU5HnRpwdCEISg`

### Customization
You can customize the add-in by modifying:
- **CSS Variables** in `taskpane.css` for theme colors
- **Prompt Templates** in `taskpane.js` for different tones
- **Keyboard Shortcuts** in the event listeners
- **Voice Commands** in the `handleVoiceCommand` method

## 📝 Available Scripts

```bash
npm run dev          # Start development server
npm run build        # Build for production
npm run validate     # Validate manifest
npm run validate:xml # Validate XML syntax
npm run validate:urls # Validate URLs
npm run validate:all # Run all validations
```

## 🧪 Testing

### Development Testing
1. **Start the dev server**: `npm run dev`
2. **Open ngrok**: `ngrok http 3000`
3. **Update manifest** with ngrok URL
4. **Install in Outlook** and test all features

### Feature Testing Checklist
- [ ] **Email Context Loading**: Sender, subject, date display
- [ ] **Tone Selection**: All four tones work correctly
- [ ] **Reply Generation**: AI responses are appropriate
- [ ] **Reply Insertion**: Text appears in email body
- [ ] **Dark Mode**: Theme switching works
- [ ] **Keyboard Shortcuts**: All shortcuts function
- [ ] **Voice Commands**: Speech recognition works
- [ ] **Drag & Drop**: File upload functionality
- [ ] **Status Indicators**: Visual feedback works
- [ ] **Error Handling**: Graceful error messages

## 🐛 Troubleshooting

### Common Issues

#### Add-in Not Loading
- **Check HTTPS**: Ensure all URLs use HTTPS
- **Verify ngrok**: Make sure ngrok is running and accessible
- **Check manifest**: Validate the manifest.xml file
- **Clear cache**: Clear browser cache and restart Outlook

#### Voice Commands Not Working
- **Check microphone**: Ensure microphone is enabled
- **Browser support**: Voice recognition requires modern browser
- **HTTPS required**: Voice API requires secure connection
- **Permissions**: Allow microphone access when prompted

#### API Errors
- **Check internet**: Ensure stable internet connection
- **API limits**: Check if you've hit rate limits
- **API key**: Verify the API key is correct
- **Request format**: Check API request structure

#### Dark Mode Issues
- **Browser support**: Some older browsers may not support CSS variables
- **Cache**: Clear browser cache and reload
- **LocalStorage**: Check if localStorage is enabled

### Debug Mode
Enable debug mode by opening browser developer tools (F12) and checking the console for detailed logs.

## 📚 API Reference

### Dify API Integration
```javascript
const response = await fetch('https://agent-api.arabic.ai/v1/chat-messages', {
    method: 'POST',
    headers: {
        'Authorization': `Bearer ${API_KEY}`,
        'Content-Type': 'application/json'
    },
    body: JSON.stringify({
        inputs: {},
        query: prompt,
        response_mode: "blocking",
        user: "user"
    })
});
```

### Office.js Methods
```javascript
// Get email body
Office.context.mailbox.item.body.getAsync(Office.CoercionType.Text, callback);

// Insert text into email
Office.context.document.setSelectedDataAsync(text, options, callback);
```

## 🤝 Contributing

1. **Fork the repository**
2. **Create a feature branch**: `git checkout -b feature/amazing-feature`
3. **Make your changes** and test thoroughly
4. **Commit your changes**: `git commit -m 'Add amazing feature'`
5. **Push to the branch**: `git push origin feature/amazing-feature`
6. **Open a Pull Request**

### Development Guidelines
- Follow the existing code style and structure
- Add comprehensive error handling
- Include proper documentation for new features
- Test on multiple platforms and browsers
- Ensure accessibility compliance

## 📄 License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## 🆘 Support

For support and questions:
- **Check the troubleshooting section** above
- **Review the validation documentation**
- **Open an issue** on GitHub
- **Contact the development team**

## 🔄 Version History

### v1.1.0 - Advanced Interface
- ✨ Dark mode support with theme persistence
- ⌨️ Keyboard shortcuts for power users
- 🎤 Voice commands with speech recognition
- 📁 Drag & drop file upload
- 📊 Real-time status indicators
- 🎨 Modern UI with Font Awesome icons

### v1.0.0 - Initial Release
- 🤖 AI-powered reply generation
- 🎨 Multiple tone options
- 📧 Email context extraction
- 🔄 One-click reply insertion
- 📝 Message summarization
- 🌐 Cross-platform support

---

**Happy emailing! 🚀** 