# AI Reply Generator - Microsoft Office Add-ins

This repository contains two AI-powered applications for Microsoft Office:

1. **Microsoft Outlook Add-in** - AI-powered email reply generation
2. **Microsoft Teams App** - AI-powered message reply suggestions

## 🚀 Features

### Outlook Add-in
- **Email Context Extraction** - Automatically extracts email content, subject, sender, and conversation history
- **AI Reply Generation** - Integrates with Dify API for intelligent reply suggestions
- **Multiple Tone Options** - Professional, Friendly, Short, and Funny reply styles
- **One-Click Insertion** - Inserts generated replies directly into the email compose area
- **Message Summarization** - Summarizes long emails into key points
- **Cross-Platform Support** - Works on Windows, Mac, and Web versions of Outlook

### Teams App
- **Message Context Extraction** - Extracts recent conversation messages and context
- **AI Reply Generation** - Integrates with Dify API for intelligent reply suggestions
- **Multiple Reply Tones** - Professional, Friendly, Short, and Funny options
- **Message Extensions** - Provides reply suggestions as message extensions
- **Personal Tab** - Custom tab with advanced reply generation features
- **Adaptive Cards** - Displays generated replies in rich card format

## 🛠 Technology Stack

- **Frontend**: HTML5, CSS3, JavaScript (ES6+)
- **Build Tool**: Webpack 5
- **API Integration**: Dify API (https://agent-api.arabic.ai/v1/chat-messages)
- **Office Integration**: Office.js API, Microsoft Teams SDK
- **Development**: ngrok for tunneling

## 📁 Project Structure

```
replay_for_me_plugin/
├── outlook-addin/           # Microsoft Outlook Add-in
│   ├── manifest.xml         # Outlook add-in manifest
│   ├── package.json         # Dependencies and scripts
│   ├── webpack.config.js    # Webpack configuration
│   ├── src/
│   │   ├── taskpane/        # Task pane UI
│   │   │   ├── taskpane.html
│   │   │   ├── taskpane.js
│   │   │   └── taskpane.css
│   │   └── utils/           # Utility functions
│   │       ├── apiService.js
│   │       └── promptTemplates.js
│   ├── assets/              # Icons and images
│   ├── scripts/             # Validation scripts
│   └── dist/                # Build output
├── teams-app/               # Microsoft Teams App
│   ├── src/
│   │   ├── manifest/        # Teams app manifest
│   │   ├── bot/             # Bot framework
│   │   ├── tabs/            # Teams tabs
│   │   └── utils/           # Utility functions
│   ├── package.json
│   └── webpack.config.js
└── README.md
```

## 🚀 Quick Start

### Prerequisites
- Node.js (v14 or higher)
- npm or yarn
- ngrok (for development)

### Installation

1. **Clone the repository**
   ```bash
   git clone <repository-url>
   cd replay_for_me_plugin
   ```

2. **Install dependencies**
   ```bash
   # Install Outlook Add-in dependencies
   cd outlook-addin
   npm install
   
   # Install Teams App dependencies
   cd ../teams-app
   npm install
   ```

3. **Start development servers**
   ```bash
   # Start Outlook Add-in dev server
   cd outlook-addin
   npm run dev
   
   # Start Teams App dev server (in another terminal)
   cd teams-app
   npm run dev
   ```

4. **Set up ngrok for external access**
   ```bash
   ngrok http 3000
   ```

## 📋 Development

### Outlook Add-in Development

1. **Start the development server**
   ```bash
   cd outlook-addin
   npm run dev
   ```

2. **Update ngrok URL in manifest.xml**
   - Replace the ngrok URL in `manifest.xml` with your current ngrok URL
   - Update all URLs: taskpane, icons, support, function

3. **Validate the manifest**
   ```bash
   npm run validate:all
   ```

4. **Test in Outlook**
   - Open Outlook
   - Go to Get Add-ins → My Add-ins → Add a Custom Add-in → Add from File
   - Upload the `manifest.xml` file

### Teams App Development

1. **Start the development server**
   ```bash
   cd teams-app
   npm run dev
   ```

2. **Configure Teams app**
   - Update manifest URLs
   - Configure bot endpoints
   - Set up message extensions

## 🔧 Configuration

### API Configuration
Both applications use the Dify API:
- **Endpoint**: `https://agent-api.arabic.ai/v1/chat-messages`
- **API Key**: `app-NWp9XQRsMvgU5HnRpwdCEISg`

### Development URLs
- **Outlook Add-in**: `https://your-ngrok-url.ngrok-free.app`
- **Teams App**: `https://your-ngrok-url.ngrok-free.app`

## 📝 Available Scripts

### Outlook Add-in
```bash
npm run dev          # Start development server
npm run build        # Build for production
npm run validate     # Validate manifest
npm run validate:xml # Validate XML syntax
npm run validate:urls # Validate URLs
npm run validate:all # Run all validations
```

### Teams App
```bash
npm run dev          # Start development server
npm run build        # Build for production
npm run validate     # Validate manifest
```

## 🧪 Testing

### Outlook Add-in Testing
1. **Web Interface Test**
   - Visit: `https://your-ngrok-url.ngrok-free.app/taskpane/taskpane.html`
   - Should show interface with "Outlook Add-in Required" message

2. **Outlook Integration Test**
   - Install add-in in Outlook
   - Open an email
   - Click the add-in button
   - Test AI reply generation

### Teams App Testing
1. **Personal Tab Test**
   - Access the personal tab in Teams
   - Test reply generation features

2. **Message Extension Test**
   - Use `@YourApp` in Teams chats
   - Test adaptive card responses

## 🚀 Deployment

### Production Deployment
1. **Build the applications**
   ```bash
   cd outlook-addin && npm run build
   cd ../teams-app && npm run build
   ```

2. **Deploy to hosting service**
   - Upload `dist/` contents to your hosting service
   - Update manifest URLs to production URLs

3. **Update manifests**
   - Replace ngrok URLs with production URLs
   - Validate manifests

## 📚 Documentation

- [Outlook Add-in Documentation](outlook-addin/README.md)
- [Teams App Documentation](teams-app/README.md)
- [Validation Guide](VALIDATION_SUMMARY.md)

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Test thoroughly
5. Submit a pull request

## 📄 License

This project is licensed under the MIT License - see the LICENSE file for details.

## 🆘 Support

For support and questions:
- Check the validation documentation
- Review the troubleshooting guides
- Open an issue on GitHub

## 🔄 Version History

- **v1.0.0** - Initial release with Outlook Add-in and Teams App
  - AI-powered reply generation
  - Multiple tone options
  - Cross-platform support
  - Comprehensive validation 