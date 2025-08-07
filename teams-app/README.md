# AI Reply Generator - Microsoft Teams App

An intelligent Microsoft Teams app that generates AI-powered message replies using the Dify API. The app provides multiple tone options, conversation summarization, and advanced features through a personal tab.

## Features

### Core Features
- **Message Context Extraction**: Automatically extracts conversation context and recent messages
- **AI Reply Generation**: Integrates with Dify API for intelligent reply suggestions
- **Multiple Reply Tones**: Professional, Friendly, Short, and Funny options
- **Message Extensions**: Provide reply suggestions as message extensions
- **Personal Tab**: Advanced interface with conversation history and bulk reply generation
- **Adaptive Cards**: Rich card format for displaying generated replies
- **Bot Commands**: Slash commands for quick access to features

### User Interface
- **Modern Design**: Clean, responsive interface that matches Teams design language
- **Tone Selector**: Easy-to-use radio buttons for selecting reply tone
- **Loading States**: Visual feedback during API calls
- **Error Handling**: Clear error messages and retry functionality
- **Conversation History**: Save and reuse previous conversations
- **Bulk Reply Generation**: Generate multiple replies at once
- **Reply Templates**: Pre-built templates for common scenarios

## Prerequisites

- Node.js (version 14 or higher)
- npm or yarn
- Microsoft Teams (desktop or web)
- Valid Dify API key
- Teams Developer Account (for testing)

## Installation

1. **Clone the repository**
   ```bash
   git clone <repository-url>
   cd teams-app
   ```

2. **Install dependencies**
   ```bash
   npm install
   ```

3. **Configure API Key**
   The app is pre-configured with the Dify API key. If you need to change it, update the `API_KEY` constant in `src/utils/apiService.js`.

4. **Build the app**
   ```bash
   npm run build
   ```

## Development

### Start Development Server
```bash
npm start
```

This will start a development server at `https://localhost:3000` with HTTPS enabled.

### Build for Production
```bash
npm run build
```

### Validate Manifest
```bash
npm run validate
```

### Package App
```bash
npm run package
```

### Deploy to Azure
```bash
npm run deploy
```

## Deployment

### For Testing
1. Build the app: `npm run build`
2. Start the development server: `npm start`
3. Use Teams Toolkit or manually upload the manifest to Teams
4. Test the app in Teams desktop or web

### For Production
1. Deploy the built files to Azure or another cloud platform
2. Update the URLs in `src/manifest/manifest.json` to point to your production server
3. Package the app: `npm run package`
4. Submit to Teams App Store or distribute to your organization

## Usage

### Bot Commands
- `/generate-reply` - Generate an AI-powered reply
- `/summarize` - Summarize the current conversation
- `/help` - Show help information

### Message Extensions
1. Type `@AI Reply Generator` in any Teams chat
2. Select "Generate Reply" or "Summarize"
3. Choose your preferred tone
4. Get your AI-generated response

### Personal Tab
1. Open the AI Reply Generator personal tab
2. Enter a message or context
3. Select your preferred tone
4. Click "Generate Reply"
5. Copy or send the generated reply

### Advanced Features
- **Bulk Reply Generation**: Enter multiple messages and generate replies for all
- **Reply Templates**: Use pre-built templates for common scenarios
- **Conversation History**: View and reuse previous conversations
- **Settings**: Customize default tone and app behavior

## API Integration

The app integrates with the Dify API using the following endpoint:
- **URL**: `https://agent-api.arabic.ai/v1/chat-messages`
- **Method**: POST
- **Authentication**: Bearer token

### Prompt Templates
The app uses different prompt templates for each tone:
- **Professional**: Formal, business-appropriate responses
- **Friendly**: Warm, approachable responses
- **Short**: Concise, to-the-point responses
- **Funny**: Light-hearted, workplace-appropriate responses

## File Structure

```
teams-app/
├── src/
│   ├── bot/
│   │   └── bot.js                    # Bot framework implementation
│   ├── tabs/
│   │   └── personalTab/
│   │       ├── index.html            # Personal tab HTML
│   │       ├── index.js              # Personal tab JavaScript
│   │       └── styles.css            # Personal tab styles
│   ├── utils/
│   │   ├── apiService.js             # API integration
│   │   └── promptTemplates.js        # Prompt templates
│   └── manifest/
│       └── manifest.json             # Teams app manifest
├── package.json                      # Dependencies and scripts
├── webpack.config.js                 # Webpack configuration
└── dist/                             # Built files (generated)
```

## Bot Framework Integration

The app uses the Microsoft Bot Framework to handle:
- Message activities
- Compose extensions
- Adaptive cards
- Bot commands
- Message extensions

### Bot Commands
- `/generate-reply [tone]` - Generate a reply with optional tone
- `/summarize` - Summarize the conversation
- `/help` - Show help information

### Message Extensions
- **Generate Reply**: Create AI-powered replies based on conversation context
- **Summarize**: Summarize the current conversation
- **Tone Selection**: Choose from Professional, Friendly, Short, or Funny

## Personal Tab Features

### Quick Reply Generator
- Enter message context
- Select reply tone
- Generate and customize replies
- Copy to clipboard or send to chat

### Conversation History
- Save generated conversations
- View recent conversations
- Load and reuse previous replies
- Auto-save functionality

### Bulk Reply Generator
- Enter multiple messages
- Generate replies for all messages
- Copy individual replies
- Batch processing

### Reply Templates
- Meeting responses (accept, decline, reschedule)
- Project updates (status, extensions, reports)
- General templates (thank you, follow-up, clarification)

### Settings
- Default tone selection
- Auto-save conversations
- Notification preferences
- User preferences

## Troubleshooting

### Common Issues

1. **App not loading**
   - Ensure the development server is running
   - Check that HTTPS is properly configured
   - Verify the manifest.json URLs are correct

2. **Bot not responding**
   - Check bot registration in Azure
   - Verify bot endpoint configuration
   - Check Teams app permissions

3. **API errors**
   - Check your internet connection
   - Verify the API key is valid
   - Check the browser console for detailed error messages

4. **Personal tab not working**
   - Ensure Teams SDK is properly loaded
   - Check for JavaScript errors in console
   - Verify tab configuration in manifest

### Debug Mode
Enable debug mode by opening the browser developer tools (F12) and checking the console for detailed logs.

## Security Considerations

- The API key is embedded in the client-side code (for demo purposes)
- In production, consider using a backend service to proxy API calls
- Always use HTTPS in production
- Implement proper rate limiting and error handling
- Use Teams authentication for user context

## Browser Support

- Microsoft Edge (Chromium-based)
- Chrome (for Teams web)
- Firefox (for Teams web)
- Safari (for Teams web on macOS)

## Teams Integration

### App Permissions
- `identity` - Access to user identity
- `messageTeamMembers` - Send messages to team members

### Supported Platforms
- Teams Desktop (Windows, macOS)
- Teams Web
- Teams Mobile (iOS, Android)

### App Scopes
- Personal - Personal tab and bot interactions
- Team - Team-wide bot interactions
- GroupChat - Group chat bot interactions

## Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Test thoroughly in Teams
5. Submit a pull request

## License

This project is licensed under the MIT License - see the LICENSE file for details.

## Support

For support and questions:
- Check the troubleshooting section
- Review the Microsoft Teams documentation
- Open an issue in the repository

## Changelog

### Version 1.0.0
- Initial release
- Bot framework integration
- Message extensions
- Personal tab with advanced features
- Conversation history
- Bulk reply generation
- Reply templates
- Settings management 