# AI Reply Generator - Microsoft Outlook Add-in

An intelligent Microsoft Outlook Add-in that generates AI-powered email replies using the Dify API. The add-in provides multiple tone options and can summarize long emails.

## Features

### Core Features
- **Email Context Extraction**: Automatically extracts email content, subject, and sender information
- **AI Reply Generation**: Integrates with Dify API for intelligent reply suggestions
- **Multiple Tone Options**: Professional, Friendly, Short, and Funny reply styles
- **One-Click Insertion**: Insert generated replies directly into the email compose area
- **Message Summarization**: Summarize long emails into key points
- **Real-time Preview**: See email context and generated replies in the task pane

### User Interface
- **Modern Design**: Clean, responsive interface that matches Outlook's design language
- **Tone Selector**: Easy-to-use radio buttons for selecting reply tone
- **Loading States**: Visual feedback during API calls
- **Error Handling**: Clear error messages and retry functionality
- **Status Indicators**: Real-time status updates

## Prerequisites

- Node.js (version 14 or higher)
- npm or yarn
- Microsoft Outlook (desktop or web)
- Valid Dify API key

## Installation

1. **Clone the repository**
   ```bash
   git clone <repository-url>
   cd outlook-addin
   ```

2. **Install dependencies**
   ```bash
   npm install
   ```

3. **Configure API Key**
   The add-in is pre-configured with the Dify API key. If you need to change it, update the `API_KEY` constant in `src/utils/apiService.js`.

4. **Build the add-in**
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

### Package Add-in
```bash
npm run package
```

## Deployment

### For Testing
1. Build the add-in: `npm run build`
2. Start the development server: `npm start`
3. In Outlook, go to **Get Add-ins** > **My Add-ins** > **Add Custom Add-in** > **Add from File**
4. Select the `manifest.xml` file from the project root

### For Production
1. Deploy the built files to a web server with HTTPS
2. Update the URLs in `manifest.xml` to point to your production server
3. Package the add-in: `npm run package`
4. Distribute the packaged add-in to users

## Usage

### Generating Replies
1. Open an email in Outlook
2. Click the **AI Reply Generator** button in the ribbon
3. Select your preferred tone (Professional, Friendly, Short, or Funny)
4. Click **Generate Reply**
5. Review the generated reply
6. Click **Insert Reply** to add it to your email

### Summarizing Emails
1. Open an email in Outlook
2. Open the AI Reply Generator task pane
3. Click **Summarize Email**
4. View the generated summary

### Regenerating Replies
- Click **Regenerate** to create an alternative reply
- Change the tone and the reply will automatically regenerate

## API Integration

The add-in integrates with the Dify API using the following endpoint:
- **URL**: `https://agent-api.arabic.ai/v1/chat-messages`
- **Method**: POST
- **Authentication**: Bearer token

### Prompt Templates
The add-in uses different prompt templates for each tone:
- **Professional**: Formal, business-appropriate responses
- **Friendly**: Warm, approachable responses
- **Short**: Concise, to-the-point responses
- **Funny**: Light-hearted, workplace-appropriate responses

## File Structure

```
outlook-addin/
├── manifest.xml              # Add-in manifest file
├── package.json              # Dependencies and scripts
├── webpack.config.js         # Webpack configuration
├── src/
│   ├── taskpane/
│   │   ├── taskpane.html     # Main HTML file
│   │   ├── taskpane.js       # Main JavaScript file
│   │   └── taskpane.css      # Styles
│   └── utils/
│       ├── apiService.js     # API integration
│       └── promptTemplates.js # Prompt templates
└── dist/                     # Built files (generated)
```

## Troubleshooting

### Common Issues

1. **Add-in not loading**
   - Ensure the development server is running
   - Check that HTTPS is properly configured
   - Verify the manifest.xml URLs are correct

2. **API errors**
   - Check your internet connection
   - Verify the API key is valid
   - Check the browser console for detailed error messages

3. **Office.js not loading**
   - Ensure you're running the add-in in Outlook
   - Check that Office.js is properly referenced

### Debug Mode
Enable debug mode by opening the browser developer tools (F12) and checking the console for detailed logs.

## Security Considerations

- The API key is embedded in the client-side code (for demo purposes)
- In production, consider using a backend service to proxy API calls
- Always use HTTPS in production
- Implement proper rate limiting and error handling

## Browser Support

- Microsoft Edge (Chromium-based)
- Chrome (for Outlook Web)
- Firefox (for Outlook Web)
- Safari (for Outlook Web on macOS)

## Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Test thoroughly
5. Submit a pull request

## License

This project is licensed under the MIT License - see the LICENSE file for details.

## Support

For support and questions:
- Check the troubleshooting section
- Review the Office Add-ins documentation
- Open an issue in the repository

## Changelog

### Version 1.0.0
- Initial release
- Basic AI reply generation
- Multiple tone options
- Email summarization
- Modern UI design 