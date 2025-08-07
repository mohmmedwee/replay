import { TeamsActivityHandler, TurnContext } from 'botbuilder';
import apiService from '../utils/apiService.js';
import { getTeamsPromptForTone, getTeamsHelpPrompt } from '../utils/promptTemplates.js';

class TeamsBot extends TeamsActivityHandler {
  constructor() {
    super();

    // Handle message activities
    this.onMessage(async (context, next) => {
      const text = context.activity.text.toLowerCase();
      
      // Handle bot commands
      if (text.startsWith('/generate-reply') || text.startsWith('/reply')) {
        await this.handleGenerateReply(context);
      } else if (text.startsWith('/summarize')) {
        await this.handleSummarize(context);
      } else if (text.startsWith('/help')) {
        await this.handleHelp(context);
      } else if (text.includes('@ai reply generator') || text.includes('@aireplygenerator')) {
        await this.handleMention(context);
      } else {
        // Default response for other messages
        await context.sendActivity('Hi! I\'m the AI Reply Generator. Use /help to see available commands.');
      }
      
      await next();
    });

    // Handle message extension actions
    this.onInvokeActivity(async (context, next) => {
      if (context.activity.name === 'composeExtension/query') {
        await this.handleComposeExtensionQuery(context);
      } else if (context.activity.name === 'composeExtension/submitAction') {
        await this.handleComposeExtensionSubmit(context);
      }
      await next();
    });
  }

  async handleGenerateReply(context) {
    try {
      const tone = this.extractToneFromMessage(context.activity.text);
      const conversationContext = await this.getConversationContext(context);
      
      const prompt = getTeamsPromptForTone(tone, conversationContext);
      const reply = await apiService.generateReply(prompt, tone, conversationContext);
      
      await context.sendActivity({
        text: reply,
        attachments: [this.createReplyCard(reply, tone)]
      });
    } catch (error) {
      console.error('Error generating reply:', error);
      await context.sendActivity('Sorry, I encountered an error while generating your reply. Please try again.');
    }
  }

  async handleSummarize(context) {
    try {
      const messages = await this.getRecentMessages(context);
      const summary = await apiService.summarizeConversation(messages);
      
      await context.sendActivity({
        text: summary,
        attachments: [this.createSummaryCard(summary)]
      });
    } catch (error) {
      console.error('Error summarizing conversation:', error);
      await context.sendActivity('Sorry, I encountered an error while summarizing the conversation. Please try again.');
    }
  }

  async handleHelp(context) {
    try {
      const helpPrompt = getTeamsHelpPrompt();
      const helpText = await apiService.generateReply(helpPrompt);
      
      await context.sendActivity({
        text: helpText,
        attachments: [this.createHelpCard()]
      });
    } catch (error) {
      console.error('Error generating help:', error);
      await context.sendActivity('Here\'s how to use the AI Reply Generator:\n\n' +
        '• Type "@AI Reply Generator" in any chat\n' +
        '• Use /generate-reply to create a reply\n' +
        '• Use /summarize to summarize conversations\n' +
        '• Use /help for more information');
    }
  }

  async handleMention(context) {
    try {
      const message = context.activity.text;
      const tone = this.extractToneFromMessage(message);
      const conversationContext = await this.getConversationContext(context);
      
      const prompt = getTeamsPromptForTone(tone, conversationContext);
      const reply = await apiService.generateReply(prompt, tone, conversationContext);
      
      await context.sendActivity({
        text: reply,
        attachments: [this.createReplyCard(reply, tone)]
      });
    } catch (error) {
      console.error('Error handling mention:', error);
      await context.sendActivity('Sorry, I encountered an error. Please try again or use /help for assistance.');
    }
  }

  async handleComposeExtensionQuery(context) {
    const query = context.activity.value;
    const commandId = query.commandId;
    
    try {
      let result;
      
      switch (commandId) {
        case 'generate-reply':
          result = await this.handleComposeExtensionGenerateReply(context, query);
          break;
        case 'summarize-conversation':
          result = await this.handleComposeExtensionSummarize(context, query);
          break;
        default:
          result = { type: 'result', attachmentLayout: 'list', attachments: [] };
      }
      
      await context.sendActivity(result);
    } catch (error) {
      console.error('Error handling compose extension query:', error);
      await context.sendActivity({
        type: 'result',
        attachmentLayout: 'list',
        attachments: [this.createErrorCard('An error occurred while processing your request.')]
      });
    }
  }

  async handleComposeExtensionSubmit(context) {
    const submitData = context.activity.value;
    const commandId = submitData.commandId;
    
    try {
      let result;
      
      switch (commandId) {
        case 'generate-reply':
          result = await this.handleComposeExtensionSubmitReply(context, submitData);
          break;
        case 'summarize-conversation':
          result = await this.handleComposeExtensionSubmitSummary(context, submitData);
          break;
        default:
          result = { type: 'result', attachmentLayout: 'list', attachments: [] };
      }
      
      await context.sendActivity(result);
    } catch (error) {
      console.error('Error handling compose extension submit:', error);
      await context.sendActivity({
        type: 'result',
        attachmentLayout: 'list',
        attachments: [this.createErrorCard('An error occurred while processing your request.')]
      });
    }
  }

  async handleComposeExtensionGenerateReply(context, query) {
    const tone = query.parameters?.find(p => p.name === 'tone')?.value || 'professional';
    const conversationContext = await this.getConversationContext(context);
    
    const prompt = getTeamsPromptForTone(tone, conversationContext);
    const reply = await apiService.generateReply(prompt, tone, conversationContext);
    
    return {
      type: 'result',
      attachmentLayout: 'list',
      attachments: [this.createReplyCard(reply, tone)]
    };
  }

  async handleComposeExtensionSummarize(context, query) {
    const messages = await this.getRecentMessages(context);
    const summary = await apiService.summarizeConversation(messages);
    
    return {
      type: 'result',
      attachmentLayout: 'list',
      attachments: [this.createSummaryCard(summary)]
    };
  }

  async handleComposeExtensionSubmitReply(context, submitData) {
    const reply = submitData.reply || 'No reply generated';
    const tone = submitData.tone || 'professional';
    
    return {
      type: 'result',
      attachmentLayout: 'list',
      attachments: [this.createReplyCard(reply, tone)]
    };
  }

  async handleComposeExtensionSubmitSummary(context, submitData) {
    const summary = submitData.summary || 'No summary generated';
    
    return {
      type: 'result',
      attachmentLayout: 'list',
      attachments: [this.createSummaryCard(summary)]
    };
  }

  extractToneFromMessage(message) {
    const text = message.toLowerCase();
    if (text.includes('friendly')) return 'friendly';
    if (text.includes('short') || text.includes('brief')) return 'short';
    if (text.includes('funny') || text.includes('humorous')) return 'funny';
    return 'professional'; // default
  }

  async getConversationContext(context) {
    try {
      // Get recent messages from the conversation
      const messages = await this.getRecentMessages(context);
      const recentMessages = messages.slice(-5); // Last 5 messages
      
      return recentMessages.map(msg => 
        `${msg.sender}: ${msg.content}`
      ).join('\n');
    } catch (error) {
      console.error('Error getting conversation context:', error);
      return context.activity.text || 'No context available';
    }
  }

  async getRecentMessages(context) {
    // This is a simplified implementation
    // In a real scenario, you'd need to store and retrieve conversation history
    return [{
      sender: context.activity.from.name || 'Unknown',
      content: context.activity.text || '',
      timestamp: context.activity.timestamp
    }];
  }

  createReplyCard(reply, tone) {
    return {
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: {
        type: 'AdaptiveCard',
        version: '1.3',
        body: [
          {
            type: 'TextBlock',
            text: `**AI Generated Reply (${tone.charAt(0).toUpperCase() + tone.slice(1)})**`,
            weight: 'Bolder',
            size: 'Medium'
          },
          {
            type: 'TextBlock',
            text: reply,
            wrap: true,
            spacing: 'Medium'
          }
        ],
        actions: [
          {
            type: 'Action.Submit',
            title: 'Use This Reply',
            data: { action: 'useReply', reply: reply }
          },
          {
            type: 'Action.Submit',
            title: 'Regenerate',
            data: { action: 'regenerate', tone: tone }
          }
        ]
      }
    };
  }

  createSummaryCard(summary) {
    return {
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: {
        type: 'AdaptiveCard',
        version: '1.3',
        body: [
          {
            type: 'TextBlock',
            text: '**Conversation Summary**',
            weight: 'Bolder',
            size: 'Medium'
          },
          {
            type: 'TextBlock',
            text: summary,
            wrap: true,
            spacing: 'Medium'
          }
        ]
      }
    };
  }

  createHelpCard() {
    return {
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: {
        type: 'AdaptiveCard',
        version: '1.3',
        body: [
          {
            type: 'TextBlock',
            text: '**AI Reply Generator Help**',
            weight: 'Bolder',
            size: 'Medium'
          },
          {
            type: 'TextBlock',
            text: 'Available commands:\n• /generate-reply - Create an AI reply\n• /summarize - Summarize conversation\n• /help - Show this help\n\nOr mention @AI Reply Generator in any chat!',
            wrap: true,
            spacing: 'Medium'
          }
        ]
      }
    };
  }

  createErrorCard(message) {
    return {
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: {
        type: 'AdaptiveCard',
        version: '1.3',
        body: [
          {
            type: 'TextBlock',
            text: '**Error**',
            weight: 'Bolder',
            size: 'Medium',
            color: 'Attention'
          },
          {
            type: 'TextBlock',
            text: message,
            wrap: true,
            spacing: 'Medium'
          }
        ]
      }
    };
  }
}

export default TeamsBot; 