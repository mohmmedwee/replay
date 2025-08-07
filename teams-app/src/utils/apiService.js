const DIFY_API_ENDPOINT = 'https://agent-api.arabic.ai/v1/chat-messages';
const API_KEY = 'app-NWp9XQRsMvgU5HnRpwdCEISg';

class TeamsApiService {
  constructor() {
    this.isGenerating = false;
    this.retryCount = 0;
    this.maxRetries = 3;
  }

  async generateReply(prompt, tone = 'professional', context = '') {
    if (this.isGenerating) {
      throw new Error('Already generating a reply. Please wait.');
    }

    this.isGenerating = true;
    this.retryCount = 0;

    try {
      const response = await this.makeApiCall(prompt, context);
      return response;
    } catch (error) {
      console.error('Error generating reply:', error);
      throw error;
    } finally {
      this.isGenerating = false;
    }
  }

  async summarizeConversation(messages) {
    if (this.isGenerating) {
      throw new Error('Already processing. Please wait.');
    }

    this.isGenerating = true;

    try {
      const conversationText = messages.map(msg => 
        `${msg.sender}: ${msg.content}`
      ).join('\n');

      const summarizePrompt = `Please provide a concise summary of the following Teams conversation, highlighting:
- Main topic or purpose
- Key points discussed
- Any action items or decisions made
- Important details or context

Conversation:
${conversationText}

Summary:`;

      const response = await this.makeApiCall(summarizePrompt);
      return response;
    } catch (error) {
      console.error('Error summarizing conversation:', error);
      throw error;
    } finally {
      this.isGenerating = false;
    }
  }

  async makeApiCall(prompt, context = '') {
    const requestBody = {
      inputs: {},
      query: context ? `${prompt}\n\nContext: ${context}` : prompt,
      response_mode: "blocking",
      user: "teams-app-user"
    };

    const requestOptions = {
      method: 'POST',
      headers: {
        'Authorization': `Bearer ${API_KEY}`,
        'Content-Type': 'application/json'
      },
      body: JSON.stringify(requestBody)
    };

    try {
      const response = await fetch(DIFY_API_ENDPOINT, requestOptions);
      
      if (!response.ok) {
        throw new Error(`API request failed with status ${response.status}: ${response.statusText}`);
      }

      const data = await response.json();
      
      if (data.error) {
        throw new Error(`API Error: ${data.error.message || 'Unknown error'}`);
      }

      return data.answer || 'No response generated';
    } catch (error) {
      this.retryCount++;
      
      if (this.retryCount < this.maxRetries && this.isRetryableError(error)) {
        console.log(`Retrying API call (${this.retryCount}/${this.maxRetries})...`);
        await this.delay(1000 * this.retryCount); // Exponential backoff
        return this.makeApiCall(prompt, context);
      }
      
      throw error;
    }
  }

  isRetryableError(error) {
    // Retry on network errors or 5xx server errors
    return error.name === 'TypeError' || 
           (error.message && error.message.includes('5')) ||
           error.message.includes('network');
  }

  delay(ms) {
    return new Promise(resolve => setTimeout(resolve, ms));
  }

  // Rate limiting helper
  async checkRateLimit() {
    if (this.isGenerating) {
      throw new Error('Please wait before making another request.');
    }
  }

  // Teams-specific context extraction
  extractTeamsContext(activity) {
    if (!activity) return '';

    let context = '';
    
    // Extract conversation context
    if (activity.conversation) {
      context += `Conversation: ${activity.conversation.name || 'Unknown'}\n`;
    }

    // Extract sender info
    if (activity.from) {
      context += `From: ${activity.from.name || activity.from.id}\n`;
    }

    // Extract message content
    if (activity.text) {
      context += `Message: ${activity.text}\n`;
    }

    return context;
  }
}

export default new TeamsApiService(); 