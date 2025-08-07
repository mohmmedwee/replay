const DIFY_API_ENDPOINT = 'https://agent-api.arabic.ai/v1/chat-messages';
const API_KEY = 'app-NWp9XQRsMvgU5HnRpwdCEISg';

class ApiService {
  constructor() {
    this.isGenerating = false;
    this.retryCount = 0;
    this.maxRetries = 3;
  }

  async generateReply(prompt, tone = 'professional') {
    if (this.isGenerating) {
      throw new Error('Already generating a reply. Please wait.');
    }

    this.isGenerating = true;
    this.retryCount = 0;

    try {
      const response = await this.makeApiCall(prompt);
      return response;
    } catch (error) {
      console.error('Error generating reply:', error);
      throw error;
    } finally {
      this.isGenerating = false;
    }
  }

  async summarizeEmail(emailContent) {
    if (this.isGenerating) {
      throw new Error('Already processing. Please wait.');
    }

    this.isGenerating = true;

    try {
      const summarizePrompt = `Please provide a concise summary of the following email, highlighting:
- Main topic or purpose
- Key points or requests
- Any action items or deadlines
- Important details or context

Email Subject: ${emailContent.subject || 'No subject'}
Email From: ${emailContent.sender || 'Unknown sender'}
Email Content:
${emailContent.body || 'No content'}

Summary:`;

      const response = await this.makeApiCall(summarizePrompt);
      return response;
    } catch (error) {
      console.error('Error summarizing email:', error);
      throw error;
    } finally {
      this.isGenerating = false;
    }
  }

  async makeApiCall(prompt) {
    const requestBody = {
      inputs: {},
      query: prompt,
      response_mode: "blocking",
      user: "outlook-addin-user"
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
        return this.makeApiCall(prompt);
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
    // Simple rate limiting - can be enhanced with more sophisticated logic
    if (this.isGenerating) {
      throw new Error('Please wait before making another request.');
    }
  }
}

export default new ApiService(); 