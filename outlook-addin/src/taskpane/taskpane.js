// Vanilla JavaScript version - no ES6 imports
// API Service and Prompt Templates are included inline

// API Service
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
        await this.delay(1000 * this.retryCount);
        return this.makeApiCall(prompt);
      }
      
      throw error;
    }
  }

  isRetryableError(error) {
    return error.name === 'TypeError' || 
           (error.message && error.message.includes('5')) ||
           error.message.includes('network');
  }

  delay(ms) {
    return new Promise(resolve => setTimeout(resolve, ms));
  }
}

// Prompt Templates
const PROMPT_TEMPLATES = {
  professional: `You are a professional email communication expert. Generate a well-structured, business-appropriate email reply that is:
- Polite and respectful
- Clear and concise
- Professional in tone
- Addresses the key points from the original email
- Includes appropriate greetings and closings

Please generate a professional email reply for the following email:`,
  
  friendly: `Generate a warm, friendly email reply while maintaining professionalism. The reply should be:
- Warm and approachable
- Professional but not overly formal
- Engaging and personable
- Clear and helpful
- Include appropriate greetings and closings

Please generate a friendly email reply for the following email:`,
  
  short: `Generate a brief, professional email reply that is:
- Concise and to the point
- Professional in tone
- Addresses the main points efficiently
- Clear and actionable
- Appropriate for quick responses

Please generate a short email reply for the following email:`,
  
  funny: `Generate a light-hearted but professional email reply that is:
- Humorous but workplace-appropriate
- Professional in content
- Engaging and memorable
- Clear and helpful
- Includes appropriate greetings and closings

Please generate a light-hearted email reply for the following email:`
};

function getPromptForTone(tone, emailContent) {
  const template = PROMPT_TEMPLATES[tone] || PROMPT_TEMPLATES.professional;
  return `${template}

Email Subject: ${emailContent.subject || 'No subject'}
Email From: ${emailContent.sender || 'Unknown sender'}
Email Content:
${emailContent.body || 'No content'}

Please generate the reply:`;
}

// Initialize API Service
const apiService = new ApiService();

// Main Outlook Add-in Class
class OutlookAddin {
  constructor() {
    this.currentEmail = null;
    this.generatedReply = null;
    this.isLoading = false;
    
    this.init();
  }

  async init() {
    try {
      await this.initializeOffice();
      await this.loadEmailData();
      this.setupEventListeners();
      this.updateStatus('Ready');
    } catch (error) {
      console.error('Initialization error:', error);
      
      // Show a more user-friendly error message
      if (error.message.includes('Office.js is not available') || error.message.includes('only works in Outlook')) {
        this.showError('This add-in must be loaded within Outlook. Please open this add-in from within Outlook.');
        // Hide the main content and show instructions
        document.querySelector('.main-content').style.display = 'none';
        document.querySelector('.footer').style.display = 'none';
        
        // Show instructions
        const container = document.querySelector('.container');
        const instructions = document.createElement('div');
        instructions.innerHTML = `
          <div style="text-align: center; padding: 40px 20px;">
            <h2>Outlook Add-in Required</h2>
            <p>This add-in can only be used within Microsoft Outlook.</p>
            <p>To use this add-in:</p>
            <ol style="text-align: left; max-width: 400px; margin: 20px auto;">
              <li>Open Microsoft Outlook (desktop or web)</li>
              <li>Open an email</li>
              <li>Click the "AI Reply Generator" button in the ribbon</li>
              <li>The add-in will load automatically</li>
            </ol>
          </div>
        `;
        container.appendChild(instructions);
      } else {
        this.showError('Failed to initialize add-in: ' + error.message);
      }
    }
  }

  async initializeOffice() {
    return new Promise((resolve, reject) => {
      // Check if Office.js is available
      if (typeof Office === 'undefined') {
        reject(new Error('Office.js is not available. This add-in must be loaded within Outlook.'));
        return;
      }

      Office.onReady((info) => {
        if (info.host === Office.HostType.Outlook) {
          console.log('Office.js initialized successfully');
          resolve();
        } else {
          reject(new Error('This add-in only works in Outlook'));
        }
      });
    });
  }

  setupEventListeners() {
    document.getElementById('generate-reply-btn').addEventListener('click', () => {
      this.generateReply();
    });

    document.getElementById('summarize-btn').addEventListener('click', () => {
      this.summarizeEmail();
    });

    document.getElementById('regenerate-btn').addEventListener('click', () => {
      this.generateReply();
    });

    document.getElementById('insert-reply-btn').addEventListener('click', () => {
      this.insertReply();
    });

    document.querySelectorAll('input[name="tone"]').forEach(radio => {
      radio.addEventListener('change', () => {
        if (this.generatedReply) {
          this.generateReply();
        }
      });
    });
  }

  async loadEmailData() {
    try {
      this.updateStatus('Loading email...');
      
      const item = Office.context.mailbox.item;
      if (!item) {
        throw new Error('No email item found');
      }

      const subject = item.subject || 'No subject';
      const sender = item.from ? item.from.displayName || item.from.emailAddress : 'Unknown sender';
      const body = await this.getEmailBody();
      
      this.currentEmail = {
        subject,
        sender,
        body: this.cleanHtmlContent(body)
      };

      this.updateEmailContext();
      this.updateStatus('Email loaded');
      
    } catch (error) {
      console.error('Error loading email data:', error);
      this.showError('Failed to load email data');
    }
  }

  async getEmailBody() {
    return new Promise((resolve, reject) => {
      Office.context.mailbox.item.body.getAsync(
        Office.CoercionType.Text,
        { asyncContext: null },
        (result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            resolve(result.value);
          } else {
            reject(new Error('Failed to get email body'));
          }
        }
      );
    });
  }

  cleanHtmlContent(htmlContent) {
    if (!htmlContent) return '';
    
    const tempDiv = document.createElement('div');
    tempDiv.innerHTML = htmlContent;
    
    let text = tempDiv.textContent || tempDiv.innerText || '';
    text = text.replace(/\s+/g, ' ').trim();
    
    if (text.length > 500) {
      text = text.substring(0, 500) + '...';
    }
    
    return text;
  }

  updateEmailContext() {
    if (!this.currentEmail) return;

    document.getElementById('sender-info').textContent = this.currentEmail.sender;
    document.getElementById('subject-info').textContent = this.currentEmail.subject;
    document.getElementById('content-preview').textContent = this.currentEmail.body;
  }

  async generateReply() {
    if (!this.currentEmail) {
      this.showError('No email data available');
      return;
    }

    if (this.isLoading) {
      this.showError('Already generating a reply. Please wait.');
      return;
    }

    try {
      this.setLoading(true, 'Generating AI reply...');
      this.hideError();
      this.hideGeneratedContent();

      const selectedTone = document.querySelector('input[name="tone"]:checked').value;
      const prompt = getPromptForTone(selectedTone, this.currentEmail);
      const reply = await apiService.generateReply(prompt, selectedTone);
      
      this.generatedReply = reply;
      this.showGeneratedContent(reply);
      this.updateStatus('Reply generated');
      
    } catch (error) {
      console.error('Error generating reply:', error);
      this.showError(error.message || 'Failed to generate reply');
    } finally {
      this.setLoading(false);
    }
  }

  async summarizeEmail() {
    if (!this.currentEmail) {
      this.showError('No email data available');
      return;
    }

    if (this.isLoading) {
      this.showError('Already processing. Please wait.');
      return;
    }

    try {
      this.setLoading(true, 'Summarizing email...');
      this.hideError();
      this.hideSummary();

      const summary = await apiService.summarizeEmail(this.currentEmail);
      this.showSummary(summary);
      this.updateStatus('Email summarized');
      
    } catch (error) {
      console.error('Error summarizing email:', error);
      this.showError(error.message || 'Failed to summarize email');
    } finally {
      this.setLoading(false);
    }
  }

  async insertReply() {
    if (!this.generatedReply) {
      this.showError('No reply generated to insert');
      return;
    }

    try {
      this.updateStatus('Inserting reply...');
      
      Office.context.mailbox.item.body.setAsync(
        this.generatedReply,
        { coercionType: Office.CoercionType.Text },
        (result) => {
          if (result.status === Office.AsyncResultStatus.Succeeded) {
            this.updateStatus('Reply inserted successfully');
            this.showSuccessMessage('Reply inserted into email');
          } else {
            this.showError('Failed to insert reply');
          }
        }
      );
      
    } catch (error) {
      console.error('Error inserting reply:', error);
      this.showError('Failed to insert reply');
    }
  }

  showGeneratedContent(reply) {
    const section = document.getElementById('generated-section');
    const textarea = document.getElementById('generated-text');
    
    textarea.value = reply;
    section.style.display = 'block';
    section.classList.add('fade-in');
  }

  hideGeneratedContent() {
    const section = document.getElementById('generated-section');
    section.style.display = 'none';
    section.classList.remove('fade-in');
  }

  showSummary(summary) {
    const section = document.getElementById('summary-section');
    const text = document.getElementById('summary-text');
    
    text.textContent = summary;
    section.style.display = 'block';
    section.classList.add('slide-up');
  }

  hideSummary() {
    const section = document.getElementById('summary-section');
    section.style.display = 'none';
    section.classList.remove('slide-up');
  }

  setLoading(loading, message = 'Processing...') {
    this.isLoading = loading;
    const overlay = document.getElementById('loading-overlay');
    const loadingText = document.getElementById('loading-text');
    const generateBtn = document.getElementById('generate-reply-btn');
    const summarizeBtn = document.getElementById('summarize-btn');
    
    if (loading) {
      loadingText.textContent = message;
      overlay.style.display = 'flex';
      generateBtn.disabled = true;
      summarizeBtn.disabled = true;
    } else {
      overlay.style.display = 'none';
      generateBtn.disabled = false;
      summarizeBtn.disabled = false;
    }
  }

  showError(message) {
    const errorElement = document.getElementById('error-message');
    const errorText = document.getElementById('error-text');
    
    errorText.textContent = message;
    errorElement.style.display = 'block';
    errorElement.classList.add('fade-in');
    
    setTimeout(() => {
      this.hideError();
    }, 5000);
  }

  hideError() {
    const errorElement = document.getElementById('error-message');
    errorElement.style.display = 'none';
    errorElement.classList.remove('fade-in');
  }

  showSuccessMessage(message) {
    const successDiv = document.createElement('div');
    successDiv.className = 'success-message fade-in';
    successDiv.style.cssText = `
      position: fixed;
      top: 20px;
      right: 20px;
      background: #d4edda;
      color: #155724;
      border: 1px solid #c3e6cb;
      border-radius: 6px;
      padding: 12px 16px;
      z-index: 1001;
      font-size: 14px;
      font-weight: 500;
    `;
    successDiv.textContent = message;
    
    document.body.appendChild(successDiv);
    
    setTimeout(() => {
      successDiv.remove();
    }, 3000);
  }

  updateStatus(status) {
    const statusIndicator = document.getElementById('status-indicator');
    statusIndicator.textContent = status;
    
    if (status.includes('Ready') || status.includes('successfully')) {
      statusIndicator.style.color = '#28a745';
    } else if (status.includes('Loading') || status.includes('Processing')) {
      statusIndicator.style.color = '#ffc107';
    } else if (status.includes('Error') || status.includes('Failed')) {
      statusIndicator.style.color = '#dc3545';
    } else {
      statusIndicator.style.color = '#6c757d';
    }
  }
}

// Initialize the add-in when the page loads
Office.onReady(() => {
  new OutlookAddin();
}); 