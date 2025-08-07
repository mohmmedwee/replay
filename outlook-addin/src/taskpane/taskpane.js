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

// AI Reply Generator - Advanced AI Capabilities
class OutlookAddin {
    constructor() {
        this.currentTheme = 'light';
        this.isRecording = false;
        this.recognition = null;
        this.generatedReply = '';
        this.emailContext = {};
        this.conversationHistory = [];
        this.userPreferences = {
            language: 'en',
            tone: 'professional',
            template: 'general',
            customStyle: '',
            sentimentSensitivity: 'medium'
        };
        
        this.init();
    }

    async init() {
        try {
            await this.initializeOffice();
            this.setupEventListeners();
            this.loadTheme();
            this.loadUserPreferences();
            this.setupVoiceRecognition();
            this.setupKeyboardShortcuts();
            this.updateUI();
        } catch (error) {
            this.showError('This add-in must be loaded within Outlook. Please open this add-in from within Outlook.');
            this.showInstructions();
        }
    }

    async initializeOffice() {
        return new Promise((resolve, reject) => {
            if (typeof Office === 'undefined') {
                reject(new Error('Office.js is not available. This add-in must be loaded within Outlook.'));
                return;
            }
            
            Office.onReady((info) => {
                if (info.host === Office.HostType.Outlook) {
                    console.log('Office.js initialized successfully');
                    this.loadEmailContext();
                    resolve();
                } else {
                    reject(new Error('This add-in only works in Outlook'));
                }
            });
        });
    }

    setupEventListeners() {
        // Theme toggle
        document.getElementById('themeToggle').addEventListener('click', () => {
            this.toggleTheme();
        });

        // Status button
        document.getElementById('statusBtn').addEventListener('click', () => {
            this.updateStatus('ready');
        });

        // Language selection
        document.getElementById('languageSelect').addEventListener('change', (e) => {
            this.userPreferences.language = e.target.value;
            this.saveUserPreferences();
            this.updateLanguageUI();
        });

        // Template selection
        document.getElementById('templateSelect').addEventListener('change', (e) => {
            this.userPreferences.template = e.target.value;
            this.saveUserPreferences();
        });

        // Tone selection
        document.getElementById('toneSelect').addEventListener('change', (e) => {
            this.userPreferences.tone = e.target.value;
            this.saveUserPreferences();
        });

        // Generate reply
        document.getElementById('generateBtn').addEventListener('click', () => {
            this.generateReply();
        });

        // Regenerate
        document.getElementById('regenerateBtn').addEventListener('click', () => {
            this.regenerateReply();
        });

        // Insert reply
        document.getElementById('insertBtn').addEventListener('click', () => {
            this.insertReply();
        });

        // Summarize
        document.getElementById('summarizeBtn').addEventListener('click', () => {
            this.summarizeEmail();
        });

        // Copy reply
        document.getElementById('copyBtn').addEventListener('click', () => {
            this.copyReply();
        });

        // Edit reply
        document.getElementById('editBtn').addEventListener('click', () => {
            this.editReply();
        });

        // Voice command
        document.getElementById('voiceBtn').addEventListener('click', () => {
            this.toggleVoiceRecording();
        });

        // Drag and drop
        this.setupDragAndDrop();
    }

    setupKeyboardShortcuts() {
        document.addEventListener('keydown', (e) => {
            if (e.ctrlKey || e.metaKey) {
                switch (e.key.toLowerCase()) {
                    case 'g':
                        e.preventDefault();
                        this.generateReply();
                        break;
                    case 'r':
                        e.preventDefault();
                        this.regenerateReply();
                        break;
                    case 'i':
                        e.preventDefault();
                        this.insertReply();
                        break;
                    case 'v':
                        e.preventDefault();
                        this.toggleVoiceRecording();
                        break;
                }
            }
        });
    }

    setupDragAndDrop() {
        const dragArea = document.getElementById('dragDropArea');
        const fileInput = document.getElementById('fileInput');

        // Click to browse
        dragArea.addEventListener('click', () => {
            fileInput.click();
        });

        // File input change
        fileInput.addEventListener('change', (e) => {
            const file = e.target.files[0];
            if (file) {
                this.handleFileUpload(file);
            }
        });

        // Drag events
        dragArea.addEventListener('dragover', (e) => {
            e.preventDefault();
            dragArea.classList.add('dragover');
        });

        dragArea.addEventListener('dragleave', (e) => {
            e.preventDefault();
            dragArea.classList.remove('dragover');
        });

        dragArea.addEventListener('drop', (e) => {
            e.preventDefault();
            dragArea.classList.remove('dragover');
            
            const files = e.dataTransfer.files;
            if (files.length > 0) {
                this.handleFileUpload(files[0]);
            }
        });
    }

    setupVoiceRecognition() {
        if ('webkitSpeechRecognition' in window || 'SpeechRecognition' in window) {
            const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
            this.recognition = new SpeechRecognition();
            this.recognition.continuous = false;
            this.recognition.interimResults = false;
            this.recognition.lang = 'en-US';

            this.recognition.onstart = () => {
                this.isRecording = true;
                this.updateVoiceUI();
            };

            this.recognition.onresult = (event) => {
                const transcript = event.results[0][0].transcript;
                this.handleVoiceCommand(transcript);
            };

            this.recognition.onend = () => {
                this.isRecording = false;
                this.updateVoiceUI();
            };

            this.recognition.onerror = (event) => {
                this.showError('Voice recognition error: ' + event.error);
                this.isRecording = false;
                this.updateVoiceUI();
            };
        }
    }

    toggleTheme() {
        this.currentTheme = this.currentTheme === 'light' ? 'dark' : 'light';
        document.documentElement.setAttribute('data-theme', this.currentTheme);
        localStorage.setItem('theme', this.currentTheme);
        this.updateThemeUI();
    }

    loadTheme() {
        const savedTheme = localStorage.getItem('theme') || 'light';
        this.currentTheme = savedTheme;
        document.documentElement.setAttribute('data-theme', this.currentTheme);
        this.updateThemeUI();
    }

    updateThemeUI() {
        const themeIcon = document.getElementById('themeIcon');
        const themeText = document.getElementById('themeText');
        
        if (this.currentTheme === 'dark') {
            themeIcon.className = 'fas fa-sun icon';
            themeText.textContent = 'Light';
        } else {
            themeIcon.className = 'fas fa-moon icon';
            themeText.textContent = 'Dark';
        }
    }

    toggleVoiceRecording() {
        if (!this.recognition) {
            this.showError('Voice recognition is not supported in this browser.');
            return;
        }

        if (this.isRecording) {
            this.recognition.stop();
        } else {
            this.recognition.start();
        }
    }

    updateVoiceUI() {
        const voiceBtn = document.getElementById('voiceBtn');
        const voiceIcon = document.getElementById('voiceIcon');
        const voiceStatus = document.getElementById('voiceStatus');
        const voiceStatusText = document.getElementById('voiceStatusText');

        if (this.isRecording) {
            voiceBtn.classList.add('recording');
            voiceIcon.className = 'fas fa-stop';
            voiceStatus.style.display = 'block';
            voiceStatusText.textContent = 'Recording... Speak now!';
        } else {
            voiceBtn.classList.remove('recording');
            voiceIcon.className = 'fas fa-microphone';
            voiceStatus.style.display = 'none';
        }
    }

    handleVoiceCommand(transcript) {
        const command = transcript.toLowerCase();
        
        // Language commands
        if (command.includes('arabic') || command.includes('عربي')) {
            document.getElementById('languageSelect').value = 'ar';
            this.userPreferences.language = 'ar';
            this.saveUserPreferences();
            this.updateLanguageUI();
            this.showStatus('Language changed to Arabic', 'success');
        } else if (command.includes('spanish') || command.includes('español')) {
            document.getElementById('languageSelect').value = 'es';
            this.userPreferences.language = 'es';
            this.saveUserPreferences();
            this.updateLanguageUI();
            this.showStatus('Language changed to Spanish', 'success');
        } else if (command.includes('french') || command.includes('français')) {
            document.getElementById('languageSelect').value = 'fr';
            this.userPreferences.language = 'fr';
            this.saveUserPreferences();
            this.updateLanguageUI();
            this.showStatus('Language changed to French', 'success');
        } else if (command.includes('german') || command.includes('deutsch')) {
            document.getElementById('languageSelect').value = 'de';
            this.userPreferences.language = 'de';
            this.saveUserPreferences();
            this.updateLanguageUI();
            this.showStatus('Language changed to German', 'success');
        } else if (command.includes('english')) {
            document.getElementById('languageSelect').value = 'en';
            this.userPreferences.language = 'en';
            this.saveUserPreferences();
            this.updateLanguageUI();
            this.showStatus('Language changed to English', 'success');
        }
        // Template commands
        else if (command.includes('sales')) {
            document.getElementById('templateSelect').value = 'sales';
            this.userPreferences.template = 'sales';
            this.saveUserPreferences();
            this.showStatus('Template changed to Sales', 'success');
        } else if (command.includes('support')) {
            document.getElementById('templateSelect').value = 'support';
            this.userPreferences.template = 'support';
            this.saveUserPreferences();
            this.showStatus('Template changed to Support', 'success');
        } else if (command.includes('hr') || command.includes('human resources')) {
            document.getElementById('templateSelect').value = 'hr';
            this.userPreferences.template = 'hr';
            this.saveUserPreferences();
            this.showStatus('Template changed to HR', 'success');
        } else if (command.includes('marketing')) {
            document.getElementById('templateSelect').value = 'marketing';
            this.userPreferences.template = 'marketing';
            this.saveUserPreferences();
            this.showStatus('Template changed to Marketing', 'success');
        } else if (command.includes('legal')) {
            document.getElementById('templateSelect').value = 'legal';
            this.userPreferences.template = 'legal';
            this.saveUserPreferences();
            this.showStatus('Template changed to Legal', 'success');
        }
        // Existing commands
        else if (command.includes('generate') || command.includes('reply')) {
            this.generateReply();
        } else if (command.includes('regenerate') || command.includes('again')) {
            this.regenerateReply();
        } else if (command.includes('insert') || command.includes('send')) {
            this.insertReply();
        } else if (command.includes('summarize') || command.includes('summary')) {
            this.summarizeEmail();
        } else if (command.includes('professional')) {
            document.getElementById('toneSelect').value = 'professional';
        } else if (command.includes('friendly')) {
            document.getElementById('toneSelect').value = 'friendly';
        } else if (command.includes('short')) {
            document.getElementById('toneSelect').value = 'short';
        } else if (command.includes('funny')) {
            document.getElementById('toneSelect').value = 'funny';
        } else {
            this.showStatus('Voice command not recognized. Try saying "generate reply" or "sales template".', 'info');
        }
    }

    updateStatus(status) {
        const statusBtn = document.getElementById('statusBtn');
        const statusText = document.getElementById('statusText');
        const statusIcon = statusBtn.querySelector('i');
        
        // Remove all status classes
        statusBtn.classList.remove('ready', 'loading', 'error');
        
        switch (status) {
            case 'ready':
                statusBtn.classList.add('ready');
                statusText.textContent = 'Ready';
                statusIcon.className = 'fas fa-circle';
                break;
            case 'loading':
                statusBtn.classList.add('loading');
                statusText.textContent = 'Loading...';
                statusIcon.className = 'fas fa-spinner fa-spin';
                break;
            case 'error':
                statusBtn.classList.add('error');
                statusText.textContent = 'Error';
                statusIcon.className = 'fas fa-exclamation-triangle';
                break;
            case 'success':
                statusBtn.classList.add('ready');
                statusText.textContent = 'Success';
                statusIcon.className = 'fas fa-check-circle';
                setTimeout(() => this.updateStatus('ready'), 3000);
                break;
            default:
                statusBtn.classList.add('ready');
                statusText.textContent = 'Ready';
                statusIcon.className = 'fas fa-circle';
        }
    }

    async generateReply() {
        if (!this.emailContext.content) {
            this.showError('No email content available. Please load an email or upload content.');
            return;
        }

        this.updateStatus('loading');
        this.showLoading('Analyzing email and generating reply...');
        
        try {
            // Analyze sentiment
            const sentiment = await this.analyzeSentiment(this.emailContext.content);
            
            // Get context from conversation history
            const context = this.getConversationContext();
            
            // Generate reply with advanced features
            const tone = document.getElementById('toneSelect').value;
            const template = document.getElementById('templateSelect').value;
            const language = document.getElementById('languageSelect').value;
            
            const prompt = this.getAdvancedPrompt(tone, template, language, sentiment, context);
            
            const response = await this.callDifyAPI(prompt, this.emailContext.content);
            
            this.generatedReply = response;
            this.showGeneratedReply();
            this.showStatus('Reply generated successfully!', 'success');
            this.updateStatus('success');
            
            // Add to conversation history
            this.addToConversationHistory(this.emailContext.content, response, tone);
            
        } catch (error) {
            this.showError('Failed to generate reply: ' + error.message);
            this.updateStatus('error');
        } finally {
            this.hideLoading();
        }
    }

    async regenerateReply() {
        if (!this.generatedReply) {
            this.showError('No reply to regenerate. Generate a reply first.');
            return;
        }

        await this.generateReply();
    }

    async insertReply() {
        if (!this.generatedReply) {
            this.showError('No reply to insert. Generate a reply first.');
            return;
        }

        this.updateStatus('loading');
        
        try {
            Office.context.document.setSelectedDataAsync(this.generatedReply, {
                coercionType: Office.CoercionType.Text
            }, (result) => {
                if (result.status === Office.AsyncResultStatus.Succeeded) {
                    this.showStatus('Reply inserted successfully!', 'success');
                    this.updateStatus('success');
                } else {
                    this.showError('Failed to insert reply');
                    this.updateStatus('error');
                }
            });
        } catch (error) {
            this.showError('Failed to insert reply: ' + error.message);
            this.updateStatus('error');
        }
    }

    async summarizeEmail() {
        if (!this.emailContext.content) {
            this.showError('No email content to summarize.');
            return;
        }

        this.updateStatus('loading');
        this.showLoading('Summarizing email...');
        
        try {
            const prompt = "Summarize the following email into key points:\n\n";
            const response = await this.callDifyAPI(prompt, this.emailContext.content);
            
            this.generatedReply = response;
            this.showGeneratedReply();
            this.showStatus('Email summarized successfully!', 'success');
            this.updateStatus('success');
            
        } catch (error) {
            this.showError('Failed to summarize email: ' + error.message);
            this.updateStatus('error');
        } finally {
            this.hideLoading();
        }
    }

    copyReply() {
        if (!this.generatedReply) {
            this.showError('No reply to copy.');
            return;
        }

        navigator.clipboard.writeText(this.generatedReply).then(() => {
            this.showStatus('Reply copied to clipboard!', 'success');
            this.updateStatus('success');
        }).catch(() => {
            this.showError('Failed to copy reply');
            this.updateStatus('error');
        });
    }

    editReply() {
        if (!this.generatedReply) {
            this.showError('No reply to edit.');
            return;
        }

        const newReply = prompt('Edit your reply:', this.generatedReply);
        if (newReply !== null) {
            this.generatedReply = newReply;
            this.showGeneratedReply();
            this.showStatus('Reply updated!', 'success');
            this.updateStatus('success');
        }
    }

    showGeneratedReply() {
        document.getElementById('generatedReply').textContent = this.generatedReply;
        document.getElementById('generatedSection').style.display = 'block';
        document.getElementById('regenerateBtn').disabled = false;
        document.getElementById('insertBtn').disabled = false;
        document.getElementById('copyBtn').disabled = false;
        document.getElementById('editBtn').disabled = false;
    }

    showLoading(message) {
        document.getElementById('loadingText').textContent = message;
        document.getElementById('loadingOverlay').style.display = 'flex';
    }

    hideLoading() {
        document.getElementById('loadingOverlay').style.display = 'none';
    }

    showStatus(message, type = 'info') {
        const container = document.getElementById('statusContainer');
        const statusDiv = document.createElement('div');
        statusDiv.className = `status ${type}`;
        statusDiv.innerHTML = `<i class="fas fa-info-circle"></i> ${message}`;
        
        container.appendChild(statusDiv);
        
        setTimeout(() => {
            statusDiv.remove();
        }, 5000);
    }

    showError(message) {
        const container = document.getElementById('errorContainer');
        const errorDiv = document.createElement('div');
        errorDiv.className = 'status error';
        errorDiv.innerHTML = `<i class="fas fa-exclamation-triangle"></i> ${message}`;
        
        container.appendChild(errorDiv);
        
        setTimeout(() => {
            errorDiv.remove();
        }, 10000);
    }

    showInstructions() {
        const container = document.getElementById('statusContainer');
        const instructionsDiv = document.createElement('div');
        instructionsDiv.className = 'status info';
        instructionsDiv.innerHTML = `
            <h4><i class="fas fa-info-circle"></i> How to use this add-in:</h4>
            <ol>
                <li>Open an email in Outlook</li>
                <li>Click the "AI Reply Generator" button in the ribbon</li>
                <li>Select your preferred tone</li>
                <li>Click "Generate Reply"</li>
                <li>Click "Insert Reply" to add it to your email</li>
            </ol>
        `;
        
        container.appendChild(instructionsDiv);
    }

    updateUI() {
        // Update any UI elements that need initialization
        this.updateThemeUI();
        this.updateVoiceUI();
        this.updateStatus('ready');
    }

    // API Service Methods
    async callDifyAPI(prompt, content) {
        const API_URL = 'https://agent-api.arabic.ai/v1/chat-messages';
        const API_KEY = 'app-NWp9XQRsMvgU5HnRpwdCEISg';
        
        const requestBody = {
            inputs: {},
            query: prompt + '\n\nEmail content:\n' + content,
            response_mode: "blocking",
            user: "user"
        };

        const response = await fetch(API_URL, {
            method: 'POST',
            headers: {
                'Authorization': `Bearer ${API_KEY}`,
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(requestBody)
        });

        if (!response.ok) {
            throw new Error(`API request failed: ${response.status}`);
        }

        const data = await response.json();
        return data.answer || 'No response generated';
    }

    getPromptForTone(tone) {
        const prompts = {
            professional: "You are a professional email communication expert. Generate a well-structured, business-appropriate email reply that is courteous, clear, and professional. Use formal language and maintain a respectful tone.",
            friendly: "Generate a warm, friendly email reply while maintaining professionalism. Use a conversational tone that builds rapport and shows genuine interest in the conversation.",
            short: "Generate a brief, professional email reply that gets straight to the point. Keep it concise and actionable while maintaining politeness.",
            funny: "Generate a light-hearted but professional email reply that includes appropriate humor. Keep it workplace-appropriate and ensure the humor enhances rather than detracts from the message."
        };
        
        return prompts[tone] || prompts.professional;
    }

    handleFileUpload(file) {
        const reader = new FileReader();
        reader.onload = (e) => {
            const content = e.target.result;
            this.emailContext.content = content;
            this.showStatus('File uploaded successfully!', 'success');
            this.updateEmailContext();
            this.updateStatus('success');
        };
        reader.readAsText(file);
    }

    async loadEmailContext() {
        try {
            this.updateStatus('loading');
            const item = Office.context.mailbox.item;
            
            this.emailContext = {
                sender: item.from.displayName || item.from.emailAddress,
                subject: item.subject,
                date: item.dateTimeCreated.toLocaleString(),
                content: ''
            };

            // Get email body
            item.body.getAsync(Office.CoercionType.Text, (result) => {
                if (result.status === Office.AsyncResultStatus.Succeeded) {
                    this.emailContext.content = result.value;
                    this.updateEmailContext();
                    this.updateStatus('ready');
                } else {
                    this.showError('Failed to load email content');
                    this.updateStatus('error');
                }
            });

        } catch (error) {
            console.error('Error loading email context:', error);
            this.updateStatus('error');
        }
    }

    updateEmailContext() {
        document.getElementById('sender').textContent = this.emailContext.sender || 'Unknown';
        document.getElementById('subject').textContent = this.emailContext.subject || 'No subject';
        document.getElementById('date').textContent = this.emailContext.date || 'Unknown date';
    }

    async analyzeSentiment(text) {
        try {
            const prompt = `Analyze the sentiment of this email and return only one word: positive, negative, or neutral. Email: ${text}`;
            const response = await this.callDifyAPI(prompt, text);
            return response.toLowerCase().trim();
        } catch (error) {
            console.error('Sentiment analysis failed:', error);
            return 'neutral';
        }
    }

    getAdvancedPrompt(tone, template, language, sentiment, context) {
        const languageInstructions = {
            'en': 'Write in English',
            'ar': 'اكتب باللغة العربية',
            'es': 'Escribe en español',
            'fr': 'Écrivez en français',
            'de': 'Schreiben Sie auf Deutsch'
        };

        const templatePrompts = {
            'general': 'Generate a general business email reply',
            'sales': 'Generate a sales-focused email reply that is persuasive and professional',
            'support': 'Generate a customer support email reply that is helpful and empathetic',
            'hr': 'Generate an HR email reply that is professional and compliant',
            'marketing': 'Generate a marketing email reply that is engaging and promotional',
            'legal': 'Generate a legal email reply that is formal and precise'
        };

        const sentimentPrompts = {
            'positive': 'The original email has a positive tone, maintain this positivity',
            'negative': 'The original email has a negative tone, address concerns empathetically',
            'neutral': 'The original email has a neutral tone, maintain professionalism'
        };

        const contextPrompt = context ? `\n\nPrevious conversation context:\n${context}` : '';

        return `
            ${languageInstructions[language] || 'Write in English'}
            
            ${templatePrompts[template] || templatePrompts['general']}
            
            Tone: ${tone}
            ${sentimentPrompts[sentiment] || sentimentPrompts['neutral']}
            
            ${contextPrompt}
            
            Generate a well-structured, appropriate email reply that matches the tone and template requirements.
        `;
    }

    getConversationContext() {
        if (this.conversationHistory.length === 0) return '';
        
        const recentHistory = this.conversationHistory.slice(-3); // Last 3 conversations
        return recentHistory.map(conv => 
            `Previous: ${conv.original}\nReply: ${conv.reply}\nTone: ${conv.tone}`
        ).join('\n\n');
    }

    addToConversationHistory(original, reply, tone) {
        this.conversationHistory.push({
            original: original.substring(0, 200), // Limit length
            reply: reply.substring(0, 200),
            tone: tone,
            timestamp: new Date().toISOString()
        });
        
        // Keep only last 10 conversations
        if (this.conversationHistory.length > 10) {
            this.conversationHistory = this.conversationHistory.slice(-10);
        }
    }
}

// Initialize the add-in
document.addEventListener('DOMContentLoaded', () => {
    new OutlookAddin();
}); 