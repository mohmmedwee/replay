import * as microsoftTeams from '@microsoft/teams-js';
import apiService from '../../utils/apiService.js';
import { getTeamsPromptForTone } from '../../utils/promptTemplates.js';

class PersonalTab {
    constructor() {
        this.currentUser = null;
        this.conversationHistory = [];
        this.settings = this.loadSettings();
        this.isLoading = false;
        
        this.init();
    }

    async init() {
        try {
            // Initialize Teams SDK
            await this.initializeTeams();
            
            // Set up event listeners
            this.setupEventListeners();
            
            // Load user information
            await this.loadUserInfo();
            
            // Load conversation history
            this.loadConversationHistory();
            
            // Apply settings
            this.applySettings();
            
        } catch (error) {
            console.error('Initialization error:', error);
            this.showError('Failed to initialize the app');
        }
    }

    async initializeTeams() {
        return new Promise((resolve, reject) => {
            microsoftTeams.initialize(() => {
                microsoftTeams.getContext((context) => {
                    this.teamsContext = context;
                    resolve();
                });
            });
        });
    }

    setupEventListeners() {
        // Generate reply button
        document.getElementById('generate-reply-btn').addEventListener('click', () => {
            this.generateReply();
        });

        // Regenerate button
        document.getElementById('regenerate-btn').addEventListener('click', () => {
            this.generateReply();
        });

        // Copy reply button
        document.getElementById('copy-reply-btn').addEventListener('click', () => {
            this.copyToClipboard();
        });

        // Send to chat button
        document.getElementById('send-to-chat-btn').addEventListener('click', () => {
            this.sendToChat();
        });

        // Generate bulk replies button
        document.getElementById('generate-bulk-replies-btn').addEventListener('click', () => {
            this.generateBulkReplies();
        });

        // Template buttons
        document.querySelectorAll('.template-btn').forEach(btn => {
            btn.addEventListener('click', (e) => {
                this.useTemplate(e.target.dataset.template);
            });
        });

        // Settings changes
        document.getElementById('default-tone').addEventListener('change', (e) => {
            this.updateSetting('defaultTone', e.target.value);
        });

        document.getElementById('auto-save').addEventListener('change', (e) => {
            this.updateSetting('autoSave', e.target.checked);
        });

        document.getElementById('notifications').addEventListener('change', (e) => {
            this.updateSetting('notifications', e.target.checked);
        });

        // Tone selection change
        document.querySelectorAll('input[name="tone"]').forEach(radio => {
            radio.addEventListener('change', () => {
                if (document.getElementById('generated-reply').value) {
                    this.generateReply(); // Regenerate with new tone
                }
            });
        });
    }

    async loadUserInfo() {
        try {
            if (this.teamsContext && this.teamsContext.userPrincipalName) {
                this.currentUser = {
                    name: this.teamsContext.userName || 'Unknown User',
                    email: this.teamsContext.userPrincipalName,
                    id: this.teamsContext.userObjectId
                };
                
                document.getElementById('user-name').textContent = this.currentUser.name;
            } else {
                document.getElementById('user-name').textContent = 'Guest User';
            }
        } catch (error) {
            console.error('Error loading user info:', error);
            document.getElementById('user-name').textContent = 'Unknown User';
        }
    }

    async generateReply() {
        const messageInput = document.getElementById('message-input').value.trim();
        
        if (!messageInput) {
            this.showError('Please enter a message or context to generate a reply');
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

            // Get selected tone
            const selectedTone = document.querySelector('input[name="tone"]:checked').value;
            
            // Create prompt for the selected tone
            const prompt = getTeamsPromptForTone(selectedTone, messageInput);
            
            // Generate reply using API
            const reply = await apiService.generateReply(prompt, selectedTone, messageInput);
            
            this.showGeneratedContent(reply);
            this.saveToHistory(messageInput, reply, selectedTone);
            this.showSuccess('Reply generated successfully');
            
        } catch (error) {
            console.error('Error generating reply:', error);
            this.showError(error.message || 'Failed to generate reply');
        } finally {
            this.setLoading(false);
        }
    }

    async generateBulkReplies() {
        const bulkMessages = document.getElementById('bulk-messages').value.trim();
        
        if (!bulkMessages) {
            this.showError('Please enter messages to generate bulk replies');
            return;
        }

        if (this.isLoading) {
            this.showError('Already processing. Please wait.');
            return;
        }

        try {
            this.setLoading(true, 'Generating bulk replies...');
            this.hideError();

            const messages = bulkMessages.split('\n').filter(msg => msg.trim());
            const selectedTone = document.querySelector('input[name="tone"]:checked').value;
            const results = [];

            for (let i = 0; i < messages.length; i++) {
                const message = messages[i].trim();
                if (message) {
                    try {
                        const prompt = getTeamsPromptForTone(selectedTone, message);
                        const reply = await apiService.generateReply(prompt, selectedTone, message);
                        results.push({ original: message, reply, tone: selectedTone });
                    } catch (error) {
                        results.push({ original: message, reply: 'Error generating reply', tone: selectedTone, error: true });
                    }
                }
            }

            this.showBulkResults(results);
            this.showSuccess(`Generated ${results.length} replies`);
            
        } catch (error) {
            console.error('Error generating bulk replies:', error);
            this.showError(error.message || 'Failed to generate bulk replies');
        } finally {
            this.setLoading(false);
        }
    }

    useTemplate(templateType) {
        const templates = {
            'meeting-accept': 'I would be happy to attend the meeting. Please let me know if there\'s anything I should prepare in advance.',
            'meeting-decline': 'Thank you for the invitation, but I\'m unable to attend the meeting due to a prior commitment. Please let me know if there\'s anything I can contribute beforehand.',
            'meeting-reschedule': 'I need to reschedule our meeting. Could we find an alternative time that works for everyone?',
            'project-update': 'Here\'s a quick update on the project progress. We\'re on track and should meet our deadline.',
            'deadline-extension': 'I\'m requesting an extension for the deadline. We\'ve encountered some challenges that require additional time.',
            'status-report': 'Here\'s the current status of the project. We\'ve made good progress and are addressing the remaining items.',
            'thank-you': 'Thank you for your help and support. I really appreciate it!',
            'follow-up': 'I wanted to follow up on our previous conversation. Do you have any updates or additional information?',
            'clarification': 'I need some clarification on this. Could you please provide more details or context?'
        };

        const template = templates[templateType];
        if (template) {
            document.getElementById('message-input').value = template;
            this.showSuccess('Template applied successfully');
        }
    }

    showGeneratedContent(reply) {
        const section = document.getElementById('generated-section');
        const textarea = document.getElementById('generated-reply');
        const regenerateBtn = document.getElementById('regenerate-btn');
        
        textarea.value = reply;
        section.style.display = 'block';
        regenerateBtn.style.display = 'inline-flex';
        section.classList.add('fade-in');
    }

    hideGeneratedContent() {
        const section = document.getElementById('generated-section');
        section.style.display = 'none';
        section.classList.remove('fade-in');
    }

    showBulkResults(results) {
        const section = document.getElementById('bulk-results');
        const list = document.getElementById('bulk-replies-list');
        
        list.innerHTML = '';
        
        results.forEach((result, index) => {
            const item = document.createElement('div');
            item.className = 'bulk-reply-item';
            item.innerHTML = `
                <h4>Message ${index + 1}</h4>
                <p><strong>Original:</strong> ${result.original}</p>
                <div class="reply-text">${result.error ? '<span style="color: red;">Error: ' + result.reply + '</span>' : result.reply}</div>
                <button class="btn btn-secondary" onclick="copyText('${result.reply.replace(/'/g, "\\'")}')">Copy</button>
            `;
            list.appendChild(item);
        });
        
        section.style.display = 'block';
        section.classList.add('slide-up');
    }

    async copyToClipboard() {
        const reply = document.getElementById('generated-reply').value;
        
        try {
            await navigator.clipboard.writeText(reply);
            this.showSuccess('Reply copied to clipboard');
        } catch (error) {
            console.error('Error copying to clipboard:', error);
            this.showError('Failed to copy to clipboard');
        }
    }

    async sendToChat() {
        const reply = document.getElementById('generated-reply').value;
        
        try {
            // Use Teams SDK to send message
            microsoftTeams.executeDeepLink(`https://teams.microsoft.com/l/chat/0/0?users=&message=${encodeURIComponent(reply)}`);
            this.showSuccess('Opening chat to send message');
        } catch (error) {
            console.error('Error sending to chat:', error);
            this.showError('Failed to open chat');
        }
    }

    saveToHistory(original, reply, tone) {
        if (!this.settings.autoSave) return;

        const historyItem = {
            id: Date.now(),
            original,
            reply,
            tone,
            timestamp: new Date().toISOString(),
            user: this.currentUser?.name || 'Unknown'
        };

        this.conversationHistory.unshift(historyItem);
        
        // Keep only last 50 items
        if (this.conversationHistory.length > 50) {
            this.conversationHistory = this.conversationHistory.slice(0, 50);
        }

        this.saveConversationHistory();
        this.updateConversationList();
    }

    loadConversationHistory() {
        try {
            const saved = localStorage.getItem('teams-conversation-history');
            if (saved) {
                this.conversationHistory = JSON.parse(saved);
            }
        } catch (error) {
            console.error('Error loading conversation history:', error);
            this.conversationHistory = [];
        }
    }

    saveConversationHistory() {
        try {
            localStorage.setItem('teams-conversation-history', JSON.stringify(this.conversationHistory));
        } catch (error) {
            console.error('Error saving conversation history:', error);
        }
    }

    updateConversationList() {
        const list = document.getElementById('conversation-list');
        
        if (this.conversationHistory.length === 0) {
            list.innerHTML = `
                <div class="empty-state">
                    <span class="empty-icon">💬</span>
                    <p>No recent conversations</p>
                    <small>Your conversation history will appear here</small>
                </div>
            `;
            return;
        }

        list.innerHTML = this.conversationHistory.slice(0, 10).map(item => `
            <div class="conversation-item" onclick="loadFromHistory('${item.id}')">
                <div class="conversation-header">
                    <span class="conversation-tone">${item.tone}</span>
                    <span class="conversation-date">${new Date(item.timestamp).toLocaleDateString()}</span>
                </div>
                <div class="conversation-preview">${item.original.substring(0, 100)}${item.original.length > 100 ? '...' : ''}</div>
            </div>
        `).join('');
    }

    loadFromHistory(id) {
        const item = this.conversationHistory.find(h => h.id == id);
        if (item) {
            document.getElementById('message-input').value = item.original;
            document.querySelector(`input[name="tone"][value="${item.tone}"]`).checked = true;
            this.showGeneratedContent(item.reply);
            this.showSuccess('Loaded from history');
        }
    }

    loadSettings() {
        try {
            const saved = localStorage.getItem('teams-app-settings');
            return saved ? JSON.parse(saved) : {
                defaultTone: 'professional',
                autoSave: true,
                notifications: true
            };
        } catch (error) {
            console.error('Error loading settings:', error);
            return {
                defaultTone: 'professional',
                autoSave: true,
                notifications: true
            };
        }
    }

    saveSettings() {
        try {
            localStorage.setItem('teams-app-settings', JSON.stringify(this.settings));
        } catch (error) {
            console.error('Error saving settings:', error);
        }
    }

    updateSetting(key, value) {
        this.settings[key] = value;
        this.saveSettings();
        this.applySettings();
    }

    applySettings() {
        // Apply default tone
        document.querySelector(`input[name="tone"][value="${this.settings.defaultTone}"]`).checked = true;
        
        // Apply other settings
        document.getElementById('default-tone').value = this.settings.defaultTone;
        document.getElementById('auto-save').checked = this.settings.autoSave;
        document.getElementById('notifications').checked = this.settings.notifications;
    }

    setLoading(loading, message = 'Processing...') {
        this.isLoading = loading;
        const overlay = document.getElementById('loading-overlay');
        const loadingText = document.getElementById('loading-text');
        const generateBtn = document.getElementById('generate-reply-btn');
        const bulkBtn = document.getElementById('generate-bulk-replies-btn');
        
        if (loading) {
            loadingText.textContent = message;
            overlay.style.display = 'flex';
            generateBtn.disabled = true;
            bulkBtn.disabled = true;
        } else {
            overlay.style.display = 'none';
            generateBtn.disabled = false;
            bulkBtn.disabled = false;
        }
    }

    showError(message) {
        const errorElement = document.getElementById('error-message');
        const errorText = document.getElementById('error-text');
        
        errorText.textContent = message;
        errorElement.style.display = 'block';
        errorElement.classList.add('fade-in');
        
        // Auto-hide error after 5 seconds
        setTimeout(() => {
            this.hideError();
        }, 5000);
    }

    hideError() {
        const errorElement = document.getElementById('error-message');
        errorElement.style.display = 'none';
        errorElement.classList.remove('fade-in');
    }

    showSuccess(message) {
        const successElement = document.getElementById('success-message');
        const successText = document.getElementById('success-text');
        
        successText.textContent = message;
        successElement.style.display = 'block';
        successElement.classList.add('fade-in');
        
        // Auto-hide success after 3 seconds
        setTimeout(() => {
            this.hideSuccess();
        }, 3000);
    }

    hideSuccess() {
        const successElement = document.getElementById('success-message');
        successElement.style.display = 'none';
        successElement.classList.remove('fade-in');
    }
}

// Global functions for template usage
window.copyText = function(text) {
    navigator.clipboard.writeText(text).then(() => {
        // Show success message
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
        successDiv.textContent = 'Copied to clipboard!';
        
        document.body.appendChild(successDiv);
        
        setTimeout(() => {
            successDiv.remove();
        }, 2000);
    });
};

window.loadFromHistory = function(id) {
    if (window.personalTab) {
        window.personalTab.loadFromHistory(id);
    }
};

// Initialize the personal tab when the page loads
microsoftTeams.initialize(() => {
    window.personalTab = new PersonalTab();
}); 