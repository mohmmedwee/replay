export const PROMPT_TEMPLATES = {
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

export const SUMMARIZE_PROMPT = `Please provide a concise summary of the following email, highlighting:
- Main topic or purpose
- Key points or requests
- Any action items or deadlines
- Important details or context

Email to summarize:`;

export const getPromptForTone = (tone, emailContent) => {
  const template = PROMPT_TEMPLATES[tone] || PROMPT_TEMPLATES.professional;
  return `${template}

Email Subject: ${emailContent.subject || 'No subject'}
Email From: ${emailContent.sender || 'Unknown sender'}
Email Content:
${emailContent.body || 'No content'}

Please generate the reply:`;
}; 