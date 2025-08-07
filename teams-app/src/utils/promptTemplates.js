export const TEAMS_PROMPT_TEMPLATES = {
  professional: `You are a professional Microsoft Teams communication expert. Generate a well-structured, business-appropriate Teams message reply that is:
- Polite and respectful
- Clear and concise
- Professional in tone
- Addresses the key points from the conversation
- Suitable for workplace communication
- Uses appropriate Teams messaging style

Please generate a professional Teams message reply for the following conversation:`,
  
  friendly: `Generate a warm, friendly Teams reply while maintaining workplace professionalism. The reply should be:
- Warm and approachable
- Professional but not overly formal
- Engaging and personable
- Clear and helpful
- Suitable for Teams workplace communication
- Uses appropriate Teams messaging style

Please generate a friendly Teams reply for the following conversation:`,
  
  short: `Generate a brief, professional Teams message reply that is:
- Concise and to the point
- Professional in tone
- Addresses the main points efficiently
- Clear and actionable
- Appropriate for quick responses in Teams
- Uses appropriate Teams messaging style

Please generate a short Teams reply for the following conversation:`,
  
  funny: `Generate a light-hearted but workplace-appropriate Teams reply that is:
- Humorous but workplace-appropriate
- Professional in content
- Engaging and memorable
- Clear and helpful
- Suitable for Teams workplace communication
- Uses appropriate Teams messaging style

Please generate a light-hearted Teams reply for the following conversation:`
};

export const TEAMS_SUMMARIZE_PROMPT = `Please provide a concise summary of the following Microsoft Teams conversation, highlighting:
- Main topic or purpose
- Key points discussed
- Any action items or decisions made
- Important details or context
- Participants involved (if relevant)

Teams conversation to summarize:`;

export const getTeamsPromptForTone = (tone, conversationContext) => {
  const template = TEAMS_PROMPT_TEMPLATES[tone] || TEAMS_PROMPT_TEMPLATES.professional;
  return `${template}

Conversation Context: ${conversationContext || 'No context available'}

Please generate the Teams reply:`;
};

export const getTeamsHelpPrompt = () => {
  return `You are a helpful assistant for the AI Reply Generator Teams app. Provide a brief, friendly explanation of how to use the app:

The AI Reply Generator helps you create intelligent message replies in Microsoft Teams with different tones:
- Professional: Formal, business-appropriate responses
- Friendly: Warm, approachable responses
- Short: Concise, to-the-point responses
- Funny: Light-hearted, workplace-appropriate responses

To use the app:
1. Type "@AI Reply Generator" in any Teams chat
2. Select "Generate Reply" or "Summarize"
3. Choose your preferred tone
4. Get your AI-generated response

You can also use the personal tab for advanced features like conversation history and bulk reply generation.`;
}; 