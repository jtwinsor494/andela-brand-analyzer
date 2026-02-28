const fs = require('fs');
const path = require('path');
const Anthropic = require('@anthropic-ai/sdk');

const frameworkPrompt = fs.readFileSync(path.join(__dirname, 'framework-prompt.md'), 'utf-8');

async function* analyze(inputText, options = {}) {
  if (!process.env.ANTHROPIC_API_KEY) {
    throw new Error('ANTHROPIC_API_KEY environment variable is not set');
  }

  const client = new Anthropic({ apiKey: process.env.ANTHROPIC_API_KEY.trim() });

  const userMessage = options.includeRewrite
    ? `Analyze this text using the full framework. Include line-by-line rewrites and score delta.\n\n---\n\n${inputText}`
    : `Analyze this text using the full framework. Skip the detailed rewrite section.\n\n---\n\n${inputText}`;

  const stream = client.messages.stream({
    model: 'claude-sonnet-4-20250514',
    max_tokens: 8000,
    system: frameworkPrompt,
    messages: [{ role: 'user', content: userMessage }]
  });

  for await (const event of stream) {
    if (event.type === 'content_block_delta' && event.delta.type === 'text_delta') {
      yield event.delta.text;
    }
  }
}

module.exports = { analyze };
