/**
 * Generate a complete PPTX presentation using OpenAI and the temple template
 * 
 * Usage:
 *   npm run generate "Your topic here" 8
 */

import { Presenton, LLMCompletionFunction } from '../dist';
import OpenAI from 'openai';
import * as path from 'path';
import 'dotenv/config';

// Get topic and slide count from command line arguments
const topic = process.argv[2] || 'The Future of Artificial Intelligence';
const slideCount = parseInt(process.argv[3]) || 8;

// OpenAI API key from environment variable
const OPENAI_API_KEY = process.env.OPENAI_API_KEY;

if (!OPENAI_API_KEY) {
  console.error(' Error: OPENAI_API_KEY environment variable is required');
  process.exit(1);
}

// Initialize OpenAI client
const openai = new OpenAI({ apiKey: OPENAI_API_KEY });

// Create LLM completion function for OpenAI
const llmCompletion: LLMCompletionFunction = async (messages, options) => {
  try {
    console.log(` → Calling OpenAI (${messages.length} messages)...`);

    const response = await openai.chat.completions.create({
      model: 'gpt-4-turbo-preview', // or 'gpt-4', 'gpt-3.5-turbo'
      messages: messages.map(m => ({
        role: m.role,
        content: m.content,
      })),
      temperature: options?.temperature || 0.7,
      max_tokens: options?.maxTokens || 4096,
      response_format: options?.responseFormat === 'json'
        ? { type: 'json_object' }
        : undefined,
    });

    const content = response.choices[0]?.message?.content || '';
    console.log(` ✓ OpenAI responded (${content.length} chars)`);

    return content;
  } catch (error: any) {
    console.error(' OpenAI API error:', error.message);
    throw error;
  }
};

async function main() {

  try {
    // Initialize Presenton with OpenAI
    console.log(' Initializing Presenton...');
    const presenton = new Presenton({
      llmCompletion,
      tempDir: './examples/results/temp',
      openaiApiKey: OPENAI_API_KEY, // Enable image generation
      iconsJsonPath: './src/icons.json',
    });

    // Load the temple template
    const templatePath = path.resolve('./examples/results/temple-template.json');
    const template = presenton.loadTemplate(templatePath);
    console.log(` ✓ Template loaded: ${template.name} (${template.slides.length} layouts)\n`);

    // Generate presentation using OpenAI
    console.log('== Generating presentation with OpenAI...');

    const presentation = await presenton.generatePresentation(
      template,
      topic,
      slideCount,
      {
        language: 'English',
        tone: 'professional',
        verbosity: 'standard',
        instructions: 'Create engaging and informative slides with clear, concise content.',
      }
    );

    console.log(`\n Presentation generated: "${presentation.metadata.title}"`);
    console.log(`   Slides created: ${presentation.slides.length}\n`);

    // Export to PPTX
    console.log(' Exporting to PowerPoint...');

    // Generate unique filename with timestamp to avoid file locking issues
    const timestamp = new Date().toISOString().replace(/[:.]/g, '-').split('T')[0];
    const timeStr = new Date().toISOString().split('T')[1].substring(0, 8).replace(/:/g, '-');
    const filename = `presentation_${timestamp}_${timeStr}.pptx`;
    const outputPath = path.resolve('./examples/results', filename);

    await presenton.exportPresentation(
      presentation,
      'pptx',
      outputPath
    );

    console.log(`\nSUCCESS!!!`);

    console.log(`\n You can now open the file in PowerPoint!`);

  } catch (error: any) {
    console.error('\n Error generating presentation:', error.message);
    console.error(error.stack);
    process.exit(1);
  }
}

main();


