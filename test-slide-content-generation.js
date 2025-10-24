// Test slide content generation with proper schema
const { Presenton } = require('./dist/index.js');
const OpenAI = require('openai');
require('dotenv').config();

async function testSlideContentGeneration() {
  console.log(' Testing Slide Content Generation\n');

  const OPENAI_API_KEY = process.env.OPENAI_API_KEY;
  if (!OPENAI_API_KEY) {
    throw new Error('OPENAI_API_KEY environment variable is required');
  }

  const openai = new OpenAI({ apiKey: OPENAI_API_KEY });

  const llmCompletion = async (messages, options = {}) => {
    try {
      console.log(`  → Calling OpenAI (${messages.length} messages)...`);
      const response = await openai.chat.completions.create({
        model: options.model || 'gpt-4-turbo-preview',
        messages: messages.map(msg => ({
          role: msg.role,
          content: msg.content
        })),
        temperature: options.temperature || 0.7,
        max_tokens: options.maxTokens || 1000,
        response_format: options.responseFormat === 'json' ? { type: 'json_object' } : undefined
      });

      const content = response.choices[0]?.message?.content || '';
      console.log(`  ✓ OpenAI responded (${content.length} chars)`);
      return content;
    } catch (error) {
      console.error('OpenAI API Error:', error);
      throw error;
    }
  };

  const presenton = new Presenton({ llmCompletion });

  try {
    // Load template
    console.log(' Loading template...');
    const template = presenton.loadTemplate('./examples/results/temple-template.json');
    console.log(`✓ Template loaded: ${template.name}\n`);

    // Generate presentation
    console.log(' Generating presentation...');
    const presentation = await presenton.generatePresentation(
      template,
      'Introduction to Machine Learning',
      1,
      { language: 'English', tone: 'professional' }
    );

    console.log(`\n Presentation generated!`);
    console.log(`   Title: "${presentation.metadata.title}"`);
    console.log(`   Slides: ${presentation.slides.length}\n`);

    // Check slide content
    console.log(' Slide Content Analysis:');
    const slide = presentation.slides[0];
    const content = slide.content;

    console.log('\nGenerated content fields:');
    Object.entries(content).forEach(([key, value]) => {
      const isString = typeof value === 'string';
      const hasContent = isString && value.trim().length > 0;
      const status = hasContent ? ' GOOD' : ' EMPTY';
      console.log(`   ${key}: ${status}`);
      if (hasContent) {
        console.log(`     Value: "${value.substring(0, 60)}${value.length > 60 ? '...' : ''}"`);
      }
    });

    // Check if we have the expected fields
    const expectedFields = ['title', 'body', 'subtitle', 'image_prompt', 'icon_query'];
    const hasExpectedFields = expectedFields.every(field =>
      content[field] && typeof content[field] === 'string' && content[field].trim().length > 0
    );

    if (hasExpectedFields) {
      console.log('\n SUCCESS! All expected content fields are properly generated!');
    } else {
      console.log('\n Some expected fields are missing or empty');
    }

    // Export to PPTX to test the actual fix
    console.log('\n Exporting to PPTX...');
    await presenton.exportPresentation(presentation, 'pptx', './test-slide-content-generation.pptx');
    console.log('✓ Presentation exported successfully\n');

    console.log(' Slide content generation test completed!');
    console.log(' Check the generated PPTX file to verify all content is properly displayed.');

  } catch (error) {
    console.error(' Test failed:', error.message);
    console.error('Stack:', error.stack);
  }
}

testSlideContentGeneration();
