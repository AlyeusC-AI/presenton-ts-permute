/**
 * Parse the temple.pptx file and save as JSON template
 */

import { Presenton } from '../dist';
import * as fs from 'fs';
import * as path from 'path';

// Mock LLM - not needed for template parsing but required for constructor
const mockLLM = async () => '';

async function main() {
  console.log(' Parsing temple.pptx template...\n');

  const presenton = new Presenton({
    llmCompletion: mockLLM,
    tempDir: './examples/results/temp',
  });

  try {
    // Parse the temple.pptx file
    const templatePath = path.resolve('./examples/deck/ai.pptx');
    console.log(` Input: ${templatePath}`);

    if (!fs.existsSync(templatePath)) {
      throw new Error(`Template file not found: ${templatePath}`);
    }

    // Create template
    const template = await presenton.createTemplate(templatePath);

    console.log('\n Template parsed successfully!\n');

    console.log('\n Layout Details:');
    template.slides.forEach((slide, idx) => {
      console.log(`   ${idx + 1}. ${slide.layout} (${slide.elements.length} elements)`);
    });

    // Save template to results folder - ONLY ONE FILE
    const outputPath = path.resolve('./examples/results/temple-template.json');
    presenton.saveTemplate(template, outputPath);

    console.log(`\n Template saved to: ${outputPath}`);

  } catch (error: any) {
    console.error('\n Error:', error.message);
    console.error(error.stack);
    process.exit(1);
  }
}

main();