/**
 * Main Presenton library class
 */

import * as fs from 'fs';
import * as path from 'path';
import { TemplateParser } from './template-parser';
import { PresentationGenerator } from './presentation-generator';
import { PresentationExporter } from './presentation-exporter';
import { ImageGenerator } from './image-generator';
import {
  PresentonConfig,
  PresentationTemplate,
  GeneratedPresentation,
  ExportOptions,
} from './types';

/**
 * Presenton - AI-powered presentation generation library
 * 
 * This library provides three core functions:
 * 1. createTemplate() - Convert PPTX to reusable template
 * 2. generatePresentation() - Generate presentation from template + content
 * 3. exportPresentation() - Export to PPTX or PDF
 */
export class Presenton {
  private templateParser: TemplateParser;
  private presentationGenerator: PresentationGenerator;
  private presentationExporter: PresentationExporter;
  private imageGenerator?: ImageGenerator;
  private tempDir: string;

  /**
   * Initialize Presenton with LLM completion function
   * 
   * @param config Configuration object with LLM completion function
   */
  constructor(config: PresentonConfig) {
    if (!config.llmCompletion) {
      throw new Error('LLM completion function is required');
    }

    this.tempDir = config.tempDir || './temp';

    // Ensure temp directory exists
    if (!fs.existsSync(this.tempDir)) {
      fs.mkdirSync(this.tempDir, { recursive: true });
    }

    // Initialize ImageGenerator if OpenAI API key is provided
    if (config.openaiApiKey) {
      this.imageGenerator = new ImageGenerator({
        openaiApiKey: config.openaiApiKey,
        outputDir: path.join(this.tempDir, 'images'),
      });
    }

    this.templateParser = new TemplateParser();
    this.presentationGenerator = new PresentationGenerator(
      config.llmCompletion,
      config.iconsJsonPath,
      this.imageGenerator
    );
    this.presentationExporter = new PresentationExporter(this.tempDir);
  }

  /**
   * Create a reusable template from a PowerPoint deck
   * 
   * This function parses a PPTX file and extracts its structure, layouts,
   * styles, and formatting into a JSON template that can be reused for
   * generating multiple presentations.
   * 
   * @param deckPath Path to the PowerPoint (.pptx) file
   * @returns Promise resolving to PresentationTemplate
   * 
   * @example
   * ```typescript
   * const template = await presenton.createTemplate('./my-template.pptx');
   * console.log(`Created template with ${template.slides.length} slide layouts`);
   * ```
   */
  async createTemplate(deckPath: string): Promise<PresentationTemplate> {
    if (!fs.existsSync(deckPath)) {
      throw new Error(`Template file not found: ${deckPath}`);
    }

    if (!deckPath.toLowerCase().endsWith('.pptx')) {
      throw new Error('Template file must be a .pptx file');
    }

    console.log(`Parsing template from: ${deckPath}`);
    const template = await this.templateParser.parseTemplate(deckPath);

    console.log(`✓ Template created with ${template.slides.length} slide layouts`);
    console.log(`  Fonts detected: ${template.theme.fonts.title}, ${template.theme.fonts.body}`);

    return template;
  }

  /**
   * Generate a presentation using a template and text content
   * 
   * This function uses the LLM to:
   * 1. Analyze the input content and determine optimal slides
   * 2. Create a structured outline matching the slide count
   * 3. Match each slide to the best template layout
   * 4. Fill in content while maintaining narrative coherence
   * 
   * @param template The template created by createTemplate()
   * @param content Text content/outline for the presentation
   * @param slideCount Number of slides to generate
   * @param options Optional generation parameters
   * @returns Promise resolving to GeneratedPresentation
   * 
   * @example
   * ```typescript
   * const presentation = await presenton.generatePresentation(
   *   template,
   *   'Introduction to Machine Learning: covering basics, algorithms, and applications',
   *   8,
   *   {
   *     language: 'English',
   *     tone: 'professional',
   *     verbosity: 'standard'
   *   }
   * );
   * ```
   */
  async generatePresentation(
    template: PresentationTemplate,
    content: string,
    slideCount: number,
    options?: {
      language?: string;
      tone?: 'casual' | 'professional' | 'funny' | 'educational' | 'sales_pitch';
      verbosity?: 'concise' | 'standard' | 'detailed';
      instructions?: string;
    }
  ): Promise<GeneratedPresentation> {
    if (!template || !template.slides || template.slides.length === 0) {
      throw new Error('Invalid template: must have at least one slide layout');
    }

    if (!content || content.trim().length === 0) {
      throw new Error('Content cannot be empty');
    }

    if (slideCount < 1) {
      throw new Error('Slide count must be at least 1');
    }

    console.log(`Generating presentation with ${slideCount} slides...`);
    console.log(`Template: ${template.name}`);
    console.log(`Language: ${options?.language || 'English'}`);
    console.log(`Tone: ${options?.tone || 'professional'}`);

    const presentation = await this.presentationGenerator.generatePresentation(
      template,
      content,
      slideCount,
      options
    );

    console.log(`✓ Presentation generated: "${presentation.metadata.title}"`);
    console.log(`  ${presentation.slides.length} slides created`);

    return presentation;
  }

  /**
   * Export a generated presentation to PPTX or PDF format
   * 
   * This function takes a generated presentation and exports it to the
   * specified format. PPTX export uses pptxgenjs, while PDF export uses
   * Puppeteer for high-quality rendering.
   * 
   * @param presentation The presentation generated by generatePresentation()
   * @param format Output format: 'pptx' or 'pdf'
   * @param outputPath Path where the file should be saved
   * @returns Promise resolving to the output file path
   * 
   * @example
   * ```typescript
   * // Export to PowerPoint
   * await presenton.exportPresentation(
   *   presentation,
   *   'pptx',
   *   './output/my-presentation.pptx'
   * );
   * 
   * // Export to PDF
   * await presenton.exportPresentation(
   *   presentation,
   *   'pdf',
   *   './output/my-presentation.pdf'
   * );
   * ```
   */
  async exportPresentation(
    presentation: GeneratedPresentation,
    format: 'pptx' | 'pdf',
    outputPath: string
  ): Promise<string> {
    if (!presentation || !presentation.slides || presentation.slides.length === 0) {
      throw new Error('Invalid presentation: must have at least one slide');
    }

    if (!['pptx', 'pdf'].includes(format)) {
      throw new Error('Format must be either "pptx" or "pdf"');
    }

    console.log(`Exporting presentation to ${format.toUpperCase()}...`);
    console.log(`Output: ${outputPath}`);

    const exportOptions: ExportOptions = {
      format,
      outputPath,
      title: presentation.metadata.title,
    };

    const result = await this.presentationExporter.exportPresentation(
      presentation,
      exportOptions
    );

    console.log(`✓ Presentation exported successfully`);
    console.log(`  File: ${result}`);

    return result;
  }

  /**
   * Save a template to a JSON file for later use
   * 
   * @param template The template to save
   * @param filePath Path where the JSON file should be saved
   */
  saveTemplate(template: PresentationTemplate, filePath: string): void {
    const json = JSON.stringify(template, null, 2);
    fs.writeFileSync(filePath, json, 'utf-8');
    console.log(`✓ Template saved to: ${filePath}`);
  }

  /**
   * Load a template from a JSON file
   * 
   * @param filePath Path to the JSON template file
   * @returns The loaded template
   */
  loadTemplate(filePath: string): PresentationTemplate {
    if (!fs.existsSync(filePath)) {
      throw new Error(`Template file not found: ${filePath}`);
    }

    const json = fs.readFileSync(filePath, 'utf-8');
    const template = JSON.parse(json) as PresentationTemplate;

    console.log(`✓ Template loaded from: ${filePath}`);
    return template;
  }

  /**
   * Save a generated presentation to JSON for later export or modification
   * 
   * @param presentation The presentation to save
   * @param filePath Path where the JSON file should be saved
   */
  savePresentation(presentation: GeneratedPresentation, filePath: string): void {
    const json = JSON.stringify(presentation, null, 2);
    fs.writeFileSync(filePath, json, 'utf-8');
    console.log(`✓ Presentation saved to: ${filePath}`);
  }

  /**
   * Load a presentation from a JSON file
   * 
   * @param filePath Path to the JSON presentation file
   * @returns The loaded presentation
   */
  loadPresentation(filePath: string): GeneratedPresentation {
    if (!fs.existsSync(filePath)) {
      throw new Error(`Presentation file not found: ${filePath}`);
    }

    const json = fs.readFileSync(filePath, 'utf-8');
    const presentation = JSON.parse(json) as GeneratedPresentation;

    console.log(`✓ Presentation loaded from: ${filePath}`);
    return presentation;
  }
}



