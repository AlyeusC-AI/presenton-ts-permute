import { v4 as uuidv4 } from 'uuid';
import { IconSelector } from './icon-selector';
import { ImageGenerator } from './image-generator';
import {
  GeneratedPresentation,
  LLMCompletionFunction,
  LLMMessage,
  PresentationOutline,
  PresentationStructure,
  PresentationTemplate,
  SlideOutline
} from './types';

export class PresentationGenerator {
  private iconSelector: IconSelector;
  private imageGenerator?: ImageGenerator;

  constructor(
    private llmCompletion: LLMCompletionFunction,
    iconsJsonPath?: string,
    imageGenerator?: ImageGenerator
  ) {
    this.iconSelector = new IconSelector(iconsJsonPath);
    this.imageGenerator = imageGenerator;
  }

  /**
   * Generate a complete presentation from topic and slide count
   * 
   * Process:
   * 1. Create outline from topic using LLM
   * 2. Match outline to template layouts
   * 3. Generate content that fits element sizes
   * 4. Return presentation ready for PPTX export
   */
  async generatePresentation(
    template: PresentationTemplate,
    topic: string,
    slideCount: number,
    options?: {
      language?: string;
      tone?: string;
      verbosity?: string;
      instructions?: string;
    }
  ): Promise<GeneratedPresentation> {
    const language = options?.language || 'English';
    const tone = options?.tone || 'professional';
    const verbosity = options?.verbosity || 'standard';

    console.log(`\n Generating presentation: "${topic}"`);
    console.log(`   Slides: ${slideCount}`);
    console.log(`   Language: ${language}, Tone: ${tone}\n`);

    // Step 1: Create outline from topic
    console.log(' Step 1/3: Creating presentation outline...');
    const outline = await this.createOutlineFromTopic(
      topic,
      slideCount,
      language,
      tone,
      options?.instructions
    );
    console.log(`   ✓ Created ${outline.slides.length} slide outlines\n`);

    // Step 2: Match outline to template layouts
    console.log(' Step 2/3: Matching slides to template layouts...');
    const matchedSlides = await this.matchSlidesToTemplates(
      outline,
      template,
      options?.instructions
    );
    console.log(`   ✓ Matched all slides to layouts\n`);

    // Step 3: Generate content that fits each template
    console.log(' Step 3/3: Generating content for each slide...');
    const slides = await this.generateSlideContents(
      matchedSlides,
      outline,
      template,
      language,
      tone,
      verbosity
    );
    console.log(`   ✓ Generated content for ${slides.length} slides\n`);

    return {
      id: uuidv4(),
      metadata: {
        title: this.extractPresentationTitle(outline),
        createdAt: new Date().toISOString(),
        slideCount: slides.length,
      },
      slides,
      template,
    };
  }

  /**
   * Step 1: Create outline from topic
   */
  private async createOutlineFromTopic(
    topic: string,
    slideCount: number,
    language: string,
    tone: string,
    instructions?: string
  ): Promise<PresentationOutline> {
    const systemPrompt = this.getOutlineSystemPrompt(tone, 'concise', instructions);
    const userPrompt = this.getOutlineUserPrompt(topic, slideCount, language);

    const messages: LLMMessage[] = [
      { role: 'system', content: systemPrompt },
      { role: 'user', content: userPrompt },
    ];

    // Generate JSON schema for the outline
    const schema = this.generateOutlineSchema(slideCount);

    const response = await this.llmCompletion(messages, {
      temperature: 0.7,
      responseFormat: 'json',
      jsonSchema: schema,
    });

    try {
      const parsed = JSON.parse(response);

      // Validate the response has the expected structure
      if (!parsed.slides || !Array.isArray(parsed.slides)) {
        console.error('Invalid outline response:', response);
        throw new Error('LLM response does not contain slides array');
      }

      if (parsed.slides.length !== slideCount) {
        console.warn(`Expected ${slideCount} slides, got ${parsed.slides.length}`);
      }

      return parsed as PresentationOutline;
    } catch (error) {
      console.error('Failed to parse outline response:', error);
      console.error('Raw response:', response);
      throw new Error(`Failed to parse outline response: ${error}`);
    }
  }

  /**
   * Step 2: Match outline slides to template layouts
   */
  private async matchSlidesToTemplates(
    outline: PresentationOutline,
    template: PresentationTemplate,
    instructions?: string
  ): Promise<PresentationStructure> {
    const systemPrompt = this.getStructureSystemPrompt();
    const userPrompt = this.getStructureUserPrompt(outline, template, instructions);

    const messages: LLMMessage[] = [
      { role: 'system', content: systemPrompt },
      { role: 'user', content: userPrompt },
    ];

    const schema = this.generateStructureSchema(outline.slides.length, template);

    const response = await this.llmCompletion(messages, {
      temperature: 0.5,
      responseFormat: 'json',
      jsonSchema: schema,
    });

    try {
      const parsed = JSON.parse(response);

      // Validate the response has the expected structure
      if (!parsed.slides || !Array.isArray(parsed.slides)) {
        console.error('Invalid structure response:', response);
        throw new Error('LLM response does not contain slides array');
      }

      // Handle slide count mismatch
      if (parsed.slides.length !== outline.slides.length) {
        console.warn(`Expected ${outline.slides.length} slides, got ${parsed.slides.length}`);

        if (parsed.slides.length > outline.slides.length) {
          // Too many slides - truncate to match outline
          console.warn(`Truncating to ${outline.slides.length} slides to match outline`);
          parsed.slides = parsed.slides.slice(0, outline.slides.length);
        } else {
          // Too few slides - pad with placeholders
          console.warn(`Adding ${outline.slides.length - parsed.slides.length} placeholder slides`);
          while (parsed.slides.length < outline.slides.length) {
            const index = parsed.slides.length;
            parsed.slides.push({
              slideNumber: index + 1,
              layoutId: template.slides[index % template.slides.length]._internal?.id || template.slides[0]._internal?.id
            });
          }
        }
      }

      return parsed as PresentationStructure;
    } catch (error) {
      console.error('Failed to parse structure response:', error);
      console.error('Raw response:', response);
      throw new Error(`Failed to parse structure response: ${error}`);
    }
  }

  /**
   * Step 3: Generate content for each slide that fits element sizes
   */
  private async generateSlideContents(
    structure: PresentationStructure,
    outline: PresentationOutline,
    template: PresentationTemplate,
    language: string,
    tone: string,
    verbosity: string
  ) {
    const slides = [];

    // Validate structure has slides
    if (!structure.slides || !Array.isArray(structure.slides)) {
      throw new Error('Invalid structure: slides array is missing');
    }

    for (let i = 0; i < structure.slides.length; i++) {
      const slideStructure = structure.slides[i];
      const slideOutline = outline.slides[i];

      // Debug: log what we got from LLM
      if (!slideStructure.layoutId) {
        console.error(`Slide ${i} structure:`, JSON.stringify(slideStructure, null, 2));
        throw new Error(`Missing layoutId in slide ${i} structure. Got: ${JSON.stringify(slideStructure)}`);
      }

      let slideTemplate = template.slides.find((s) => s._internal?.id === slideStructure.layoutId);

      // Fallback: if layout not found, cycle through available layouts
      if (!slideTemplate) {
        console.warn(`Template layout not found: ${slideStructure.layoutId}`);
        console.warn(`Available template IDs:`, template.slides.map(s => s._internal?.id));

        // Use modulo to cycle through available layouts
        const layoutIndex = i % template.slides.length;
        slideTemplate = template.slides[layoutIndex];
        console.warn(` Using fallback layout ${layoutIndex + 1}: ${slideTemplate._internal?.id}`);
      }

      console.log(`Generating content for slide ${i + 1}/${structure.slides.length}...`);
      const content = await this.generateSlideContent(
        slideOutline,
        slideTemplate,
        language,
        tone,
        verbosity
      );

      // Validate and adjust content lengths to match element constraints
      this.validateAndAdjustContentLengths(content, slideTemplate);

      // Generate actual image URLs if imageGenerator is available
      if (this.imageGenerator && content.image_prompt) {
        console.log(`   Generating images for slide ${i + 1}...`);

        // Get the actual slide template from the matched layout
        const matchedLayout = template.slides.find(slide => slide._internal?.id === structure.slides[i].layoutId);
        await this.generateImageUrls(content, slideOutline, i + 1, matchedLayout);
      }


      slides.push({
        id: uuidv4(),
        content,
        layoutId: slideStructure.layoutId,
        note: slideOutline.content,
      });
    }

    return slides;
  }

  /**
   * Generate actual image URLs based on slide content and image prompts
   * Only generates images for elements where isIcon is false
   */
  private async generateImageUrls(
    content: Record<string, any>,
    slideOutline: SlideOutline,
    slideNumber: number,
    slideTemplate: any
  ): Promise<void> {
    if (!this.imageGenerator) return;

    try {
      // Extract slide main idea from outline
      const slideMainIdea = this.extractSlideMainIdea(slideOutline);

      // Find image elements in the template to check isIcon status
      const imageElements = slideTemplate.elements?.filter((el: any) =>
        el.type === 'image'
      ) || [];

      // Skip if no actual image elements (only icons)

      // Initialize image_url field based on image_prompt type
      if (typeof content.image_prompt === 'string') {
        content.image_url = null; // Initialize as null, will be set if generation succeeds
      } else if (Array.isArray(content.image_prompt)) {
        content.image_url = []; // Initialize as empty array
      }

      // Handle single image_prompt - only generate if there's a non-icon image element
      if (typeof content.image_prompt === 'string' && imageElements.length > 0) {
        const enhancedPrompt = this.enhanceImagePromptWithSlideContext(
          content.image_prompt,
          slideMainIdea
        );

        const filename = `slide_${slideNumber}_image_1.png`;
        const elementDimensions = imageElements[0].position ? {
          width: imageElements[0].position.w,
          height: imageElements[0].position.h
        } : undefined;

        const imagePath = await this.imageGenerator.generateImage(enhancedPrompt, filename, elementDimensions);
        content.image_url = imagePath;
      }

      // Handle array of image_prompt - only generate for non-icon elements
      else if (Array.isArray(content.image_prompt) && imageElements.length > 0) {
        for (let i = 0; i < content.image_prompt.length && i < imageElements.length; i++) {
          const prompt = content.image_prompt[i];
          const enhancedPrompt = this.enhanceImagePromptWithSlideContext(
            prompt,
            slideMainIdea
          );

          const filename = `slide_${slideNumber}_image_${i + 1}.png`;
          const elementDimensions = imageElements[i].position ? {
            width: imageElements[i].position.w,
            height: imageElements[i].position.h
          } : undefined;

          const imagePath = await this.imageGenerator.generateImage(enhancedPrompt, filename, elementDimensions);
          content.image_url.push(imagePath);
        }
      }
    } catch (error) {
      console.warn(`  --- Failed to generate images for slide ${slideNumber}:`, error);
      // Keep the initialized image_url field (null or empty array) so exporter knows images were attempted
    }
  }

  /**
   * Extract the main idea of a slide from its outline
   */
  private extractSlideMainIdea(slideOutline: SlideOutline): string {
    // Extract title from markdown content
    const content = slideOutline.content;
    const titleMatch = content.match(/^#\s+(.+)$/m);

    if (titleMatch) {
      return titleMatch[1].trim();
    }

    // Fallback: use first line or first 50 characters
    const firstLine = content.split('\n')[0].replace(/^#+\s*/, '').trim();
    return firstLine.length > 0 ? firstLine : content.substring(0, 50);
  }

  /**
   * Enhance image prompt with slide context
   */
  private enhanceImagePromptWithSlideContext(imagePrompt: string, slideMainIdea: string): string {
    return `${imagePrompt}, related to: ${slideMainIdea}, professional presentation style, clean and modern design`;
  }

  /**
   * Generate content for a single slide with size constraints
   */
  private async generateSlideContent(
    outline: SlideOutline,
    slideTemplate: any,
    language: string,
    tone: string,
    verbosity: string
  ): Promise<Record<string, any>> {
    // Generate schema with size constraints from template
    const schema = this.generateSlideSchemaWithSizeConstraints(slideTemplate);

    // Debug: Show the schema with length constraints
    if (process.env.DEBUG_SCHEMA) {
      console.log(`\n Schema:`, JSON.stringify(schema, null, 2));
    }

    const systemPrompt = this.getSlideContentSystemPromptWithConstraints(tone, verbosity);
    const userPrompt = this.getSlideContentUserPromptWithConstraints(
      outline,
      slideTemplate,
      language,
      schema
    );

    const messages: LLMMessage[] = [
      { role: 'system', content: systemPrompt },
      { role: 'user', content: userPrompt },
    ];

    // Try up to 3 times with increasingly strict prompts
    for (let attempt = 1; attempt <= 3; attempt++) {
      try {
        // Use progressively stricter schemas
        const currentSchema = attempt === 3 ? this.generateUltraStrictSchema(slideTemplate) : schema;

        const response = await this.llmCompletion(messages, {
          temperature: attempt === 1 ? 0.3 : 0.1, // Much lower temperature for better compliance
          responseFormat: 'json',
          jsonSchema: currentSchema,
        });

        // Debug: Show the LLM response
        if (process.env.DEBUG_GENERATION) {
          console.log(`\n LLM Response (attempt ${attempt}):`, response);
        }

        const parsed = JSON.parse(response);

        // Validate content lengths against template constraints
        this.validateContentLengths(parsed, slideTemplate);

        return parsed;
      } catch (error) {
        if (attempt === 3) {
          throw new Error(`Failed to generate content after 3 attempts: ${error}`);
        }

        // Add stricter prompt for retry
        const stricterPrompt = attempt === 3
          ? this.getUltraStrictContentPrompt((error as Error).message, schema)
          : this.getStricterContentPrompt((error as Error).message, schema);
        messages.push({ role: 'user', content: stricterPrompt });

        console.log(` Attempt ${attempt} failed, retrying with stricter prompts...`);
      }
    }

    throw new Error('Unexpected error in content generation');
  }

  /**
   * Intelligently truncate content while preserving meaning
   * This is a fallback when LLM generates content that exceeds limits
   */
  private intelligentTruncate(content: string, maxLength: number): string {
    if (content.length <= maxLength) {
      return content;
    }

    // Try to truncate at sentence boundaries first
    const sentences = content.split(/[.!?]+/);
    let truncated = '';

    for (const sentence of sentences) {
      const trimmed = sentence.trim();
      if (trimmed.length === 0) continue;

      const withPunctuation = trimmed + '.';
      if (truncated.length + withPunctuation.length + 1 <= maxLength) {
        truncated += (truncated ? ' ' : '') + withPunctuation;
      } else {
        break;
      }
    }

    // If we still have space, try to add more content
    if (truncated.length < maxLength * 0.8) {
      // Try word-by-word truncation
      const words = content.split(' ');
      truncated = '';

      for (const word of words) {
        if (truncated.length + word.length + 1 <= maxLength) {
          truncated += (truncated ? ' ' : '') + word;
        } else {
          break;
        }
      }
    }

    // Final fallback: character truncation
    if (truncated.length === 0 || truncated.length > maxLength) {
      truncated = content.substring(0, maxLength);
    }

    return truncated;
  }

  /**
   * Validate content lengths against template constraints
   * If content exceeds limits, intelligently truncate instead of throwing error
   */
  private validateContentLengths(content: Record<string, any>, slideTemplate: any): void {
    const elementCounts = this.countAndAnalyzeElements(slideTemplate);
    const violations: string[] = [];

    for (const [elementType, info] of Object.entries(elementCounts)) {
      const elements = info.elements;
      const contentValue = content[elementType];

      if (!contentValue) continue;

      if (Array.isArray(contentValue)) {
        // Validate array content
        contentValue.forEach((item: string, index: number) => {
          if (typeof item !== 'string') return;

          const element = elements[index];
          if (!element || !element.length) return;

          const actualLength = item.length;
          const maxLength = element.length;

          if (actualLength > maxLength) {
            console.warn(` Content length violation: ${elementType}[${index}]: ${actualLength} chars > ${maxLength} max`);
            console.warn(`   Truncating intelligently...`);

            // Intelligently truncate the content
            content[elementType][index] = this.intelligentTruncate(item, maxLength);
          }
        });
      } else if (typeof contentValue === 'string') {
        // Validate single content
        const element = elements[0];
        if (!element || !element.length) return;

        const actualLength = contentValue.length;
        const maxLength = element.length;

        if (actualLength > maxLength) {
          console.warn(` Content length violation: ${elementType}: ${actualLength} chars > ${maxLength} max`);
          console.warn(`   Truncating intelligently...`);

          // Intelligently truncate the content
          content[elementType] = this.intelligentTruncate(contentValue, maxLength);
        }
      }
    }
  }

  /**
   * Generate ultra-strict schema with very conservative length limits
   * Used as fallback when normal retries fail
   */
  private generateUltraStrictSchema(slideTemplate: any): Record<string, any> {
    const properties: Record<string, any> = {};
    const required: string[] = [];

    // Count elements by type and get individual constraints
    const elementCounts = this.countAndAnalyzeElements(slideTemplate);

    // Generate ultra-strict schema with 25% of original limits
    for (const [elementType, info] of Object.entries(elementCounts)) {
      const count = info.count;
      const elements = info.elements;

      if (count === 1) {
        // Single element: use 15% of its length (ultra-conservative)
        const element = elements[0];
        const maxChars = Math.floor((element.length || 100) * 0.15); // 15% of original
        const minChars = Math.floor(maxChars * 0.8);

        properties[elementType] = {
          type: 'string',
          description: `ULTRA-STRICT: ${elementType} element - MAX ${maxChars} characters (15% of original limit)`,
          length: maxChars,
          minLength: minChars,
          maxLength: maxChars,
          examples: [`Short ${elementType} text`]
        };

        if (elementType === 'title' || elementType === 'body') {
          required.push(elementType);
        }
      } else {
        // Multiple elements: create array with 15% limits (ultra-conservative)
        const elementLengths = elements.map((el: any) => Math.floor((el.length || 100) * 0.15));
        const avgLength = Math.floor(elementLengths.reduce((sum: number, len: number) => sum + len, 0) / count);
        const minLength = Math.floor(avgLength * 0.8);

        properties[elementType] = {
          type: 'array',
          description: `ULTRA-STRICT: ${count} ${elementType} elements - MAX ${avgLength} chars each (15% of original)`,
          items: {
            type: 'string',
            length: avgLength,
            minLength: minLength,
            maxLength: avgLength
          },
          minItems: count,
          maxItems: count,
          elementConstraints: elementLengths.map((len: number, idx: number) => ({
            index: idx,
            length: len,
            minLength: Math.floor(len * 0.8),
            maxLength: len
          })),
          examples: [Array(count).fill(`Short ${elementType} text`)]
        };

        if (elementType === 'title' || elementType === 'body') {
          required.push(elementType);
        }
      }
    }

    return {
      type: 'object',
      properties,
      required,
    };
  }

  /**
   * Generate stricter content prompt for retry attempts
   */
  private getStricterContentPrompt(errorMessage: string, schema: Record<string, any>): string {
    // Extract specific violations from error message
    const violations = errorMessage.split('\n').filter(line => line.includes('chars >'));

    return ` CRITICAL ERROR - CONTENT LENGTH VIOLATIONS DETECTED:

${errorMessage}

--- IMMEDIATE CORRECTION REQUIRED---:
You MUST generate content that fits EXACTLY within the character limits. Do NOT exceed any maxLength values.

--- STRICT CHARACTER COUNTING RULES---:
1. Count EVERY character including spaces, punctuation, and symbols
2. "Hello world" = 11 characters (including 1 space)
3. NEVER exceed the maxLength for any field
4. If maxLength is 20, your text MUST be ≤ 20 characters total

--- SPECIFIC VIOLATIONS TO FIX---:
${violations.map(v => `- ${v}`).join('\n')}

--- ZERO TOLERANCE POLICY---:
- If you exceed ANY character limit, your response will be rejected
- You will be asked to regenerate with shorter content
- Use abbreviations, shorter words, or incomplete sentences if needed
- Better to be under the limit than over it

--- CONCRETE EXAMPLES FOR COMMON VIOLATIONS---:
- Instead of: "Machine learning algorithms analyze thousands of patient records" (85 chars)
- Use: "ML analyzes patient data" (25 chars)

- Instead of: "Natural language processing enables doctors to extract insights" (70 chars)  
- Use: "NLP helps doctors" (17 chars)

- Instead of: "Football's influence extends globally across cultures and societies" (70 chars)
- Use: "Football influences cultures globally" (35 chars)

- Instead of: "Founded in 1904, FIFA governs international football competitions worldwide" (80 chars)
- Use: "FIFA governs international football" (35 chars)

--- VERIFICATION STEPS---:
1. Count characters in each field BEFORE submitting
2. If any field exceeds maxLength, shorten it immediately
3. Use abbreviations: "artificial intelligence" → "AI", "machine learning" → "ML"
4. Remove unnecessary words: "very", "extremely", "comprehensive", "detailed"
5. Use shorter synonyms: "utilize" → "use", "facilitate" → "help"

Generate the corrected content now, ensuring ALL fields respect their maxLength constraints.`;
  }

  /**
   * Generate ultra-strict content prompt for final retry attempt
   */
  private getUltraStrictContentPrompt(errorMessage: string, schema: Record<string, any>): string {
    return ` FINAL ATTEMPT - ULTRA-STRICT MODE ACTIVATED:

${errorMessage}

--- EMERGENCY CORRECTION REQUIRED---:
This is your FINAL attempt. You MUST generate content that fits EXACTLY within the character limits.

--- ULTRA-STRICT CHARACTER COUNTING RULES---:
1. Count EVERY character including spaces, punctuation, and symbols
2. "Hello world" = 11 characters (including 1 space)
3. NEVER exceed the maxLength for any field
4. If maxLength is 20, your text MUST be ≤ 20 characters total

--- ZERO TOLERANCE POLICY---:
- If you exceed ANY character limit, your response will be rejected
- You will be asked to regenerate with shorter content
- Use abbreviations, shorter words, or incomplete sentences if needed
- Better to be under the limit than over it

--- ULTRA-STRICT EXAMPLES---:
- Instead of: "Machine learning algorithms analyze thousands of patient records" (85 chars)
- Use: "ML analyzes data" (16 chars)

- Instead of: "Natural language processing enables doctors to extract insights" (70 chars)  
- Use: "NLP helps doctors" (17 chars)

- Instead of: "Football's influence extends globally across cultures and societies" (70 chars)
- Use: "Football influences cultures" (26 chars)

--- VERIFICATION STEPS---:
1. Count characters in each field BEFORE submitting
2. If any field exceeds maxLength, shorten it immediately
3. Use abbreviations: "artificial intelligence" → "AI", "machine learning" → "ML"
4. Remove unnecessary words: "very", "extremely", "comprehensive", "detailed"
5. Use shorter synonyms: "utilize" → "use", "facilitate" → "help"

Generate the corrected content now, ensuring ALL fields respect their maxLength constraints.`;
  }

  /**
   * System prompt for outline generation
   */
  private getOutlineSystemPrompt(tone: string, verbosity: string, instructions?: string): string {
    return `You are an expert presentation creator. Generate structured presentation outlines based on user requirements and format them according to the specified JSON schema with markdown content.
             ${instructions ? `# User Instructions:\n${instructions}\n` : ''}
             # Tone: ${tone}
             # Verbosity: ${verbosity}

             Guidelines:
             - Provide content for each slide in markdown format
             - Make sure the flow of the presentation is logical and consistent
             - Place greater emphasis on numerical data if present
             - Make sure no images are mentioned in the content (images will be added later)
             - Always make the first slide a title slide
             - Do not generate table of contents slides
             - Create a clear narrative that builds logically from slide to slide
             Respond with valid JSON matching the provided schema. The response must have a "slides" array.`;
  }

  /**
   * User prompt for outline generation
   */
  private getOutlineUserPrompt(content: string, slideCount: number, language: string): string {
    return `Generate a presentation outline with exactly ${slideCount} slides based on the following content.

Language: ${language}

Content:
${content}

First, first slide should contain title of meta data.
Create an engaging and informative presentation that covers the key points from the content.

Return your response as JSON with this structure:
{
  "slides": [
    { "content": "markdown content for slide 1" },
    { "content": "markdown content for slide 2" },
    ...
  ]
}`;
  }

  /**
   * System prompt for structure generation
   */
  private getStructureSystemPrompt(): string {
    return `You are an expert at matching presentation content to slide layouts. Given a presentation outline and available slide templates, select the most appropriate template for each slide.

Consider:
- Title slides should use title layout
- Content-heavy slides should use content or two-column layouts
- Slides with images should use image-content layout
- Choose layouts that best fit the content and flow

Respond with valid JSON matching the provided schema.`;
  }

  /**
   * User prompt for structure generation
   */
  private getStructureUserPrompt(
    outline: PresentationOutline,
    template: PresentationTemplate,
    instructions?: string
  ): string {
    const templateDescription = template.slides
      .map((s, i) => {
        const layoutType = s._internal?.layoutType || s.layout;
        const layoutId = s._internal?.id || `layout-${i}`;
        return `${i}. ID: ${layoutId}, Type: ${layoutType}, Name: ${s.layout}`;
      })
      .join('\n');

    return `Match each slide from the outline to the most appropriate template layout.

Available Templates:
${templateDescription}

Presentation Outline:
${JSON.stringify(outline, null, 2)}

${instructions ? `\nAdditional Instructions:\n${instructions}` : ''}

Return a JSON object with a "slides" array. Each slide must have a "layoutId" field containing one of the template IDs listed above.

Example format:
{
  "slides": [
    { "layoutId": "${template.slides[0]?._internal?.id || 'template-id-here'}" },
    { "layoutId": "${template.slides[1]?._internal?.id || 'template-id-here'}" }
  ]
}

Select the best template layout ID for each slide.`;
  }

  /**
   * System prompt for slide content generation WITH SIZE CONSTRAINTS
   */
  private getSlideContentSystemPromptWithConstraints(tone: string, verbosity: string): string {
    return `You are an expert at creating presentation content that FITS PERFECTLY within element boundaries.

# Tone: ${tone}
# Verbosity: ${verbosity}

--- CRITICAL: Character Length Guidelines ---
Each element has a SPECIFIC CHARACTER LENGTH based on its physical size on the slide.
IMPORTANT: You should generate content that is NEARLY EQUAL to the element's length (80-95% of maxLength).

--- COUNT EVERY CHARACTER INCLUDING SPACES!
The length limit includes ALL characters: letters, numbers, punctuation, AND spaces.
"Hello world" = 11 characters (not 10 words)

The schema shows the maxLength for each field - this is the element's EXACT capacity.
YOUR GOAL: Generate content that is nearly equal to this length (80-95%) BUT NEVER EXCEEDS IT.

--- ZERO TOLERANCE POLICY:
- If you exceed ANY character limit, your response will be REJECTED
- You will be asked to regenerate with shorter content
- Use abbreviations, shorter words, or incomplete sentences if needed
- Better to be under the limit than over it

Examples (COUNTING SPACES):
• maxLength 60: Target 48-57 chars (80-95% of 60)
  "AI revolutionizes healthcare with faster diagnostics" (54 chars including spaces) ✓
  "AI in Healthcare" (18 chars including spaces) ✗ Too short! Should be 48-57 chars

• maxLength 150: Target 120-143 chars (80-95% of 150)
  "Machine learning algorithms analyze thousands of patient records in seconds, identifying patterns that would take humans weeks to discover." (142 chars including spaces) ✓
  "ML helps doctors" (16 chars including spaces) ✗ Way too short! Should be 120-143 chars

• maxLength 300: Target 240-285 chars (80-95% of 300)
  Write comprehensive content that is nearly equal to the element length!

• maxLength 28: Target 22-27 chars (80-95% of 28)
  "AI transforms healthcare" (23 chars including spaces) ✓
  "AI revolutionizes healthcare with faster diagnostics" (54 chars including spaces) ✗ EXCEEDS LIMIT!

• maxLength 46: Target 37-44 chars (80-95% of 46)
  "Machine learning improves patient outcomes" (40 chars including spaces) ✓
  "Machine learning algorithms analyze thousands of patient records" (70 chars including spaces) ✗ EXCEEDS LIMIT!

Guidelines by Element Size:
• SMALL (40-80 chars): Full sentence or two, not just 3-4 words
• MEDIUM (80-200 chars): Multiple sentences with details, examples
• LARGE (200-400 chars): Comprehensive paragraphs, full explanations  
• VERY LARGE (400+ chars): Multiple paragraphs, extensive detail

--- CRITICAL RULES:
1. FILL THE SPACE - Large elements need substantial content, don't under-fill!
2. AIM FOR 80-95% - If maxLength is 200, generate 160-190 characters (nearly equal)
3. BE DETAILED - Include specifics, numbers, examples
4. NATURAL FLOW - Write complete thoughts, don't artificially truncate
5. NO UNDER-FILLING - Content should be nearly equal to element length

--- COMMON MISTAKES:
- Writing 20 chars for a 150-char element (way too short!)
- Using only 3-4 words for large title spaces
- Not providing enough detail for large body elements
- Leaving elements mostly empty

Remember: The maxLength represents the ACTUAL PHYSICAL SIZE of the element.
If an element can hold 200 characters, it's DESIGNED for that much content.
Fill it appropriately!`;
  }

  /**
   * User prompt for slide content generation WITH SIZE CONSTRAINTS
   */
  private getSlideContentUserPromptWithConstraints(
    outline: SlideOutline,
    slideTemplate: any,
    language: string,
    schema: Record<string, any>
  ): string {
    return `Generate content for this slide based on the outline, fitting the element sizes.

Language: ${language}

Slide Outline:
${outline.content}

Template Layout: ${slideTemplate.layout}

Required JSON Schema WITH CHARACTER LIMITS:
${JSON.stringify(schema, null, 2)}

--- YOUR TASK:
Look at the length for EACH element in the schema. This is the ACTUAL SIZE of that element.
YOUR GOAL: Generate content that fills 70-100% of each element's capacity.

--- CRITICAL: COUNT EVERY CHARACTER INCLUDING SPACES!
The length limit includes ALL characters: letters, numbers, punctuation, AND spaces.
"Hello world" = 11 characters (not 10 words)

For each field, calculate the target range:
- Target minimum: length × 0.8 (nearly equal)
- Target maximum: length × 0.95 (nearly equal, not exceeding)

Examples:
- length 60 → Target 48-57 characters (80-95% of 60, including spaces)
- length 150 → Target 120-143 characters (80-95% of 150, including spaces)
- length 300 → Target 240-285 characters (80-95% of 300, including spaces)

--- SPECIAL CASE FOR ARRAYS:
If a field is an array (like body: [text1, text2, text3]), check for elementConstraints in the schema.
Each array item should match its specific element's length:

Example schema with elementConstraints:
{
  "body": {
    "type": "array",
    "elementConstraints": [
      {"index": 0, "length": 81, "minLength": 57, "maxLength": 81},
      {"index": 1, "length": 28, "minLength": 20, "maxLength": 28},
      {"index": 2, "length": 81, "minLength": 57, "maxLength": 81}
    ]
  }
}

For this example, generate:
- body[0]: 65-77 characters (80-95% of 81) - COUNT SPACES!
- body[1]: 22-27 characters (80-95% of 28) - COUNT SPACES!
- body[2]: 65-77 characters (80-95% of 81) - COUNT SPACES!

--- CRITICAL: NEVER exceed the maxLength for any element. If maxLength is 28, your text MUST be ≤ 28 characters INCLUDING SPACES!

--- ZERO TOLERANCE POLICY - NO EXCEPTIONS:
- If you exceed ANY character limit, your response will be REJECTED IMMEDIATELY
- You will be asked to regenerate with shorter content
- Use abbreviations, shorter words, or incomplete sentences if needed
- Better to be under the limit than over it
- NO EXCUSES - COUNT EVERY CHARACTER!

--- CHARACTER COUNTING VERIFICATION:
Before submitting, count characters in each field:
- Count EVERY character: letters, numbers, spaces, punctuation
- "Hello world" = 11 characters (not 2 words)
- If maxLength is 20, your text MUST be ≤ 20 characters total
- Use abbreviations: "artificial intelligence" → "AI", "machine learning" → "ML"
- Remove filler words: "very", "extremely", "comprehensive", "detailed"
- Use shorter synonyms: "utilize" → "use", "facilitate" → "help"

Generate content that:
✓ FILLS 80-95% of available space (nearly equal to element length!)
✓ Uses complete sentences, not fragments
✓ Includes specific details, examples, numbers
✓ Flows naturally and professionally
✓ Uses bullet points (•) for list content
✓ Stays within length but gets close to it
✓ For arrays: matches each element's specific length constraint
✓ For icon_query: choose simple, descriptive keywords (e.g., "brain", "chart", "rocket", "users")

DON'T:
✗ Under-fill elements (50 chars for 200-char space is BAD)
✗ Use short phrases when element can hold full sentences
✗ Leave large elements mostly empty
✗ Exceed length
✗ For arrays: ignore individual element constraints

--- LENGTH CHECKING PROCESS:
For EACH field you generate:
1. Look at its length in the schema
2. If it's an array, check elementConstraints for individual lengths
3. Calculate target: length × 0.8 to length × 0.95 (nearly equal)
4. Write content that fits this range
5. Count characters (including spaces)
6. Verify you're at 80-95% of capacity

Example - filling element capacity (COUNTING SPACES):

Small (length: 60, target: 48-57):
✓ "AI revolutionizes healthcare with faster diagnostics" (54 chars including spaces)
✗ "AI in Healthcare" (18 chars including spaces) - Way too short! Should be 48-57 chars

Medium (length: 150, target: 120-143):
✓ "Machine learning algorithms analyze thousands of patient records in seconds, identifying patterns that would take humans weeks to discover." (142 chars including spaces)
✗ "ML helps doctors diagnose faster" (33 chars including spaces) - Huge waste of space! Should be 120-143 chars

Large (length: 300, target: 240-285):
✓ "Artificial intelligence is revolutionizing healthcare by enabling faster and more accurate diagnoses. Machine learning algorithms can analyze medical images, detect patterns in patient data, and predict disease progression with unprecedented accuracy. This technology reduces diagnostic errors by 40%." (298 chars including spaces)
✗ "AI improves healthcare through better diagnosis and treatment." (63 chars including spaces) - Severely under-filled! Should be 240-285 chars

--- REMEMBER: Elements are sized for their content capacity. Fill them appropriately!`;
  }

  /**
   * Generate JSON schema for outline
   */
  private generateOutlineSchema(slideCount: number): Record<string, any> {
    const slideProperties: any[] = [];

    for (let i = 0; i < slideCount; i++) {
      slideProperties.push({
        type: 'object',
        properties: {
          content: {
            type: 'string',
            description: 'Slide content in markdown format',
          },
        },
        required: ['content'],
      });
    }

    return {
      type: 'object',
      properties: {
        slides: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              content: {
                type: 'string',
                description: 'Slide content in markdown format',
              },
            },
            required: ['content'],
          },
          minItems: slideCount,
          maxItems: slideCount,
        },
      },
      required: ['slides'],
    };
  }

  /**
   * Generate JSON schema for structure
   */
  private generateStructureSchema(
    slideCount: number,
    template: PresentationTemplate
  ): Record<string, any> {
    return {
      type: 'object',
      properties: {
        slides: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              layoutId: {
                type: 'string',
                enum: template.slides.map((s) => s._internal?.id || s.layout),
                description: 'ID of the template layout to use',
              },
              content: {
                type: 'object',
                description: 'Placeholder for content (will be filled later)',
              },
            },
            required: ['layoutId'],
          },
          minItems: slideCount,
          maxItems: slideCount,
        },
      },
      required: ['slides'],
    };
  }

  /**
   * Generate JSON schema WITH SIZE CONSTRAINTS based on template elements
   * Returns ARRAYS for elements that appear multiple times
   */
  private generateSlideSchemaWithSizeConstraints(slideTemplate: any): Record<string, any> {
    const properties: Record<string, any> = {};
    const required: string[] = [];

    // Count elements by type and get individual constraints
    const elementCounts = this.countAndAnalyzeElements(slideTemplate);

    // Generate schema based on element counts
    for (const [elementType, info] of Object.entries(elementCounts)) {
      const count = info.count;
      const elements = info.elements;

      if (count === 1) {
        // Single element: use its specific length
        const element = elements[0];
        const maxChars = element.length || 100;
        const minChars = Math.floor(maxChars * 0.7);

        properties[elementType] = {
          type: 'string',
          description: this.getSizeBasedDescription(elementType, maxChars),
          length: maxChars,  // Actual element capacity from template
          minLength: minChars,  // Target minimum (70%)
          maxLength: maxChars,  // Target maximum (100%)
          examples: this.getSizeBasedExamples(elementType, maxChars)
        };

        if (elementType === 'title' || elementType === 'body') {
          required.push(elementType);
        }
      } else {
        // Multiple elements: create array with individual constraints
        const elementLengths = elements.map((el: any) => el.length || 100);
        const avgLength = Math.floor(elementLengths.reduce((sum: number, len: number) => sum + len, 0) / count);
        const minLength = Math.floor(avgLength * 0.7);

        properties[elementType] = {
          type: 'array',
          description: this.getArraySizeBasedDescription(elementType, count, avgLength),
          items: {
            type: 'string',
            // Use the maximum length to ensure no overflow
            length: Math.max(...elementLengths),
            minLength: Math.min(...elementLengths.map((len: number) => Math.floor(len * 0.7))),
            maxLength: Math.max(...elementLengths)
          },
          minItems: count,
          maxItems: count,
          // Add individual element constraints as metadata
          elementConstraints: elementLengths.map((len: number, idx: number) => ({
            index: idx,
            length: len,
            minLength: Math.floor(len * 0.8),
            maxLength: len
          })),
          examples: [this.getSizeBasedExamples(elementType, avgLength, count)]
        };

        if (elementType === 'title' || elementType === 'body') {
          required.push(elementType);
        }
      }
    }

    // Add image_prompt if images present
    const imageCount = elementCounts['image']?.count || 0;
    if (imageCount > 0) {
      properties.image_prompt = imageCount === 1 ? {
        type: 'string',
        description: 'Image description (keep brief, ~50 chars)',
        maxLength: 80,
        examples: ['AI neural network', 'Medical scan']
      } : {
        type: 'array',
        description: `${imageCount} image descriptions - one for each image`,
        items: { type: 'string', maxLength: 80 },
        minItems: imageCount,
        maxItems: imageCount,
        examples: [['AI neural network', 'Medical scan', 'Data visualization']]
      };
    }

    // Add icon_query if icons present
    const iconCount = elementCounts['icon']?.count || 0;
    if (iconCount > 0) {
      properties.icon_query = iconCount === 1 ? {
        type: 'string',
        description: 'Icon search keyword - choose a simple, descriptive term that represents the concept (e.g., "brain", "chart", "lightbulb", "rocket", "users", "settings")',
        maxLength: 30,
        examples: ['brain', 'chart-bar', 'lightbulb', 'rocket', 'users', 'cog']
      } : {
        type: 'array',
        description: `${iconCount} icon search keywords - one simple, descriptive term for each icon that represents its concept`,
        items: {
          type: 'string',
          maxLength: 30,
          description: 'Simple keyword like "brain", "chart", "users", "settings"'
        },
        minItems: iconCount,
        maxItems: iconCount,
        examples: [['brain', 'chart-bar', 'users', 'cog', 'rocket', 'heart']]
      };

      // Mark as required so LLM doesn't skip it
      required.push('icon_query');
    }

    return {
      type: 'object',
      properties,
      required,
    };
  }

  /**
   * Count elements by type and analyze their size constraints
   */
  private countAndAnalyzeElements(slideTemplate: any): Record<string, any> {
    const elementInfo: Record<string, any> = {};

    if (!slideTemplate.elements || !Array.isArray(slideTemplate.elements)) {
      return elementInfo;
    }

    // Group elements by type
    slideTemplate.elements.forEach((element: any) => {
      const type = element.type;

      if (!elementInfo[type]) {
        elementInfo[type] = {
          count: 0,
          elements: []
        };
      }

      elementInfo[type].count++;
      elementInfo[type].elements.push(element);
    });

    // Calculate constraints for each type
    for (const [type, info] of Object.entries(elementInfo)) {
      info.constraints = this.calculateConstraintsForElements(info.elements);
    }

    return elementInfo;
  }

  /**
   * Calculate size constraints for a group of elements
   * Uses pre-calculated length from template if available
   */
  private calculateConstraintsForElements(elements: any[]): any {
    // Default constraints
    let maxChars = 100;
    let minChars = 50; // Encourage filling at least 50% of space
    let maxWords = 15;

    if (elements.length === 0) return { maxChars, minChars, maxWords };

    // Use the first element for size calculation (assuming similar sizes)
    const element = elements[0];

    // Prefer pre-calculated length from template
    if (element.length && element.length > 0) {
      maxChars = element.length;
      minChars = Math.floor(element.length * 0.7); // Encourage using 70-100% of space
      maxWords = Math.floor(maxChars / 7);
    } else if (element.position) {
      // Fallback to calculation if length not provided
      const PX_TO_INCHES = 1 / 96;
      const CHARS_PER_INCH_12PT = 12;

      const widthInches = element.position.w * PX_TO_INCHES;
      const heightInches = element.position.h * PX_TO_INCHES;
      const fontSize = element.style?.fontSize || 16;

      const charsPerInch = CHARS_PER_INCH_12PT * (12 / fontSize);
      const charsPerLine = Math.floor(widthInches * charsPerInch * 0.9);
      const maxLines = Math.floor((heightInches * 72) / (fontSize * 1.2));
      const totalChars = Math.floor(charsPerLine * maxLines * 0.8);

      maxChars = Math.max(20, totalChars);
      minChars = Math.floor(maxChars * 0.7);
      maxWords = Math.floor(maxChars / 7);
    }

    return { maxChars, minChars, maxWords };
  }

  /**
   * Get size-based description for element
   */
  private getSizeBasedDescription(elementType: string, maxChars: number): string {
    const sizeCategory = maxChars < 100 ? 'small' : maxChars < 250 ? 'medium' : 'large';
    const minChars = Math.floor(maxChars * 0.7); // Target 70-100% of capacity
    const baseDesc = this.getElementDescription(elementType);

    const sizeGuidance: Record<string, string> = {
      'small': 'brief phrase or short sentence',
      'medium': 'complete sentence or two with details',
      'large': 'multiple sentences, comprehensive content'
    };

    return `${baseDesc} - ${sizeGuidance[sizeCategory]} (Target ${minChars}-${maxChars} characters, use nearly full capacity)`;
  }

  /**
   * Get array size-based description
   */
  private getArraySizeBasedDescription(elementType: string, count: number, maxChars: number): string {
    const sizeCategory = maxChars < 100 ? 'small' : maxChars < 250 ? 'medium' : 'large';
    const minChars = Math.floor(maxChars * 0.7);

    const sizeGuidance: Record<string, string> = {
      'small': 'brief content for each',
      'medium': 'detailed content for each',
      'large': 'comprehensive content for each'
    };

    return `${count} ${elementType} elements - distribute content evenly, ${sizeGuidance[sizeCategory]} (Target ${minChars}-${maxChars} chars each, fill nearly full)`;
  }

  /**
   * Get size-based examples for element
   */
  private getSizeBasedExamples(elementType: string, maxChars: number, arrayCount: number = 1): any {
    if (maxChars < 100) {
      // Small elements - brief
      const examples: Record<string, string[]> = {
        'title': ['AI in Healthcare', 'Machine Learning Basics'],
        'subtitle': ['Key Applications', 'Future Trends'],
        'body': ['AI improves diagnosis', 'Faster treatment decisions'],
        'text': ['Key insight here', 'Important detail']
      };
      const example = examples[elementType] || ['Brief content'];
      return arrayCount > 1 ? example.slice(0, arrayCount) : example[0];
    } else if (maxChars < 250) {
      // Medium elements - complete sentences
      const examples: Record<string, string[]> = {
        'title': ['AI Revolutionizing Healthcare Diagnostics', 'Machine Learning Applications in Medicine'],
        'subtitle': ['Faster diagnosis, better outcomes, improved patient care', 'Key applications transforming the industry'],
        'body': ['AI analyzes medical images 40% faster than traditional methods, enabling early disease detection', 'Machine learning algorithms identify patterns in patient data that humans might miss'],
        'text': ['This technology enables healthcare providers to make faster, more accurate decisions', 'AI systems process thousands of medical records in seconds']
      };
      const example = examples[elementType] || ['Complete sentence with details here'];
      return arrayCount > 1 ? example.slice(0, arrayCount) : example[0];
    } else {
      // Large elements - multiple sentences
      const examples: Record<string, string[]> = {
        'title': ['Artificial Intelligence: Transforming Healthcare Through Advanced Diagnostics and Predictive Analytics'],
        'subtitle': ['Revolutionizing patient care through faster diagnosis, personalized treatment plans, and predictive analytics that save lives'],
        'body': ['Artificial intelligence is revolutionizing healthcare by analyzing medical images with 40% greater accuracy than traditional methods. Machine learning algorithms can identify subtle patterns in patient data that humans might overlook, enabling earlier disease detection and more effective treatment strategies.'],
        'text': ['This comprehensive approach combines advanced diagnostics with real-time patient monitoring. The technology processes thousands of medical records in seconds, identifying trends and predicting outcomes with remarkable accuracy. Healthcare providers can now make more informed decisions based on data-driven insights.']
      };
      const example = examples[elementType] || ['Multiple sentences providing comprehensive details about the topic. Include specific examples and relevant information that fills the available space appropriately.'];
      return arrayCount > 1 ? example.slice(0, arrayCount) : example[0];
    }
  }

  /**
   * Get description for element type (legacy)
   */
  private getElementDescription(elementType: string): string {
    const descriptions: Record<string, string> = {
      'title': 'Main title',
      'subtitle': 'Subtitle',
      'body': 'Body content',
      'text': 'Text content'
    };
    return descriptions[elementType] || `${elementType} content`;
  }


  /**
   * Extract presentation title from outline
   */
  private extractPresentationTitle(outline: PresentationOutline): string {
    if (outline.slides.length === 0) return 'Untitled Presentation';

    const firstSlide = outline.slides[0].content;
    const lines = firstSlide.split('\n');
    const titleLine = lines.find((line) => line.trim().length > 0) || '';

    return titleLine.replace(/^#+\s*/, '').substring(0, 100);
  }

  /**
   * Validate and adjust content lengths to match element constraints
   * Ensures content is nearly equal to element length but not exceeding it
   */
  private validateAndAdjustContentLengths(content: Record<string, any>, slideTemplate: any): void {
    if (!slideTemplate.elements || !Array.isArray(slideTemplate.elements)) {
      return;
    }

    // Group elements by type
    const elementGroups: Record<string, any[]> = {};
    slideTemplate.elements.forEach((element: any) => {
      const type = element.type;
      if (!elementGroups[type]) {
        elementGroups[type] = [];
      }
      elementGroups[type].push(element);
    });

    // Validate each content field against its corresponding elements
    for (const [elementType, elements] of Object.entries(elementGroups)) {
      const contentValue = content[elementType];
      if (!contentValue) continue;

      if (Array.isArray(contentValue)) {
        // Handle array content (multiple elements of same type)
        contentValue.forEach((item: string, index: number) => {
          if (typeof item !== 'string') return;

          const element = elements[index];
          if (!element || !element.length) return;

          const targetLength = element.length;
          const actualLength = item.length;

          if (actualLength > targetLength) {
            console.warn(`Content length violation: ${elementType}[${index}]: ${actualLength} chars > ${targetLength} max`);
            console.warn(`   Adjusting to target length...`);

            // Intelligently truncate to target length
            content[elementType][index] = this.intelligentTruncateToTarget(item, targetLength);
          } else if (actualLength < targetLength * 0.7) {
            console.warn(`Content under-filled: ${elementType}[${index}]: ${actualLength} chars < ${Math.floor(targetLength * 0.7)} min`);
            console.warn(`   Content should be nearly equal to element length (${targetLength} chars)`);
          }
        });
      } else if (typeof contentValue === 'string') {
        // Handle single content
        const element = elements[0];
        if (!element || !element.length) return;

        const targetLength = element.length;
        const actualLength = contentValue.length;

        if (actualLength > targetLength) {
          console.warn(`Content length violation: ${elementType}: ${actualLength} chars > ${targetLength} max`);
          console.warn(`   Adjusting to target length...`);

          // Intelligently truncate to target length
          content[elementType] = this.intelligentTruncateToTarget(contentValue, targetLength);
        } else if (actualLength < targetLength * 0.7) {
          console.warn(`Content under-filled: ${elementType}: ${actualLength} chars < ${Math.floor(targetLength * 0.7)} min`);
          console.warn(`   Content should be nearly equal to element length (${targetLength} chars)`);
        }
      }
    }
  }

  /**
   * Intelligently truncate content to target length while preserving meaning
   * Ensures content is nearly equal to target length but not exceeding it
   */
  private intelligentTruncateToTarget(content: string, targetLength: number): string {
    if (content.length <= targetLength) {
      return content;
    }

    // Try to truncate at sentence boundaries first
    const sentences = content.split(/[.!?]+/);
    let truncated = '';

    for (const sentence of sentences) {
      const trimmed = sentence.trim();
      if (trimmed.length === 0) continue;

      const withPunctuation = trimmed + '.';
      if (truncated.length + withPunctuation.length + 1 <= targetLength) {
        truncated += (truncated ? ' ' : '') + withPunctuation;
      } else {
        break;
      }
    }

    // If we still have space, try to add more content word by word
    if (truncated.length < targetLength * 0.8) {
      const words = content.split(' ');
      truncated = '';

      for (const word of words) {
        if (truncated.length + word.length + 1 <= targetLength) {
          truncated += (truncated ? ' ' : '') + word;
        } else {
          break;
        }
      }
    }

    // Final fallback: character truncation
    if (truncated.length === 0 || truncated.length > targetLength) {
      truncated = content.substring(0, targetLength);
    }

    return truncated;
  }
}


