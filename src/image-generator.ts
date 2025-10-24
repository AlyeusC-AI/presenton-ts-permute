/**
 * Image and diagram generator for presentations
 */

import * as fs from 'fs';
import * as path from 'path';
import axios from 'axios';
import OpenAI from 'openai';

export interface ImageGenerationOptions {
  openaiApiKey?: string;
  imageStyle?: 'vivid' | 'natural';
  imageQuality?: 'standard' | 'hd';
  outputDir?: string;
}

export class ImageGenerator {
  private openai?: OpenAI;
  private outputDir: string;
  private imageStyle: 'vivid' | 'natural';
  private imageQuality: 'standard' | 'hd';

  constructor(options: ImageGenerationOptions = {}) {
    this.outputDir = options.outputDir || './temp/images';
    this.imageStyle = options.imageStyle || 'vivid';
    this.imageQuality = options.imageQuality || 'standard';

    // Ensure output directory exists
    if (!fs.existsSync(this.outputDir)) {
      fs.mkdirSync(this.outputDir, { recursive: true });
    }

    // Initialize OpenAI if API key provided
    if (options.openaiApiKey) {
      this.openai = new OpenAI({ apiKey: options.openaiApiKey });
    }
  }

  /**
   * Generate image from prompt using DALL-E
   */
  async generateImage(prompt: string, filename: string, elementDimensions?: { width: number; height: number }): Promise<string> {
    if (!this.openai) {
      throw new Error('OpenAI API key not configured for image generation');
    }

    try {
      // Determine optimal image size based on element dimensions
      const imageSize = this.getOptimalImageSize(elementDimensions);

      // Generate image with DALL-E using base64 format
      const response = await this.openai.images.generate({
        model: 'dall-e-3',
        prompt: this.enhanceImagePrompt(prompt),
        n: 1,
        size: imageSize,
        quality: this.imageQuality,
        style: this.imageStyle,
        response_format: 'b64_json', // Get base64 data instead of URL
      });

      const imageBase64 = response.data?.[0]?.b64_json;
      if (!imageBase64) {
        throw new Error('No base64 image data returned from DALL-E');
      }

      // Save the base64 image directly
      const imagePath = path.join(this.outputDir, filename);
      fs.writeFileSync(imagePath, Buffer.from(imageBase64, 'base64'));
      return imagePath;
    } catch (error: any) {
      console.error(`--- Failed to generate image: ${error.message}`);
      throw error;
    }
  }

  /**
   * Enhance image prompt for better results
   */
  private enhanceImagePrompt(prompt: string): string {
    // Add style guidelines to prompts
    const enhancements = [
      'professional presentation style',
      'clean modern design',
      'high quality',
      'suitable for business presentation',
    ];

    return `${prompt}, ${enhancements.join(', ')}`;
  }

  /**
   * Determine optimal image size based on element dimensions
   */
  private getOptimalImageSize(elementDimensions?: { width: number; height: number }): '1024x1024' | '1792x1024' | '1024x1792' {
    if (!elementDimensions) {
      return '1024x1024'; // Default square format
    }

    const { width, height } = elementDimensions;
    const aspectRatio = width / height;

    // DALL-E 3 supported sizes:
    // - 1024x1024 (square)
    // - 1792x1024 (landscape)
    // - 1024x1792 (portrait)

    if (aspectRatio > 1.5) {
      return '1792x1024'; // Wide landscape
    } else if (aspectRatio < 0.7) {
      return '1024x1792'; // Tall portrait
    } else {
      return '1024x1024'; // Square or near-square
    }
  }

  /**
   * Download image from URL
   */
  private async downloadImage(url: string, filepath: string): Promise<void> {
    const response = await axios.get(url, {
      responseType: 'arraybuffer',
    });

    fs.writeFileSync(filepath, response.data);
  }

  /**
   * Generate multiple images from content
   */
  async generateImagesForSlides(
    slides: Array<{ content: Record<string, any> }>,
    slideIdPrefix: string = 'slide'
  ): Promise<Map<string, string>> {
    const imageMap = new Map<string, string>();
    let imageCount = 0;

    for (let i = 0; i < slides.length; i++) {
      const slide = slides[i];
      const content = slide.content;

      // Find all image prompts in the slide content
      for (const key of Object.keys(content)) {
        const value = content[key];

        if (typeof value === 'object' && value.__image_prompt__) {
          const prompt = value.__image_prompt__;
          const filename = `${slideIdPrefix}_${i + 1}_img${++imageCount}.png`;

          try {
            const imagePath = await this.generateImage(prompt, filename);

            // Update the content with the actual image path
            value.__image_url__ = imagePath;
            imageMap.set(`${i}_${key}`, imagePath);
          } catch (error) {
            console.warn(`  === Skipping image generation for slide ${i + 1}, ${key}`);
          }
        }
      }
    }

    return imageMap;
  }

  /**
   * Generate a simple diagram/chart as an image
   * This is a basic implementation - can be expanded with chartjs-node-canvas
   */
  async generateDiagram(
    type: 'flowchart' | 'mindmap' | 'process',
    data: any,
    filename: string
  ): Promise<string> {
    // For now, generate a descriptive prompt and use DALL-E
    // In production, you'd use proper diagramming libraries

    let prompt = '';

    switch (type) {
      case 'flowchart':
        prompt = `Simple flowchart diagram showing: ${JSON.stringify(data)}`;
        break;
      case 'mindmap':
        prompt = `Mind map diagram with central concept and branches: ${JSON.stringify(data)}`;
        break;
      case 'process':
        prompt = `Process diagram showing sequential steps: ${JSON.stringify(data)}`;
        break;
    }

    return await this.generateImage(prompt, filename);
  }

  /**
   * Clean up generated images
   */
  cleanup(): void {
    if (fs.existsSync(this.outputDir)) {
      const files = fs.readdirSync(this.outputDir);
      for (const file of files) {
        fs.unlinkSync(path.join(this.outputDir, file));
      }
    }
  }
}


