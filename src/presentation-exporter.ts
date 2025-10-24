/**
 * Presentation exporter - Exports presentations to PPTX and PDF formats
 */

import * as fs from 'fs';
import * as path from 'path';
import { exec } from 'child_process';
import PptxGenJS from 'pptxgenjs';
import puppeteer from 'puppeteer';
import {
  GeneratedPresentation,
  ExportOptions,
  Shape,
  TextBox,
  AutoShape,
  Picture,
  Font,
  Fill,
} from './types';
import { IconSelector } from './icon-selector';

const PT_TO_INCHES = 1 / 72;

export class PresentationExporter {
  private iconSelector: IconSelector;
  private currentSlideTemplate: any = null;

  constructor(private tempDir: string = './temp', iconsJsonPath?: string) {
    // Ensure temp directory exists
    if (!fs.existsSync(this.tempDir)) {
      fs.mkdirSync(this.tempDir, { recursive: true });
    }

    this.iconSelector = new IconSelector(iconsJsonPath);
  }

  /**
   * Export presentation to specified format
   */
  async exportPresentation(
    presentation: GeneratedPresentation,
    options: ExportOptions
  ): Promise<string> {
    const { format, outputPath } = options;

    if (format === 'pptx') {
      return await this.exportToPPTX(presentation, outputPath);
    } else if (format === 'pdf') {
      return await this.exportToPDF(presentation, outputPath);
    } else {
      throw new Error(`Unsupported format: ${format}`);
    }
  }

  /**
   * Export to PPTX format
   */
  private async exportToPPTX(
    presentation: GeneratedPresentation,
    outputPath: string
  ): Promise<string> {
    const pptx = new PptxGenJS();

    // Set presentation dimensions (16:9 aspect ratio, 1280x720 pt)
    pptx.layout = 'LAYOUT_WIDE';
    pptx.defineLayout({
      name: 'CUSTOM',
      width: 1280 * PT_TO_INCHES,
      height: 720 * PT_TO_INCHES,
    });
    pptx.layout = 'CUSTOM';

    // Generate each slide
    for (const slide of presentation.slides) {
      await this.addSlide(pptx, slide, presentation);
    }

    // Ensure output directory exists
    const outputDir = path.dirname(outputPath);
    if (!fs.existsSync(outputDir)) {
      fs.mkdirSync(outputDir, { recursive: true });
    }

    // Check if file is locked and suggest alternative
    if (fs.existsSync(outputPath)) {
      try {
        // Try to open file for writing to check if it's locked
        const fd = fs.openSync(outputPath, 'r+');
        fs.closeSync(fd);
      } catch (error: any) {
        if (error.code === 'EBUSY' || error.code === 'EPERM') {
          throw new Error(
            `The file ${outputPath} is currently open in another application. ` +
            `Please close it and try again, or the file will be saved with a different name.`
          );
        }
      }
    }

    // Save the presentation
    try {
      await pptx.writeFile({ fileName: outputPath });
    } catch (error: any) {
      if (error.code === 'EBUSY' || error.code === 'EPERM') {
        // Try with a different filename
        const ext = path.extname(outputPath);
        const base = path.basename(outputPath, ext);
        const dir = path.dirname(outputPath);
        const timestamp = Date.now();
        const newPath = path.join(dir, `${base}_${timestamp}${ext}`);

        console.warn(`⚠ File is locked. Saving to: ${path.basename(newPath)}`);
        await pptx.writeFile({ fileName: newPath });
        return newPath;
      }
      throw error;
    }

    return outputPath;
  }

  /**
   * Export to PDF format
   * Tries LibreOffice first (best quality), falls back to Puppeteer if LibreOffice is not available
   */
  private async exportToPDF(
    presentation: GeneratedPresentation,
    outputPath: string
  ): Promise<string> {
    // First, export to PPTX (temporary file)
    const tempPptxPath = path.join(this.tempDir, `temp_${Date.now()}.pptx`);
    await this.exportToPPTX(presentation, tempPptxPath);

    try {
      // Try LibreOffice conversion first (preserves layout and styling perfectly)
      const pdfPath = await this.convertPptxToPdfWithLibreOffice(tempPptxPath, outputPath);

      // Clean up temp PPTX
      try {
        fs.unlinkSync(tempPptxPath);
      } catch { }

      return pdfPath;
    } catch (libreOfficeError) {
      console.warn(' LibreOffice conversion failed, falling back to Puppeteer method');

      // Fallback to Puppeteer-based HTML conversion
      try {
        fs.unlinkSync(tempPptxPath);
      } catch { }

      return await this.exportToPDFWithPuppeteer(presentation, outputPath);
    }
  }

  /**
   * Convert PPTX to PDF using LibreOffice (best quality, preserves layout)
   */
  private async convertPptxToPdfWithLibreOffice(
    pptxPath: string,
    outputPath: string
  ): Promise<string> {
    return new Promise((resolve, reject) => {
      if (!fs.existsSync(pptxPath)) {
        return reject(new Error('PPTX file not found'));
      }

      // Ensure output directory exists
      const outputDir = path.dirname(outputPath);
      if (!fs.existsSync(outputDir)) {
        fs.mkdirSync(outputDir, { recursive: true });
      }

      // LibreOffice command for headless conversion
      const command = `soffice --headless --convert-to pdf --outdir "${outputDir}" "${pptxPath}"`;

      exec(command, { timeout: 60000 }, (error: any, stdout: string, stderr: string) => {
        if (error) {
          // LibreOffice not installed or conversion failed
          return reject(new Error(stderr || error.message || 'LibreOffice conversion failed'));
        }

        // LibreOffice generates PDF with same name as PPTX
        const generatedPdfPath = path.join(
          outputDir,
          path.basename(pptxPath, '.pptx') + '.pdf'
        );

        // Rename to desired output path if different
        if (generatedPdfPath !== outputPath) {
          try {
            if (fs.existsSync(outputPath)) {
              fs.unlinkSync(outputPath);
            }
            fs.renameSync(generatedPdfPath, outputPath);
          } catch (renameError) {
            // If rename fails, return the generated path
            return resolve(generatedPdfPath);
          }
        }

        resolve(outputPath);
      });
    });
  }

  /**
   * Export to PDF using Puppeteer (fallback method)
   */
  private async exportToPDFWithPuppeteer(
    presentation: GeneratedPresentation,
    outputPath: string
  ): Promise<string> {
    // First export to HTML, then convert to PDF using Puppeteer
    const htmlPath = path.join(this.tempDir, `temp_${Date.now()}.html`);
    const html = this.generateHTML(presentation);

    fs.writeFileSync(htmlPath, html);

    const browser = await puppeteer.launch({
      headless: true,
      args: ['--no-sandbox', '--disable-setuid-sandbox'],
    });

    try {
      const page = await browser.newPage();
      await page.goto(`file://${path.resolve(htmlPath)}`, {
        waitUntil: 'networkidle0',
      });

      await page.setViewport({ width: 1280, height: 720 });

      // Ensure output directory exists
      const outputDir = path.dirname(outputPath);
      if (!fs.existsSync(outputDir)) {
        fs.mkdirSync(outputDir, { recursive: true });
      }

      await page.pdf({
        path: outputPath,
        width: '1280px',
        height: '720px',
        printBackground: true,
        pageRanges: '1-' + presentation.slides.length,
      });
    } finally {
      await browser.close();

      // Clean up temp HTML file
      try {
        fs.unlinkSync(htmlPath);
      } catch { }
    }

    return outputPath;
  }

  /**
   * Add a slide to PPTX
   */
  private async addSlide(
    pptx: PptxGenJS,
    slideData: any,
    presentation: GeneratedPresentation
  ): Promise<void> {
    const slide = pptx.addSlide();

    // Find the template for this slide
    const template = presentation.template.slides.find(
      (t) => t._internal?.id === slideData.layoutId
    );

    if (!template) {
      console.warn(`Template not found for slide: ${slideData.layoutId}`);
      return;
    }

    // Store current template for icon color extraction
    this.currentSlideTemplate = template;

    // Set background if specified
    if (template._internal?.background) {
      slide.background = { color: template._internal.background.color.replace('#', '') };
    }

    // Render elements from the new clean format
    if (template.elements && template.elements.length > 0) {
      // Track element indices by type for array distribution
      const elementIndices: Record<string, number> = {};

      for (const element of template.elements) {
        // Track which index this is for this element type
        const elementType = element.type;
        if (!elementIndices[elementType]) {
          elementIndices[elementType] = 0;
        }
        const elementIndex = elementIndices[elementType];
        elementIndices[elementType]++;

        await this.addElementToSlide(slide, element, slideData.content, elementIndex);
      }
    } else {
      // Fallback to old format (internal shapes) if available
      const elementIndices: Record<string, number> = {};
      for (const shape of template._internal?.shapes || []) {
        const shapeType = shape.shapeType;
        if (!elementIndices[shapeType]) {
          elementIndices[shapeType] = 0;
        }
        const elementIndex = elementIndices[shapeType];
        elementIndices[shapeType]++;

        await this.addShapeToSlide(slide, shape, slideData.content, elementIndex);
      }
    }

    // Add notes if present
    if (slideData.note) {
      slide.addNotes(slideData.note);
    }
  }

  /**
   * Add an element to slide (new clean format)
   */
  private async addElementToSlide(
    slide: any,
    element: any,
    content: Record<string, any>,
    elementIndex: number = 0
  ): Promise<void> {
    // Convert pixels to inches (element positions are in pixels)
    const PX_TO_INCHES = 1 / 96;  // Standard screen DPI
    const position = {
      x: element.position.x * PX_TO_INCHES,
      y: element.position.y * PX_TO_INCHES,
      w: element.position.w * PX_TO_INCHES,
      h: element.position.h * PX_TO_INCHES,
    };

    switch (element.type) {
      case 'title':
      case 'subtitle':
      case 'body':
        this.addTextElement(slide, element, content, position, elementIndex);
        break;
      case 'shape':
        this.addShapeElement(slide, element, position);
        break;
      case 'icon':
        await this.addIconElement(slide, element, content, position, elementIndex);
        break;
      case 'image':
        await this.addImageElement(slide, element, content, position, elementIndex);
        break;
      case 'table':
        this.addTableElement(slide, element, position);
        break;
      case 'chart':
        this.addChartElement(slide, element, position);
        break;
    }
  }

  /**
   * Add a shape to a slide (fallback for old format)
   */
  private async addShapeToSlide(
    slide: any,
    shape: Shape,
    content: Record<string, any>,
    elementIndex: number = 0
  ): Promise<void> {
    const position = {
      x: shape.position.left * PT_TO_INCHES,
      y: shape.position.top * PT_TO_INCHES,
      w: shape.position.width * PT_TO_INCHES,
      h: shape.position.height * PT_TO_INCHES,
    };

    // Check if autoshape is an icon
    if (shape.shapeType === 'autoshape' && (shape as AutoShape).isIcon) {
      await this.addIconShape(slide, shape as AutoShape, content, position);
      return;
    }

    if (shape.shapeType === 'textbox' || shape.shapeType === 'autoshape') {
      this.addTextShape(slide, shape as TextBox | AutoShape, content, position);
    } else if (shape.shapeType === 'picture') {
      await this.addPictureShape(slide, shape as Picture, content, position);
    }
  }

  /**
   * Add a text element (title, subtitle, body)
   */
  private addTextElement(
    slide: any,
    element: any,
    content: Record<string, any>,
    position: any,
    elementIndex: number = 0
  ): void {
    // Use intelligent content finder with index for array support
    let text = this.findContentForElement(element, content, elementIndex);

    // Debug: Log what we're trying to find
    if (!text && process.env.DEBUG_EXPORT) {
      console.log(`⚠ No text found for element type: ${element.type} (index: ${elementIndex})`);
      console.log(`  Available content keys: ${Object.keys(content).join(', ')}`);
      console.log(`  Element name: ${element.name || 'unnamed'}`);
    }

    if (!text) return;

    // Ensure text is a string
    if (typeof text !== 'string') {
      text = String(text);
    }

    // DON'T truncate - let pptxgenjs handle text fitting with autoFit
    // text = this.truncateTextForElement(text, element, position);

    const options: any = {
      ...position,
      fontSize: element.style?.fontSize || 16,
      color: (element.style?.color || '#000000').replace('#', ''),
      align: element.style?.alignment || 'left',
      valign: 'top',
      wrap: true,
      fit: 'shrink',
      autoFit: true,
    };

    if (element.style?.fontName) {
      options.fontFace = element.style.fontName;
    }
    if (element.style?.bold) {
      options.bold = true;
    }
    if (element.style?.italic) {
      options.italic = true;
    }
    if (element.style?.underline) {
      options.underline = { style: 'single' };
    }
    if (element.style?.backgroundColor) {
      options.fill = { color: element.style.backgroundColor.replace('#', '') };
    }

    // Handle bullet points if present
    if (text.includes('•') || text.includes('\n• ') || text.includes('\n- ')) {
      options.bullet = true;

      // Remove ALL decorations since pptxgenjs will add bullets automatically
      text = text
        .replace(/^[•\-\*\.\+\>]+\s*/gm, '')  // Remove all bullet symbols at line start
        .replace(/^\d+[\.\)]\s*/gm, '')       // Remove numbered lists (1. or 1))
        .trim();
    }

    slide.addText(text, options);
  }

  /**
   * Find content for an element intelligently (supports arrays for multiple elements)
   */
  private findContentForElement(
    element: any,
    content: Record<string, any>,
    elementIndex: number = 0
  ): string {
    // Direct type match
    if (content[element.type]) {
      const value = content[element.type];

      // If it's an array, return the element at the index
      if (Array.isArray(value)) {
        return value[elementIndex] || '';
      }

      // If it's a single value and this is the first element, use it
      if (elementIndex === 0) {
        return value;
      }

      // Otherwise, no content for this index
      return '';
    }

    // Try common content keys based on element type
    const typeToKeys: Record<string, string[]> = {
      'title': ['title', 'heading', 'header'],
      'subtitle': ['subtitle', 'subheading', 'subheader'],
      'body': ['body', 'content', 'text', 'description'],
      'text': ['text', 'content', 'body'],
    };

    const possibleKeys = typeToKeys[element.type] || [];
    for (const key of possibleKeys) {
      if (content[key]) {
        const value = content[key];

        // If it's an array, return the element at the index
        if (Array.isArray(value)) {
          return value[elementIndex] || '';
        }

        // If it's a single value and this is the first element, use it
        if (elementIndex === 0) {
          return value;
        }
      }
    }

    // Try element name if it exists
    if (element.name && content[element.name]) {
      const value = content[element.name];

      if (Array.isArray(value)) {
        return value[elementIndex] || '';
      }

      if (elementIndex === 0) {
        return value;
      }
    }

    // Fallback to element's default text
    return element.text || '';
  }

  /**
   * Truncate text to fit within element bounds
   */
  private truncateTextForElement(text: string, element: any, position: any): string {
    // Estimate characters per line based on element width and font size
    const fontSize = element.style?.fontSize || 16;
    const elementWidth = position.w; // in inches
    const elementHeight = position.h; // in inches

    // Rough estimation: 1 inch ≈ 12 characters for 12pt font
    // Adjust based on actual font size
    const charsPerLine = Math.floor(elementWidth * 12 * (12 / fontSize));
    const maxLines = Math.floor(elementHeight * 12 / fontSize);
    const maxChars = charsPerLine * maxLines;

    // If text is too long, truncate it
    if (text.length > maxChars) {
      // Try to truncate at word boundaries
      const truncated = text.substring(0, maxChars - 3);
      const lastSpace = truncated.lastIndexOf(' ');

      if (lastSpace > maxChars * 0.8) {
        // If we can truncate at a word boundary without losing too much text
        return truncated.substring(0, lastSpace) + '...';
      } else {
        // Otherwise, truncate at character boundary
        return truncated + '...';
      }
    }

    return text;
  }

  /**
   * Add a shape element
   */
  private addShapeElement(slide: any, element: any, position: any): void {
    const options: any = {
      ...position,
    };

    // Add fill color
    if (element.style?.fillColor) {
      options.fill = { color: element.style.fillColor.replace('#', '') };
    }

    // Add border
    if (element.style?.borderColor) {
      options.line = {
        color: element.style.borderColor.replace('#', ''),
        width: element.style?.borderWidth || 1,
      };
    }

    // Determine shape type based on border radius
    let shapeType = 'rect';
    if (element.style?.borderRadius) {
      if (element.style.borderRadius >= 9999) {
        // Very large radius indicates a circle/oval
        shapeType = 'ellipse';
      } else {
        // Normal rounded rectangle
        shapeType = 'roundRect';
      }
    }

    // Add border radius for rounded rectangles (convert pixels to inches)
    if (element.style?.borderRadius && element.style.borderRadius < 9999) {
      const PX_TO_INCHES = 1 / 96; // Standard screen DPI
      options.rectRadius = element.style.borderRadius * PX_TO_INCHES;
    }

    slide.addShape(shapeType, options);
  }

  /**
   * Add an icon element
   */
  private async addIconElement(
    slide: any,
    element: any,
    content: Record<string, any>,
    position: any,
    elementIndex: number = 0
  ): Promise<void> {
    // Try to find icon from content (supports array)
    let iconQuery = element.iconQuery || 'default';

    if (content.icon_query) {
      const value = content.icon_query;
      iconQuery = Array.isArray(value) ? (value[elementIndex] || 'default') : value;
    } else if (content.__icon_query__) {
      const value = content.__icon_query__;
      iconQuery = Array.isArray(value) ? (value[elementIndex] || 'default') : value;
    }

    // Ensure iconQuery is always a string
    if (typeof iconQuery !== 'string') {
      iconQuery = 'default';
    }

    // Use icon selector to find matching icon
    const icons = this.iconSelector?.searchIcons(iconQuery, 1);
    const icon = icons && icons.length > 0 ? icons[0] : null;

    if (icon) {
      try {
        // Get the text color from element style (if available)
        // If not available, try to find a color from nearby elements in slideTemplate
        let iconColor = element.style?.color;

        // If no color in element, try to extract from slide template
        if (!iconColor && this.currentSlideTemplate?.elements) {
          // Find first text element with a color
          for (const el of this.currentSlideTemplate.elements) {
            if (el.style?.color && el.style.color !== '#000000') {
              iconColor = el.style.color;
              break;
            }
          }
        }

        // Save icon SVG to temporary file with color applied
        const iconPath = this.iconSelector.saveIconToFile(
          icon,
          path.join(this.tempDir, 'icons'),
          iconColor // Pass the text color to apply to icon
        );

        // Add icon as an image
        slide.addImage({
          path: iconPath,
          ...position,
        });
      } catch (error) {
        console.warn(`Failed to add icon "${iconQuery}":`, error);
        // Fallback to colored rectangle
        slide.addShape('rect', {
          ...position,
          fill: { color: 'E0E7FF' },
        });
      }
    } else {
      console.warn(`No icon found for query: "${iconQuery}"`);
      // Fallback to colored rectangle
      slide.addShape('rect', {
        ...position,
        fill: { color: 'E5E7EB' },
      });
    }
  }

  /**
   * Add an image element
   */
  private async addImageElement(
    slide: any,
    element: any,
    content: Record<string, any>,
    position: any,
    elementIndex: number = 0
  ): Promise<void> {
    // Debug: Log what we're looking for
    if (process.env.DEBUG_EXPORT) {
      console.log(`\n  Adding image element (index: ${elementIndex}):`);
      console.log(`  Element imageUrl: ${element.imageUrl}`);
      console.log(`  Content keys: ${Object.keys(content).join(', ')}`);
      console.log(`  Content.image_url: ${content.image_url}`);
      console.log(`  Content.__image_url__: ${content.__image_url__}`);
    }

    // Find image URL and prompt from content (supports array)
    let imageUrl = element.imageUrl;
    let imagePrompt = element.imagePrompt;

    if (content.__image_url__ || content.image_url !== undefined) {
      const value = content.__image_url__ || content.image_url;

      // Handle null values (failed generation) and empty arrays
      if (value === null || (Array.isArray(value) && value.length === 0)) {
        if (process.env.DEBUG_EXPORT) {
          console.log(`  Image generation failed or no images generated`);
        }
      } else {
        imageUrl = Array.isArray(value) ? (value[elementIndex] || imageUrl) : value;

        if (process.env.DEBUG_EXPORT) {
          console.log(`  Found image URL: ${imageUrl}`);
        }
      }
    }

    if (content.__image_prompt__ || content.image_prompt) {
      const value = content.__image_prompt__ || content.image_prompt;
      imagePrompt = Array.isArray(value) ? (value[elementIndex] || imagePrompt) : value;
    }

    // Check if we have a valid image path
    const hasValidImage = imageUrl &&
      imageUrl.length >= 10 &&
      !imageUrl.includes('placeholder') &&
      !imageUrl.startsWith('__') &&
      (imageUrl.startsWith('http://') ||
        imageUrl.startsWith('https://') ||
        imageUrl.startsWith('/') ||
        imageUrl.match(/^[A-Za-z]:/) ||
        imageUrl.includes('temp/images') || // Allow temp directory images
        imageUrl.includes('.png') || // Allow PNG files
        imageUrl.includes('.jpg') || // Allow JPG files
        imageUrl.includes('.jpeg')); // Allow JPEG files


    if (hasValidImage && fs.existsSync(imageUrl)) {
      try {
        slide.addImage({
          path: imageUrl,
          ...position,
        });

        return;
      } catch (error) {
        // Fall through to placeholder
      }
    }

    // Create a placeholder rectangle
    const placeholderColors = ['E5E7EB', 'D1D5DB', 'F3F4F6', 'F9FAFB', 'E0E7FF', 'DBEAFE'];
    const randomColor = placeholderColors[Math.floor(Math.random() * placeholderColors.length)];

    slide.addShape('rect', {
      ...position,
      fill: { color: randomColor },
    });

    // Add image prompt as text overlay if available
    if (imagePrompt) {
      slide.addText(imagePrompt, {
        ...position,
        fontSize: 10,
        color: '6B7280',
        align: 'center',
        valign: 'middle',
      });
    }

  }

  /**
   * Add a table element
   */
  private addTableElement(slide: any, element: any, position: any): void {
    if (!element.tableData) return;

    const rows = element.tableData.cells || [];

    slide.addTable(rows, {
      ...position,
      border: { pt: 1, color: 'CCCCCC' },
      fontSize: 12,
      color: '000000',
    });
  }

  /**
   * Add a chart element
   */
  private addChartElement(slide: any, element: any, position: any): void {
    // Placeholder for chart - would need actual data
    slide.addShape('rect', {
      ...position,
      fill: { color: 'F3F4F6' },
    });

    slide.addText('[Chart Placeholder]', {
      ...position,
      fontSize: 14,
      color: '6B7280',
      align: 'center',
      valign: 'middle',
    });
  }

  /**
   * Add a text shape to slide
   */
  private addTextShape(
    slide: any,
    shape: TextBox | AutoShape,
    content: Record<string, any>,
    position: any
  ): void {
    const paragraphs = shape.paragraphs || [];
    if (paragraphs.length === 0) return;

    // Try to find matching content
    const text = this.findContentForShape(shape, content);
    if (!text) return;

    // Prepare text options with overflow prevention
    const options: any = {
      ...position,
      fontSize: 16,
      color: '000000',
      align: 'left',
      valign: 'top',
      wrap: true,           // Enable text wrapping
      fit: 'shrink',        // Shrink text to fit
      autoFit: true,        // Auto-fit text to shape
    };

    // Apply font from first paragraph
    if (paragraphs[0]?.font) {
      const font = paragraphs[0].font;
      // Use original font size but allow it to shrink if needed
      options.fontSize = font.size || 16;
      options.color = font.color?.replace('#', '') || '000000';
      options.bold = font.bold;
      options.italic = font.italic;
      options.underline = font.underline ? { style: 'single' } : undefined;
      if (font.name) {
        options.fontFace = font.name;
      }
    }

    // Apply alignment
    if (paragraphs[0]?.alignment) {
      options.align = paragraphs[0].alignment;
    }

    // Apply fill for autoshapes
    if (shape.shapeType === 'autoshape' && (shape as AutoShape).fill) {
      const fill = (shape as AutoShape).fill!;
      if (fill.color) {
        options.fill = {
          color: fill.color.replace('#', ''),
          transparency: (1 - (fill.opacity || 1)) * 100
        };
      }
    }

    slide.addText(text, options);
  }

  /**
   * Add a picture shape to slide
   */
  private async addPictureShape(
    slide: any,
    shape: Picture,
    content: Record<string, any>,
    position: any
  ): Promise<void> {
    // Check if this is an icon placeholder
    if (shape.isIcon) {
      await this.addIconShape(slide, shape, content, position);
      return;
    }

    // Find image URL from content
    const imageData = this.findImageForShape(shape, content);

    let imagePath: string | null = null;
    let imagePrompt: string | null = null;

    if (imageData) {
      imagePath = imageData.__image_url__ || null;
      imagePrompt = imageData.__image_prompt__ || null;
    }

    // Check if we have a valid image path
    const hasValidImage = imagePath &&
      imagePath.length >= 10 &&
      !imagePath.includes('placeholder') &&
      !imagePath.startsWith('__') &&
      (imagePath.startsWith('http://') ||
        imagePath.startsWith('https://') ||
        imagePath.startsWith('/') ||
        imagePath.match(/^[A-Za-z]:/));

    if (hasValidImage && fs.existsSync(imagePath!)) {
      // Add actual image if it exists
      try {
        slide.addImage({
          path: imagePath,
          ...position,
        });
        return;
      } catch (error) {
        // Fall through to placeholder
      }
    }

    // Create a placeholder rectangle with a subtle color
    // This ensures images are visually represented even without actual image files
    const placeholderColors = ['E5E7EB', 'D1D5DB', 'F3F4F6', 'F9FAFB', 'E0E7FF', 'DBEAFE'];
    const randomColor = placeholderColors[Math.floor(Math.random() * placeholderColors.length)];

    slide.addShape('rect', {
      ...position,
      fill: { color: randomColor },
      line: { color: 'D1D5DB', width: 1 },
    });

    // Optionally add the image prompt as text overlay if available
    if (imagePrompt && imagePrompt.length < 100) {
      slide.addText(imagePrompt, {
        ...position,
        fontSize: 12,
        color: '6B7280',
        align: 'center',
        valign: 'middle',
        italic: true,
      });
    }
  }

  /**
   * Add an icon shape to the slide
   */
  private async addIconShape(
    slide: any,
    shape: Picture | AutoShape,
    content: Record<string, any>,
    position: any
  ): Promise<void> {
    // Find icon query from content
    let iconQuery = shape.iconQuery || 'default';

    // Try to find __icon_query__ field in content
    for (const key of Object.keys(content)) {
      const value = content[key];
      if (typeof value === 'object' && value.__icon_query__) {
        iconQuery = value.__icon_query__;
        delete content[key];
        break;
      } else if (key.includes('icon') && typeof value === 'string') {
        iconQuery = value;
        delete content[key];
        break;
      }
    }

    // Search for icons
    const icons = this.iconSelector.searchIcons(iconQuery, 1);
    const icon = icons[0] || this.iconSelector.getRandomIcon();

    if (!icon) {
      console.warn(`No icon found for query: "${iconQuery}"`);
      // Fallback to a colored rectangle
      slide.addShape('rect', {
        ...position,
        fill: { color: 'E5E7EB' },
        line: { color: 'D1D5DB', width: 1 },
      });
      return;
    }

    // Try to extract color from shape (for old format compatibility)
    let shapeColor: string | undefined;
    if (shape.shapeType === 'autoshape' && (shape as AutoShape).fill?.color) {
      shapeColor = `#${(shape as AutoShape).fill!.color}`;
    }

    // Save icon SVG to temporary file with color applied
    const iconPath = this.iconSelector.saveIconToFile(
      icon,
      path.join(this.tempDir, 'icons'),
      shapeColor
    );

    try {
      // Add icon as an image
      slide.addImage({
        path: iconPath,
        ...position,
      });
    } catch (error) {
      console.warn(`Failed to add icon: ${error}`);
      // Fallback to colored rectangle
      slide.addShape('rect', {
        ...position,
        fill: { color: 'E5E7EB' },
        line: { color: 'D1D5DB', width: 1 },
      });
    }
  }

  /**
   * Find content for a shape
   */
  private findContentForShape(
    shape: TextBox | AutoShape,
    content: Record<string, any>
  ): string {
    // Try to match based on typical field names
    const possibleKeys = ['title', 'content', 'text', 'heading', 'subtitle', 'body'];

    for (const key of possibleKeys) {
      if (content[key] && typeof content[key] === 'string') {
        const value = content[key];
        delete content[key]; // Remove so we don't reuse
        return value;
      }
    }

    // If no match, try any string value
    for (const key of Object.keys(content)) {
      if (typeof content[key] === 'string') {
        const value = content[key];
        delete content[key];
        return value;
      }
    }

    return '';
  }

  /**
   * Find image for a shape
   */
  private findImageForShape(
    shape: Picture,
    content: Record<string, any>
  ): any {
    // Try to find image objects
    for (const key of Object.keys(content)) {
      const value = content[key];
      if (typeof value === 'object' && value.__image_url__) {
        delete content[key]; // Remove so we don't reuse
        return value;
      }
    }

    return null;
  }

  /**
   * Generate HTML for PDF export
   */
  private generateHTML(presentation: GeneratedPresentation): string {
    const slides = presentation.slides
      .map((slide, index) => {
        const template = presentation.template.slides.find(
          (t) => t._internal?.id === slide.layoutId
        );

        const bgColor = template?._internal?.background?.color || '#FFFFFF';

        return `
      <div class="slide" style="background-color: ${bgColor}">
        <div class="slide-number">${index + 1}</div>
        ${this.generateSlideHTML(slide, template)}
      </div>
    `;
      })
      .join('');

    return `
        <!DOCTYPE html>
        <html>
        <head>
          <meta charset="UTF-8">
          <style>
            * {
              margin: 0;
              padding: 0;
              box-sizing: border-box;
            }
            
            body {
              font-family: Arial, sans-serif;
              background: #000;
            }
            
            .slide {
              width: 1280px;
              height: 720px;
              position: relative;
              page-break-after: always;
              overflow: hidden;
            }
            
            .slide-number {
              position: absolute;
              bottom: 20px;
              right: 20px;
              font-size: 14px;
              color: #666;
            }
            
            .text-box {
              position: absolute;
              padding: 10px;
              word-wrap: break-word;
            }
            
            .picture-box {
              position: absolute;
              object-fit: cover;
            }
          </style>
        </head>
        <body>
          ${slides}
        </body>
        </html>
    `;
  }

  /**
   * Generate HTML for a single slide
   */
  private generateSlideHTML(slideData: any, template: any): string {
    if (!template) return '';

    const shapes = template.shapes || [];
    const content = { ...slideData.content };

    return shapes
      .map((shape: Shape) => {
        if (shape.shapeType === 'textbox' || shape.shapeType === 'autoshape') {
          return this.generateTextShapeHTML(shape as TextBox, content);
        } else if (shape.shapeType === 'picture') {
          return this.generatePictureShapeHTML(shape as Picture, content);
        }
        return '';
      })
      .join('');
  }

  /**
   * Generate HTML for text shape
   */
  private generateTextShapeHTML(shape: TextBox, content: Record<string, any>): string {
    const text = this.findContentForShape(shape, content);
    const pos = shape.position;
    const paragraph = shape.paragraphs?.[0];
    const font = paragraph?.font;

    const styles = [
      `left: ${pos.left}px`,
      `top: ${pos.top}px`,
      `width: ${pos.width}px`,
      `height: ${pos.height}px`,
    ];

    if (font) {
      styles.push(`font-size: ${font.size}px`);
      styles.push(`color: #${font.color}`);
      styles.push(`font-family: ${font.name}`);
      if (font.bold) styles.push('font-weight: bold');
      if (font.italic) styles.push('font-style: italic');
    }

    if (paragraph?.alignment) {
      styles.push(`text-align: ${paragraph.alignment}`);
    }

    return `<div class="text-box" style="${styles.join('; ')}">${this.escapeHtml(
      text
    )}</div>`;
  }

  /**
   * Generate HTML for picture shape
   */
  private generatePictureShapeHTML(shape: Picture, content: Record<string, any>): string {
    const imageData = this.findImageForShape(shape, content);
    if (!imageData || !imageData.__image_url__) return '';

    const pos = shape.position;
    const styles = [
      `left: ${pos.left}px`,
      `top: ${pos.top}px`,
      `width: ${pos.width}px`,
      `height: ${pos.height}px`,
    ];

    return `<img class="picture-box" src="${imageData.__image_url__}" style="${styles.join(
      '; '
    )}" />`;
  }

  /**
   * Escape HTML special characters
   */
  private escapeHtml(text: string): string {
    return text
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#039;')
      .replace(/\n/g, '<br>');
  }
}


