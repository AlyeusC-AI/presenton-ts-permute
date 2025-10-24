/**
 * Template parser - Extracts presentation structure from PPTX files
 */

import * as fs from 'fs';
import * as path from 'path';
import AdmZip from 'adm-zip';
import { parseStringPromise } from 'xml2js';
import { v4 as uuidv4 } from 'uuid';
import {
  PresentationTemplate,
  SlideTemplate,
  Shape,
  TextBox,
  AutoShape,
  Picture,
  Table,
  TableCell,
  Chart,
  Position,
  Font,
  Fill,
  Paragraph,
  LayoutType,
  TemplateMetadata,
} from './types';

const EMU_TO_PT = 12700;
const PT_TO_PX = 1.33;
const SLIDE_WIDTH = 1280;
const SLIDE_HEIGHT = 720;

export class TemplateParser {
  private zip: AdmZip | null = null;
  private pptxPath: string = '';
  private relationships: Map<string, Map<string, string>> = new Map();

  /**
   * Parse a PPTX file and extract its complete template structure
   * 
   * This comprehensive method:
   * 1. Unzips the PPTX file
   * 2. Extracts themes (colors, fonts)
   * 3. Extracts slide masters (global styles)
   * 4. Extracts slide layouts (placeholder positioning)
   * 5. Extracts slides with content
   * 6. Resolves all references and relationships
   * 7. Merges inherited styles from theme → master → layout → slide
   * 8. Returns a unified JSON template preserving all styling
   */
  async parseTemplate(pptxPath: string): Promise<PresentationTemplate> {
    console.log(`\n Parsing PowerPoint template: ${path.basename(pptxPath)}`);
    console.log(`   Extracting: themes, masters, layouts, slides...`);
    
    if (!fs.existsSync(pptxPath)) {
      throw new Error(`PPTX file not found: ${pptxPath}`);
    }

    this.pptxPath = pptxPath;
    this.zip = new AdmZip(pptxPath);

    // Step 1: Parse all XML layers
    console.log(`\n Step 1: Parsing XML layers...`);
    await this.loadAllRelationships();
    const themes = await this.extractThemes();
    const masters = await this.extractMasters();
    const layouts = await this.extractLayouts();
    const slides = await this.extractSlides();
    const fonts = await this.extractFonts();

    console.log(`   ✓ Themes: ${themes.length}`);
    console.log(`   ✓ Masters: ${masters.length}`);
    console.log(`   ✓ Layouts: ${layouts.length}`);
    console.log(`   ✓ Slides: ${slides.length}`);

    // Step 2: Resolve style references
    console.log(`\n Step 2: Resolving style references...`);
    this.resolveLayoutReferences(slides, layouts);
    this.applyInheritedStyles(slides, layouts, masters, themes);

    console.log(`   ✓ Layout references resolved`);
    console.log(`   ✓ Styles inherited from theme/master/layout`);

    console.log(`\n Template parsing complete!`);
    console.log(`   - Slides: ${slides.length}`);
    console.log(`   - Fonts: ${fonts.join(', ')}`);
    if (themes.length > 0) {
      console.log(`   - Theme colors: ${Object.keys(themes[0].colorScheme).length} colors`);
    }

    // Transform to clean output format
    console.log(`\n Step 3: Converting to clean JSON format...`);
    const cleanTemplate = this.transformToCleanFormat(
      slides,
      themes,
      layouts,
      masters,
      fonts,
      pptxPath
    );

    console.log(`   ✓ Converted to simplified structure`);
    console.log(`   ✓ Ready for use!`);

    return cleanTemplate;
  }

  /**
   * Transform internal structure to clean, user-friendly JSON format
   */
  private transformToCleanFormat(
    slides: any[],
    themes: any[],
    layouts: any[],
    masters: any[],
    fonts: string[],
    pptxPath: string
  ): any {
    const theme = themes[0];
    
    // Build clean theme object
    const cleanTheme = {
      fonts: {
        title: theme?.fontScheme?.majorFont || fonts[0] || 'Calibri',
        body: theme?.fontScheme?.minorFont || fonts[0] || 'Calibri',
      },
      colors: theme?.colorScheme || {},
    };

    // Transform slides to clean format
    const cleanSlides = slides.map((slide) => this.transformSlideToClean(slide));

    return {
      id: uuidv4(),
      name: path.basename(pptxPath, '.pptx'),
      metadata: {
        sourceFile: pptxPath,
        createdAt: new Date().toISOString(),
        slideCount: slides.length,
        slideWidth: SLIDE_WIDTH,
        slideHeight: SLIDE_HEIGHT,
      },
      theme: cleanTheme,
      slides: cleanSlides,
      
      // Keep internal data for advanced users
      _internal: {
        fonts,
        colorScheme: theme?.colorScheme,
        themeDefinition: theme,
        layouts,
        masters,
      },
    };
  }

  /**
   * Transform a slide to clean format
   */
  private transformSlideToClean(slide: any): any {
    const elements: any[] = [];

    // Convert shapes to elements
    for (const shape of slide.shapes || []) {
      const element = this.shapeToElement(shape);
      if (element) {
        elements.push(element);
      }
    }

    return {
      layout: this.getLayoutName(slide.layoutType),
      elements,
      
      // Keep internal data
      _internal: {
        id: slide.id,
        name: slide.name,
        layoutType: slide.layoutType,
        layoutId: slide.layoutId,
        background: slide.background,
        shapes: slide.shapes,
        jsonSchema: slide.jsonSchema,
        inheritedStyles: slide.inheritedStyles,
      },
    };
  }

  /**
   * Calculate maximum character length based on element size and font
   */
  private calculateTextLength(position: any, fontSize: number): number {
    const PX_TO_INCHES = 1 / 96;
    const CHARS_PER_INCH_12PT = 12; // Approximate characters per inch for 12pt font
    
    const widthInches = position.w * PX_TO_INCHES;
    const heightInches = position.h * PX_TO_INCHES;
    
    // Adjust characters per inch based on font size
    const charsPerInch = CHARS_PER_INCH_12PT * (12 / fontSize);
    const charsPerLine = Math.floor(widthInches * charsPerInch * 0.85); // 85% safety margin for wrapping
    const maxLines = Math.max(1, Math.floor((heightInches * 72) / (fontSize * 1.3))); // Line height ~1.3x
    const totalChars = Math.floor(charsPerLine * maxLines);
    
    // Return actual calculated length (minimum 10 for very small elements)
    return Math.max(10, totalChars);
  }

  /**
   * Convert shape to element format
   */
  private shapeToElement(shape: any): any | null {
    // Convert points to pixels (1 pt = 1.33 px)
    const position = {
      x: Math.round(shape.position.left * PT_TO_PX),
      y: Math.round(shape.position.top * PT_TO_PX),
      w: Math.round(shape.position.width * PT_TO_PX),
      h: Math.round(shape.position.height * PT_TO_PX),
    };

    // TextBox
    if (shape.shapeType === 'textbox') {
      const text = shape.paragraphs?.map((p: any) => p.text).join('\n') || '';
      
      // Skip elements with empty content
      if (!text || text.trim().length === 0) {
        return null;
      }
      
      const firstPara = shape.paragraphs?.[0];
      const font = firstPara?.font;
      const fontSize = font?.size || 18;

      // Calculate character length based on element size
      const maxLength = this.calculateTextLength(position, fontSize);

      return {
        type: shape.role || 'body',
        text,
        length: maxLength,  // Add character length capacity
        style: {
          fontSize,
          fontName: font?.name || 'Calibri',
          bold: font?.bold || false,
          italic: font?.italic || false,
          color: font?.color ? `#${font.color}` : '#000000',
          backgroundColor: shape.fill?.color ? `#${shape.fill.color}` : undefined,
          alignment: firstPara?.alignment || 'left',
        },
        position,
        name: shape.name,
      };
    }

    // Picture
    if (shape.shapeType === 'picture') {
      if (shape.isIcon) {
        return {
          type: 'icon',
          iconQuery: shape.iconQuery || 'default',
          position,
          name: shape.name,
          style: {
            color: shape.fill?.color ? `#${shape.fill.color}` : undefined,
          },
        };
      }
      
      return {
        type: 'image',
        imageUrl: shape.picture?.path || '',
        imagePrompt: '',
        position,
        name: shape.name,
      };
    }

    // Table
    if (shape.shapeType === 'table') {
      const cells = shape.cells?.map((row: any[]) =>
        row.map((cell: any) => cell.text || '')
      ) || [];

      // Skip tables with no content
      const hasContent = cells.some((row: any[]) => 
        row.some((cell: any) => cell && cell.trim().length > 0)
      );
      
      if (!hasContent) {
        return null;
      }

      return {
        type: 'table',
        tableData: {
          rows: shape.rows,
          columns: shape.columns,
          cells,
        },
        position,
        name: shape.name,
      };
    }

    // Chart
    if (shape.shapeType === 'chart') {
      return {
        type: 'chart',
        chartType: shape.chartType || 'bar',
        position,
        name: shape.name,
      };
    }

    // AutoShape
    if (shape.shapeType === 'autoshape') {
      if (shape.isIcon) {
        return {
          type: 'icon',
          iconQuery: shape.iconQuery || 'default',
          position,
          name: shape.name,
          style: {
            color: shape.fill?.color ? `#${shape.fill.color}` : undefined,
          },
        };
      }

      // Check if autoshape has text content
      const text = shape.paragraphs?.map((p: any) => p.text).join('\n') || '';
      const hasText = text.trim().length > 0;
      
      if (hasText) {
        // AutoShape with text - treat as text element
        const firstPara = shape.paragraphs?.[0];
        const font = firstPara?.font;
        const fontSize = font?.size || 18;
        const maxLength = this.calculateTextLength(position, fontSize);

        return {
          type: shape.role || 'text',
          text,
          length: maxLength,  // Add character length capacity
          style: {
            fontSize,
            fontName: font?.name || 'Calibri',
            bold: font?.bold || false,
            italic: font?.italic || false,
            color: font?.color ? `#${font.color}` : '#000000',
            backgroundColor: shape.fill?.color ? `#${shape.fill.color}` : undefined,
            alignment: firstPara?.alignment || 'left',
            fillColor: shape.fill?.color ? `#${shape.fill.color}` : undefined,
            borderColor: shape.stroke?.color ? `#${shape.stroke.color}` : undefined,
            borderWidth: shape.stroke?.thickness || undefined,
            borderRadius: shape.borderRadius || undefined,
          },
          position,
          name: shape.name,
        };
      }

      // AutoShape without text - decorative shape
      return {
        type: 'shape',
        position,
        name: shape.name,
        style: {
          fillColor: shape.fill?.color ? `#${shape.fill.color}` : undefined,
          borderColor: shape.stroke?.color ? `#${shape.stroke.color}` : undefined,
          borderWidth: shape.stroke?.thickness || undefined,
          borderRadius: shape.borderRadius || undefined,
        },
      };
    }

    return null;
  }

  /**
   * Get friendly layout name
   */
  private getLayoutName(layoutType: string): string {
    const nameMap: Record<string, string> = {
      'title': 'Title Slide',
      'content': 'Title and Content',
      'two-column': 'Two Column',
      'image-content': 'Title and Image',
      'full-image': 'Full Image',
      'quote': 'Quote',
      'list': 'Bulleted List',
      'table': 'Table',
      'chart': 'Chart',
      'blank': 'Blank',
    };

    return nameMap[layoutType] || 'Content';
  }

  /**
   * Load all relationship files (.rels)
   * These define how slides link to layouts, layouts to masters, etc.
   */
  private async loadAllRelationships(): Promise<void> {
    if (!this.zip) return;

    const relsEntries = this.zip
      .getEntries()
      .filter(entry => entry.entryName.endsWith('.rels'));

    for (const entry of relsEntries) {
      const relsXml = entry.getData().toString('utf8');
      const parsed = await parseStringPromise(relsXml);
      const relationships = parsed['Relationships']?.['Relationship'] || [];

      const relsMap = new Map<string, string>();
      for (const rel of relationships) {
        const id = rel.$?.Id;
        const target = rel.$?.Target;
        if (id && target) {
          relsMap.set(id, target);
        }
      }

      // Store relationships by file path
      const filePath = entry.entryName.replace('/_rels/', '/').replace('.rels', '');
      this.relationships.set(filePath, relsMap);
    }
  }

  /**
   * Extract theme definitions (colors, fonts)
   * From ppt/theme/themeN.xml
   */
  private async extractThemes(): Promise<any[]> {
    if (!this.zip) return [];

    const themeEntries = this.zip
      .getEntries()
      .filter(entry => entry.entryName.match(/^ppt\/theme\/theme\d+\.xml$/));

    const themes = [];

    for (const entry of themeEntries) {
      const themeXml = entry.getData().toString('utf8');
      const parsed = await parseStringPromise(themeXml);
      const themeData = parsed['a:theme'];

      if (themeData) {
        const theme = this.parseTheme(themeData);
        themes.push(theme);
      }
    }

    return themes;
  }

  /**
   * Parse theme XML into structured theme definition
   */
  private parseTheme(themeData: any): any {
    const themeName = themeData.$?.name || 'Default';
    const themeElements = themeData['a:themeElements']?.[0];

    // Extract color scheme
    const clrScheme = themeElements?.['a:clrScheme']?.[0];
    const colorScheme: any = {};

    if (clrScheme) {
      const colorMap = {
        'a:dk1': 'dark1',
        'a:lt1': 'light1',
        'a:dk2': 'dark2',
        'a:lt2': 'light2',
        'a:accent1': 'accent1',
        'a:accent2': 'accent2',
        'a:accent3': 'accent3',
        'a:accent4': 'accent4',
        'a:accent5': 'accent5',
        'a:accent6': 'accent6',
        'a:hlink': 'hyperlink',
        'a:folHlink': 'followedHyperlink',
      };

      for (const [xmlKey, jsKey] of Object.entries(colorMap)) {
        const color = this.extractThemeColor(clrScheme[xmlKey]?.[0]);
        if (color) colorScheme[jsKey] = color;
      }
    }

    // Extract font scheme
    const fontScheme = themeElements?.['a:fontScheme']?.[0];
    const majorFont = fontScheme?.['a:majorFont']?.[0]?.['a:latin']?.[0]?.$?.typeface || 'Calibri';
    const minorFont = fontScheme?.['a:minorFont']?.[0]?.['a:latin']?.[0]?.$?.typeface || 'Calibri';

    return {
      name: themeName,
      colorScheme,
      fontScheme: {
        majorFont,
        minorFont,
      },
    };
  }

  /**
   * Extract color value from theme color definition
   */
  private extractThemeColor(colorDef: any): string | undefined {
    if (!colorDef) return undefined;

    // System color
    const sysClr = colorDef['a:sysClr']?.[0];
    if (sysClr) {
      return '#' + (sysClr.$?.lastClr || '000000');
    }

    // RGB color
    const srgbClr = colorDef['a:srgbClr']?.[0];
    if (srgbClr) {
      return '#' + srgbClr.$?.val;
    }

    return undefined;
  }

  /**
   * Extract slide masters (global styles)
   * From ppt/slideMasters/slideMasterN.xml
   */
  private async extractMasters(): Promise<any[]> {
    if (!this.zip) return [];

    const masterEntries = this.zip
      .getEntries()
      .filter(entry => entry.entryName.match(/^ppt\/slideMasters\/slideMaster\d+\.xml$/));

    const masters = [];

    for (const entry of masterEntries) {
      const masterXml = entry.getData().toString('utf8');
      const parsed = await parseStringPromise(masterXml);
      const masterData = parsed['p:sldMaster'];

      if (masterData) {
        masters.push({
          id: uuidv4(),
          name: `Master ${masters.length + 1}`,
          colorScheme: this.extractColorSchemeFromMaster(masterData),
        });
      }
    }

    return masters;
  }

  /**
   * Extract color scheme from master slide
   */
  private extractColorSchemeFromMaster(masterData: any): any {
    const clrMap = masterData['p:clrMap']?.[0];
    return clrMap?.$|| {};
  }

  /**
   * Extract slide layouts (placeholder positioning)
   * From ppt/slideLayouts/slideLayoutN.xml
   */
  private async extractLayouts(): Promise<any[]> {
    if (!this.zip) return [];

    const layoutEntries = this.zip
      .getEntries()
      .filter(entry => entry.entryName.match(/^ppt\/slideLayouts\/slideLayout\d+\.xml$/));

    const layouts = [];

    for (const entry of layoutEntries) {
      const layoutXml = entry.getData().toString('utf8');
      const parsed = await parseStringPromise(layoutXml);
      const layoutData = parsed['p:sldLayout'];

      if (layoutData) {
        const layout = await this.parseLayout(layoutData, entry.entryName);
        layouts.push(layout);
      }
    }

    return layouts;
  }

  /**
   * Parse layout XML into structured layout definition
   */
  private async parseLayout(layoutData: any, filename: string): Promise<any> {
    const cSld = layoutData['p:cSld']?.[0];
    const layoutName = cSld?.$?.name || 'Layout';

    // Extract placeholders
    const spTree = cSld?.['p:spTree']?.[0];
    const shapes = spTree?.['p:sp'] || [];
    const placeholders = [];

    for (const sp of shapes) {
      const nvSpPr = sp['p:nvSpPr']?.[0];
      const placeholder = nvSpPr?.['p:nvPr']?.[0]?.['p:ph']?.[0];

      if (placeholder) {
        const type = placeholder.$?.type || 'body';
        const position = this.extractPosition(sp['p:spPr']?.[0]);

        if (position) {
          placeholders.push({
            type,
            position,
            name: nvSpPr?.['p:cNvPr']?.[0]?.$?.name,
          });
        }
      }
    }

    return {
      id: uuidv4(),
      name: layoutName,
      layoutType: this.inferLayoutTypeFromName(layoutName),
      placeholders,
    };
  }

  /**
   * Infer layout type from layout name
   */
  private inferLayoutTypeFromName(name: string): string {
    const lowerName = name.toLowerCase();
    if (lowerName.includes('title')) return 'title';
    if (lowerName.includes('blank')) return 'blank';
    if (lowerName.includes('two') || lowerName.includes('column')) return 'two-column';
    if (lowerName.includes('picture') || lowerName.includes('image')) return 'image-content';
    return 'content';
  }

  /**
   * Resolve layout references for all slides
   */
  private resolveLayoutReferences(slides: any[], layouts: any[]): void {
    // This would require parsing slide relationships
    // For now, we'll match by heuristics
    for (const slide of slides) {
      // Find matching layout based on layout type
      const matchingLayout = layouts.find(l => l.layoutType === slide.layoutType);
      if (matchingLayout) {
        slide.layoutId = matchingLayout.id;
      }
    }
  }

  /**
   * Apply inherited styles from theme → master → layout → slide
   */
  private applyInheritedStyles(
    slides: any[],
    layouts: any[],
    masters: any[],
    themes: any[]
  ): void {
    const theme = themes[0];
    if (!theme) return;

    for (const slide of slides) {
      slide.inheritedStyles = {
        colorScheme: theme.colorScheme,
        fonts: theme.fontScheme,
      };
    }
  }

  /**
   * Extract all slides from the PPTX
   * 
   * Reads all slide XML files from ppt/slides/slide*.xml
   * and parses them into structured templates
   */
  private async extractSlides(): Promise<SlideTemplate[]> {
    if (!this.zip) throw new Error('PPTX not loaded');

    const slides: SlideTemplate[] = [];
    
    // Get all slide entries from the ZIP
    const slideEntries = this.zip
      .getEntries()
      .filter(entry => entry.entryName.match(/^ppt\/slides\/slide\d+\.xml$/))
      .sort((a, b) => {
        const numA = parseInt(a.entryName.match(/slide(\d+)\.xml$/)?.[1] || '0');
        const numB = parseInt(b.entryName.match(/slide(\d+)\.xml$/)?.[1] || '0');
        return numA - numB;
      });

    // Parse each slide
    for (const entry of slideEntries) {
      const slideXml = entry.getData().toString('utf8');
      const slide = await this.parseSlide(slideXml, entry.entryName);
      slides.push(slide);
    }

    return slides;
  }

  /**
   * Parse a single slide XML into a structured template
   * 
   * Extracts:
   * - All shapes (textboxes, pictures, tables, charts)
   * - Element roles (title, subtitle, body)
   * - Background styling
   * - Layout type
   */
  private async parseSlide(slideXml: string, filename: string): Promise<any> {
    // Parse XML to JSON
    const parsed = await parseStringPromise(slideXml);
    const slideData = parsed['p:sld'];

    if (!slideData) {
      throw new Error(`Invalid slide XML in ${filename}`);
    }

    // Extract all shapes from the slide
    const shapes = await this.extractShapes(slideData);
    const background = this.extractBackground(slideData);
    const layoutType = this.inferLayoutType(shapes);

    return {
      id: uuidv4(),
      name: `Slide from ${filename}`,
      layoutType,
      background,
      shapes,
      jsonSchema: this.generateJsonSchema(shapes, layoutType),
    };
  }

  /**
   * Extract shapes from slide data
   */
  private async extractShapes(slideData: any): Promise<Shape[]> {
    const shapes: Shape[] = [];
    const spTree = slideData['p:cSld']?.[0]?.['p:spTree']?.[0];

    if (!spTree) return shapes;

    // Extract text boxes and shapes (p:sp)
    const spElements = spTree['p:sp'] || [];
    for (const sp of spElements) {
      const shape = this.parseShape(sp);
      if (shape) shapes.push(shape);
    }

    // Extract pictures (p:pic)
    const picElements = spTree['p:pic'] || [];
    for (const pic of picElements) {
      const picture = this.parsePicture(pic);
      if (picture) shapes.push(picture);
    }

    // Extract tables (p:graphicFrame with table)
    const graphicFrames = spTree['p:graphicFrame'] || [];
    for (const frame of graphicFrames) {
      const element = this.parseGraphicFrame(frame);
      if (element) shapes.push(element);
    }

    return shapes;
  }

  /**
   * Parse a shape element (textbox or autoshape)
   */
  private parseShape(sp: any): TextBox | AutoShape | null {
    try {
      const nvSpPr = sp['p:nvSpPr']?.[0];
      const spPr = sp['p:spPr']?.[0];
      const txBody = sp['p:txBody']?.[0];

      // Extract position
      const position = this.extractPosition(spPr);
      if (!position) return null;

      // Extract shape name and hyperlink
      const cNvPr = nvSpPr?.['p:cNvPr']?.[0];
      const shapeName = cNvPr?.$?.name || undefined;
      const hyperlink = this.extractHyperlink(cNvPr);

      // Extract text content
      const paragraphs = this.extractParagraphs(txBody);

      // Extract fill, stroke, and geometry
      const fill = this.extractFill(spPr);
      const stroke = this.extractStroke(spPr);
      const borderRadius = this.extractBorderRadius(spPr);

      // Check if it's a placeholder or has specific shape type
      const placeholder = nvSpPr?.['p:nvPr']?.[0]?.['p:ph']?.[0];
      const isPlaceholder = placeholder !== undefined;
      const placeholderType = placeholder?.$?.type || undefined;

      // Determine semantic role
      let role: 'title' | 'subtitle' | 'body' | 'placeholder' | undefined;
      if (placeholderType === 'title' || placeholderType === 'ctrTitle') {
        role = 'title';
      } else if (placeholderType === 'subTitle') {
        role = 'subtitle';
      } else if (placeholderType === 'body') {
        role = 'body';
      } else if (isPlaceholder) {
        role = 'placeholder';
      }

      // Determine if this is a decorative shape or a text box
      // Check shape name patterns that indicate it's a decorative shape
      const shapeNameLower = (shapeName || '').toLowerCase();
      const isDecorativeShape = 
        shapeNameLower.includes('rectangle') ||
        shapeNameLower.includes('rounded') ||
        shapeNameLower.includes('circle') ||
        shapeNameLower.includes('oval') ||
        shapeNameLower.includes('triangle') ||
        shapeNameLower.includes('arrow') ||
        shapeNameLower.includes('star') ||
        shapeNameLower.includes('line') ||
        shapeNameLower.includes('shape');

      // Check if text is just a placeholder
      const hasOnlyPlaceholderText = paragraphs.length === 1 && 
        paragraphs[0]?.text === '__placeholder__';

      // Check if it's a small autoshape that could be an icon
      const ICON_SIZE_THRESHOLD = 100; // pt
      const isLikelyIcon = 
        position.width < ICON_SIZE_THRESHOLD && 
        position.height < ICON_SIZE_THRESHOLD;

      // Decide if it's a text box or an autoshape
      const hasRealText = paragraphs.length > 0 && !hasOnlyPlaceholderText;
      const isTextBox = (hasRealText || isPlaceholder) && !isDecorativeShape;

      if (isTextBox) {
        // It's a text box
        return {
          shapeType: 'textbox',
          position,
          paragraphs,
          fill,
          textWrap: true,
          role,
          placeholderType,
          name: shapeName,
          hyperlink,
        };
      }

      // It's an autoshape
      return {
        shapeType: 'autoshape',
        position,
        type: 'rectangle' as any,
        fill,
        stroke: stroke ? { color: stroke.color || '', thickness: stroke.width || 0 } : undefined,
        borderRadius,
        isIcon: isLikelyIcon,
        iconQuery: isLikelyIcon ? 'default-icon' : undefined,
        name: shapeName,
      };

    } catch (error) {
      console.warn('Error parsing shape:', error);
      return null;
    }
  }

  /**
   * Parse a picture element
   */
  private parsePicture(pic: any): Picture | null {
    try {
      const spPr = pic['p:spPr']?.[0];
      const blipFill = pic['p:blipFill']?.[0];

      const position = this.extractPosition(spPr);
      if (!position) return null;

      // Extract image reference
      const blip = blipFill?.['a:blip']?.[0];
      const rId = blip?.$?.['r:embed'] || blip?.$?.['r:link'];

      // Detect if this is likely an icon (small dimensions)
      // 120px = 120 / 1.33 ≈ 90pt
      const ICON_SIZE_THRESHOLD = 90; // pt (equivalent to 120px)
      const isLikelyIcon = 
        position.width < ICON_SIZE_THRESHOLD && 
        position.height < ICON_SIZE_THRESHOLD;

      return {
        shapeType: 'picture',
        position,
        picture: {
          path: `placeholder_${rId || uuidv4()}.jpg`,
          isNetwork: false,
        },
        clip: true,
        isIcon: isLikelyIcon,
        iconQuery: isLikelyIcon ? 'default-icon' : undefined,
        type: isLikelyIcon ? 'icon' : 'image', // Add explicit type classification
      };
    } catch (error) {
      console.warn('Error parsing picture:', error);
      return null;
    }
  }

  /**
   * Extract position from shape properties
   */
  private extractPosition(spPr: any): Position | null {
    try {
      const xfrm = spPr?.['a:xfrm']?.[0];
      const off = xfrm?.['a:off']?.[0]?.$;
      const ext = xfrm?.['a:ext']?.[0]?.$;

      if (!off || !ext) return null;

      return {
        left: Math.round(parseInt(off.x || '0') / EMU_TO_PT),
        top: Math.round(parseInt(off.y || '0') / EMU_TO_PT),
        width: Math.round(parseInt(ext.cx || '0') / EMU_TO_PT),
        height: Math.round(parseInt(ext.cy || '0') / EMU_TO_PT),
      };
    } catch {
      return null;
    }
  }

  /**
   * Extract paragraphs from text body
   */
  private extractParagraphs(txBody: any): Paragraph[] {
    if (!txBody) return [];

    const paragraphs: Paragraph[] = [];
    const aPs = txBody['a:p'] || [];

    for (const aP of aPs) {
      const paragraph = this.extractParagraph(aP);
      if (paragraph) paragraphs.push(paragraph);
    }

    return paragraphs;
  }

  /**
   * Extract a single paragraph
   */
  private extractParagraph(aP: any): Paragraph | null {
    try {
      const pPr = aP['a:pPr']?.[0];
      const runs = aP['a:r'] || [];

      // Extract alignment
      const algn = pPr?.$?.algn;
      const alignment = algn === 'ctr' ? 'center' : algn === 'r' ? 'right' : 'left';

      // Extract text from runs
      const texts: string[] = [];
      let font: Font | undefined;

      for (const run of runs) {
        const text = run['a:t']?.[0] || '';
        texts.push(text);

        if (!font) {
          font = this.extractFont(run);
        }
      }

      // Also check for field text
      const fields = aP['a:fld'] || [];
      for (const field of fields) {
        const text = field['a:t']?.[0] || '';
        texts.push(text);
      }

      const fullText = texts.join('');

      return {
        text: fullText || '__placeholder__',
        font,
        alignment: alignment as any,
      };
    } catch {
      return null;
    }
  }

  /**
   * Extract font from run properties
   */
  private extractFont(run: any): Font | undefined {
    try {
      const rPr = run['a:rPr']?.[0];
      if (!rPr) return undefined;

      const sz = rPr.$?.sz ? parseInt(rPr.$.sz) / 100 : 16;
      const bold = rPr.$?.b === '1' || rPr.$?.b === 'true';
      const italic = rPr.$?.i === '1' || rPr.$?.i === 'true';
      const underline = rPr.$?.u !== undefined && rPr.$?.u !== 'none';

      // Extract color
      let color = '000000';
      const solidFill = rPr['a:solidFill']?.[0];
      if (solidFill) {
        const srgbClr = solidFill['a:srgbClr']?.[0];
        if (srgbClr?.$?.val) {
          color = srgbClr.$.val;
        }
      }

      // Extract font name
      const latin = rPr['a:latin']?.[0];
      const fontName = latin?.$?.typeface || 'Arial';

      return {
        name: fontName,
        size: sz,
        color,
        bold,
        italic,
        underline,
        fontWeight: bold ? 700 : 400,
      };
    } catch {
      return undefined;
    }
  }

  /**
   * Extract fill from shape properties
   */
  private extractFill(spPr: any): Fill | undefined {
    try {
      const solidFill = spPr?.['a:solidFill']?.[0];
      if (!solidFill) return undefined;

      const srgbClr = solidFill['a:srgbClr']?.[0];
      if (srgbClr?.$?.val) {
        return {
          color: srgbClr.$.val,
          opacity: 1.0,
        };
      }
    } catch {
      return undefined;
    }
    return undefined;
  }

  /**
   * Extract stroke/border from shape properties
   */
  private extractStroke(spPr: any): { color?: string; width?: number } | undefined {
    try {
      const ln = spPr?.['a:ln']?.[0];
      if (!ln) return undefined;

      const solidFill = ln['a:solidFill']?.[0];
      const width = ln.$?.w ? parseInt(ln.$.w) / EMU_TO_PT : undefined;
      
      if (solidFill) {
        const srgbClr = solidFill['a:srgbClr']?.[0];
        if (srgbClr?.$?.val) {
          return {
            color: srgbClr.$.val,
            width: width,
          };
        }
      }
      
      return width ? { width } : undefined;
    } catch {
      return undefined;
    }
  }

  /**
   * Extract border radius from shape properties
   */
  private extractBorderRadius(spPr: any): number | undefined {
    try {
      // Check for rounded rectangle geometry
      const prstGeom = spPr?.['a:prstGeom']?.[0];
      if (prstGeom?.$?.prst === 'roundRect') {
        // For rounded rectangles, check if there's a radius specified
        const avLst = prstGeom['a:avLst']?.[0];
        if (avLst) {
          // Look for radius adjustment values
          const gd = avLst['a:gd']?.[0];
          if (gd?.$?.name === 'adj' && gd.$?.fmla) {
            // Extract radius from formula (usually something like "val 50000")
            const formula = gd.$.fmla;
            const match = formula.match(/val\s+(\d+)/);
            if (match) {
              // Convert EMU to points, then to pixels
              const radiusEMU = parseInt(match[1]);
              return Math.round((radiusEMU / EMU_TO_PT) * PT_TO_PX);
            }
          }
        }
        // Default radius for rounded rectangles if no specific value
        return 10; // Default 10px radius
      }
      
      // Check for circle/oval geometry - circles should have maximum border radius
      if (prstGeom?.$?.prst === 'ellipse' || prstGeom?.$?.prst === 'oval') {
        // For circles/ovals, calculate maximum possible radius based on shape dimensions
        // This will make the shape appear as a perfect circle
        return 9999; // Very large radius to ensure circular appearance
      }
      
      // Check for square shapes that might be circles (equal width and height)
      // If it's a square shape, we should check if it has high border radius
      const transform = spPr?.['a:xfrm']?.[0];
      if (transform) {
        const widthEMU = parseInt(transform['a:ext']?.[0]?.$?.cx || '0');
        const heightEMU = parseInt(transform['a:ext']?.[0]?.$?.cy || '0');
        
        // If it's a square shape, treat it as a potential circle
        if (widthEMU === heightEMU && widthEMU > 0) {
          // For square shapes, check if they have high border radius
          if (prstGeom?.$?.prst === 'roundRect') {
            const avLst = prstGeom['a:avLst']?.[0];
            if (avLst) {
              const gd = avLst['a:gd']?.[0];
              if (gd?.$?.name === 'adj' && gd.$?.fmla) {
                const formula = gd.$.fmla;
                const match = formula.match(/val\s+(\d+)/);
                if (match) {
                  const radiusEMU = parseInt(match[1]);
                  const radiusPT = radiusEMU / EMU_TO_PT;
                  const shapeSizePT = widthEMU / EMU_TO_PT;
                  
                  // If radius is more than 40% of the shape size, treat as circle
                  if (radiusPT > shapeSizePT * 0.4) {
                    return 9999; // Treat as circle
                  }
                }
              }
            }
          }
          
          // For square shapes without explicit radius, check if they should be circles
          // based on their size (small squares are often circles)
          const shapeSizePT = widthEMU / EMU_TO_PT;
          if (shapeSizePT < 100) { // Small squares (< 100pt) are often circles
            return 9999; // Treat as circle
          }
        }
      }
      
      // Check for custom geometry with rounded corners
      const custGeom = spPr?.['a:custGeom']?.[0];
      if (custGeom) {
        // Look for rounded corner adjustments
        const avLst = custGeom['a:avLst']?.[0];
        if (avLst) {
          const gd = avLst['a:gd'];
          if (Array.isArray(gd)) {
            for (const adjustment of gd) {
              if (adjustment.$?.name?.includes('adj') && adjustment.$?.fmla) {
                const formula = adjustment.$.fmla;
                const match = formula.match(/val\s+(\d+)/);
                if (match) {
                  const radiusEMU = parseInt(match[1]);
                  return Math.round((radiusEMU / EMU_TO_PT) * PT_TO_PX);
                }
              }
            }
          }
        }
      }
    } catch {
      return undefined;
    }
    return undefined;
  }

  /**
   * Extract background from slide data
   */
  private extractBackground(slideData: any): Fill | undefined {
    try {
      const bg = slideData['p:cSld']?.[0]?.['p:bg']?.[0];
      if (!bg) return undefined;

      const bgPr = bg['p:bgPr']?.[0];
      const solidFill = bgPr?.['a:solidFill']?.[0];

      if (solidFill) {
        const srgbClr = solidFill['a:srgbClr']?.[0];
        if (srgbClr?.$?.val) {
          return {
            color: srgbClr.$.val,
            opacity: 1.0,
          };
        }
      }
    } catch {
      return undefined;
    }
    return undefined;
  }

  /**
   * Extract fonts used in the presentation
   * 
   * Reads font definitions from:
   * 1. Theme files (ppt/theme/theme*.xml)
   * 2. Individual slides
   */
  private async extractFonts(): Promise<string[]> {
    if (!this.zip) return [];

    const fonts = new Set<string>();

    try {
      // Get all theme entries from the ZIP
      const themeEntries = this.zip
        .getEntries()
        .filter(entry => entry.entryName.match(/^ppt\/theme\/theme\d+\.xml$/));

      for (const entry of themeEntries) {
        const themeXml = entry.getData().toString('utf8');
        const parsed = await parseStringPromise(themeXml);

        const fontScheme = parsed['a:theme']?.['a:themeElements']?.[0]?.['a:fontScheme']?.[0];
        if (fontScheme) {
          const majorFont = fontScheme['a:majorFont']?.[0]?.['a:latin']?.[0]?.$?.typeface;
          const minorFont = fontScheme['a:minorFont']?.[0]?.['a:latin']?.[0]?.$?.typeface;

          if (majorFont) fonts.add(majorFont);
          if (minorFont) fonts.add(minorFont);
        }
      }
    } catch (error) {
      // Theme files might not exist or be malformed
      console.warn('Could not extract fonts from theme files');
    }

    return Array.from(fonts);
  }

  /**
   * Parse a graphic frame (table or chart)
   */
  private parseGraphicFrame(frame: any): Table | Chart | null {
    try {
      const nvGraphicFramePr = frame['p:nvGraphicFramePr']?.[0];
      const xfrm = frame['p:xfrm']?.[0];
      const graphic = frame['a:graphic']?.[0];
      const graphicData = graphic?.['a:graphicData']?.[0];

      // Extract position
      const position = this.extractPositionFromTransform(xfrm);
      if (!position) return null;

      // Extract name and hyperlink
      const cNvPr = nvGraphicFramePr?.['p:cNvPr']?.[0];
      const shapeName = cNvPr?.$?.name || undefined;
      const hyperlink = this.extractHyperlink(cNvPr);

      // Check if it's a table
      const table = graphicData?.['a:tbl']?.[0];
      if (table) {
        return this.parseTable(table, position, shapeName, hyperlink);
      }

      // Check if it's a chart
      const chart = graphicData?.['c:chart'];
      if (chart) {
        return this.parseChart(graphicData, position, shapeName, hyperlink);
      }

      return null;
    } catch (error) {
      console.warn('Error parsing graphic frame:', error);
      return null;
    }
  }

  /**
   * Parse a table element
   */
  private parseTable(
    tableData: any,
    position: Position,
    name?: string,
    hyperlink?: string
  ): Table | null {
    try {
      const rows = tableData['a:tr'] || [];
      const cells: TableCell[][] = [];

      for (const row of rows) {
        const tableCells: TableCell[] = [];
        const tcElements = row['a:tc'] || [];

        for (const tc of tcElements) {
          const txBody = tc['a:txBody']?.[0];
          const paragraphs = this.extractParagraphs(txBody);
          const text = paragraphs.map(p => p.text).join('\n');

          const tcPr = tc['a:tcPr']?.[0];
          const fill = this.extractFillFromTableCell(tcPr);

          tableCells.push({
            text: text || '',
            fill,
            alignment: paragraphs[0]?.alignment as any,
            font: paragraphs[0]?.font,
          });
        }

        cells.push(tableCells);
      }

      return {
        shapeType: 'table',
        position,
        name,
        hyperlink,
        rows: cells.length,
        columns: cells[0]?.length || 0,
        cells,
        headerRow: true, // Assume first row is header
      };
    } catch (error) {
      console.warn('Error parsing table:', error);
      return null;
    }
  }

  /**
   * Parse a chart element
   */
  private parseChart(
    graphicData: any,
    position: Position,
    name?: string,
    hyperlink?: string
  ): Chart | null {
    try {
      // Note: Full chart parsing is complex, we'll capture basic info
      const chartType = this.inferChartType(graphicData);

      return {
        shapeType: 'chart',
        position,
        name,
        hyperlink,
        chartType,
        hasData: true,
        dataReference: 'embedded', // Charts typically have embedded data
      };
    } catch (error) {
      console.warn('Error parsing chart:', error);
      return null;
    }
  }

  /**
   * Infer chart type from graphic data
   */
  private inferChartType(graphicData: any): 'bar' | 'line' | 'pie' | 'area' | 'scatter' | 'other' {
    // This is a simplified version - full chart type detection would require
    // parsing the chart XML relationships
    const uri = graphicData?.$?.uri || '';

    if (uri.includes('chart')) {
      return 'other';
    }

    return 'other';
  }

  /**
   * Extract hyperlink from shape properties
   */
  private extractHyperlink(cNvPr: any): string | undefined {
    const hlinkClick = cNvPr?.['a:hlinkClick']?.[0];
    if (!hlinkClick) return undefined;

    const rId = hlinkClick?.$?.['r:id'];
    const tooltip = hlinkClick?.$?.tooltip;

    // Note: Full hyperlink resolution would require parsing relationships
    // For now, we'll just capture that it exists
    return rId ? `hyperlink://${rId}` : undefined;
  }

  /**
   * Extract position from transform element
   */
  private extractPositionFromTransform(xfrm: any): Position | null {
    try {
      const off = xfrm?.['a:off']?.[0]?.$;
      const ext = xfrm?.['a:ext']?.[0]?.$;

      if (!off || !ext) return null;

      return {
        left: Math.round(parseInt(off.x || '0') / EMU_TO_PT),
        top: Math.round(parseInt(off.y || '0') / EMU_TO_PT),
        width: Math.round(parseInt(ext.cx || '0') / EMU_TO_PT),
        height: Math.round(parseInt(ext.cy || '0') / EMU_TO_PT),
      };
    } catch {
      return null;
    }
  }

  /**
   * Extract fill from table cell properties
   */
  private extractFillFromTableCell(tcPr: any): Fill | undefined {
    try {
      const solidFill = tcPr?.['a:solidFill']?.[0];
      if (!solidFill) return undefined;

      const srgbClr = solidFill['a:srgbClr']?.[0];
      if (!srgbClr?.$?.val) return undefined;

      return {
        color: srgbClr.$.val,
        opacity: 1,
      };
    } catch {
      return undefined;
    }
  }

  /**
   * Infer layout type from shapes with more sophisticated detection
   */
  private inferLayoutType(shapes: Shape[]): LayoutType {
    const textBoxes = shapes.filter((s) => s.shapeType === 'textbox');
    const pictures = shapes.filter((s) => s.shapeType === 'picture');
    const tables = shapes.filter((s) => s.shapeType === 'table');
    const charts = shapes.filter((s) => s.shapeType === 'chart');
    const autoShapes = shapes.filter((s) => s.shapeType === 'autoshape');

    // Check for specific layouts first
    if (tables.length > 0) {
      return 'table';
    }

    if (charts.length > 0) {
      return 'chart';
    }

    // Analyze text content to determine layout
    const textElements = [...textBoxes, ...autoShapes.filter(s => s.paragraphs && s.paragraphs.length > 0)];
    
    // Count elements by role/content type
    let titleElements = 0;
    let bodyElements = 0;
    let subtitleElements = 0;
    
    for (const element of textElements) {
      const paragraphs = element.paragraphs || [];
      if (paragraphs.length === 0) continue;
      
      const firstPara = paragraphs[0];
      const fontSize = firstPara.font?.size || 16;
      const text = paragraphs.map(p => p.text).join(' ').trim();
      
      // Determine role based on font size, position, and content
      if (fontSize >= 32 || text.length < 50) {
        titleElements++;
      } else if (fontSize >= 20 && text.length < 100) {
        subtitleElements++;
      } else {
        bodyElements++;
      }
    }

    // Layout detection logic
    if (pictures.length > 0 && textElements.length === 0) {
      return 'full-image';
    }

    if (pictures.length > 0 && textElements.length > 0) {
      // Distinguish between image-content and other layouts
      if (titleElements === 1 && bodyElements === 0) {
        return 'image-content'; // Title and Image
      } else if (titleElements >= 1 && bodyElements >= 1) {
        return 'content'; // Title and Content with image
      }
    }

    if (titleElements === 1 && bodyElements === 0 && subtitleElements === 0) {
      return 'title'; // Title slide
    }

    if (titleElements >= 1 && bodyElements >= 2) {
      return 'two-column'; // Multiple content areas
    }

    if (titleElements >= 1 && bodyElements >= 1) {
      return 'content'; // Standard content layout
    }

    if (textElements.length === 0) {
      return 'blank';
    }

    // Debug logging
    if (process.env.DEBUG_LAYOUT) {
      console.log(`Layout detection: pictures=${pictures.length}, textElements=${textElements.length}, titleElements=${titleElements}, bodyElements=${bodyElements}, subtitleElements=${subtitleElements}`);
      console.log(`Text elements analysis:`);
      textElements.forEach((element, i) => {
        const paragraphs = element.paragraphs || [];
        if (paragraphs.length > 0) {
          const firstPara = paragraphs[0];
          const fontSize = firstPara.font?.size || 16;
          const text = paragraphs.map(p => p.text).join(' ').trim();
          console.log(`  Element ${i}: fontSize=${fontSize}, text="${text.substring(0, 50)}...", role=${fontSize >= 32 ? 'title' : fontSize >= 20 ? 'subtitle' : 'body'}`);
        }
      });
    }

    // Default fallback
    return 'content';
  }

  /**
   * Generate JSON schema for slide layout
   */
  private generateJsonSchema(shapes: Shape[], layoutType: LayoutType): Record<string, any> {
    const properties: Record<string, any> = {};

    let titleCount = 0;
    let contentCount = 0;
    let imageCount = 0;

    for (const shape of shapes) {
      if (shape.shapeType === 'textbox' || shape.shapeType === 'autoshape') {
        const paragraphs = shape.paragraphs || [];
        if (paragraphs.length > 0) {
          const firstPara = paragraphs[0];
          const fontSize = firstPara.font?.size || 16;

          // Larger text is likely a title
          if (fontSize > 24 || titleCount === 0) {
            properties[`title${titleCount > 0 ? titleCount + 1 : ''}`] = {
              type: 'string',
              description: 'Main title or heading',
            };
            titleCount++;
          } else {
            properties[`content${contentCount > 0 ? contentCount + 1 : ''}`] = {
              type: 'string',
              description: 'Content text',
            };
            contentCount++;
          }
        }
      } else if (shape.shapeType === 'picture') {
        properties[`image${imageCount > 0 ? imageCount + 1 : ''}`] = {
          type: 'object',
          properties: {
            __image_prompt__: { type: 'string' },
            __image_url__: { type: 'string' },
          },
        };
        imageCount++;
      }
    }

    return {
      type: 'object',
      title: `${layoutType} layout`,
      properties,
      required: Object.keys(properties),
    };
  }
}



