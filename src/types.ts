/**
 * Core types for the Presenton TypeScript library
 */

// LLM Completion function type
export type LLMCompletionFunction = (
  messages: LLMMessage[],
  options?: LLMCompletionOptions
) => Promise<string>;

export interface LLMMessage {
  role: 'system' | 'user' | 'assistant';
  content: string;
}

export interface LLMCompletionOptions {
  temperature?: number;
  maxTokens?: number;
  responseFormat?: 'text' | 'json';
  jsonSchema?: Record<string, any>;
}

// Template types
export interface PresentationTemplate {
  id: string;
  name: string;
  metadata: TemplateMetadata;
  theme: {
    fonts: {
      title: string;
      body: string;
    };
    colors: {
      [key: string]: string;  // accent1, accent2, text, background, etc.
    };
  };
  slides: SlideTemplate[];
  
  // Internal data (for advanced use)
  _internal?: {
    fonts: string[];
    colorScheme?: ColorScheme;
    themeDefinition?: any;
    layouts?: any[];
    masters?: any[];
  };
}

export interface TemplateMetadata {
  sourceFile?: string;
  createdAt: string;
  slideCount: number;
  slideWidth: number;
  slideHeight: number;
}

export interface SlideTemplate {
  layout: string;  // Layout name (e.g., "Title and Content")
  elements: SlideElement[];
  
  // Internal data (for advanced use)
  _internal?: {
    id: string;
    name?: string;
    description?: string;
    layoutType: LayoutType;
    layoutId?: string;
    background?: Fill;
    shapes: Shape[];
    jsonSchema?: Record<string, any>;
    inheritedStyles?: {
      colorScheme?: ColorScheme;
      fonts?: { title: string; body: string };
    };
  };
}

export interface SlideElement {
  type: 'title' | 'subtitle' | 'body' | 'image' | 'table' | 'chart' | 'shape' | 'icon';
  text?: string;
  style?: ElementStyle;
  position: ElementPosition;
  name?: string;
  
  // Type-specific properties
  imageUrl?: string;
  imagePrompt?: string;
  iconQuery?: string;
  tableData?: {
    rows: number;
    columns: number;
    cells: string[][];
  };
  chartType?: 'bar' | 'line' | 'pie' | 'area' | 'scatter';
}

export interface ElementStyle {
  fontSize?: number;
  fontName?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  backgroundColor?: string;
  alignment?: 'left' | 'center' | 'right' | 'justify';
  fillColor?: string;  // For shapes
  borderColor?: string;  // For shapes
  borderWidth?: number;  // For shapes
  borderRadius?: number;  // For shapes
}

export interface ElementPosition {
  x: number;  // pixels
  y: number;  // pixels
  w: number;  // pixels (width)
  h: number;  // pixels (height)
}

export type LayoutType = 
  | 'title'
  | 'content'
  | 'two-column'
  | 'image-content'
  | 'full-image'
  | 'quote'
  | 'list'
  | 'table'
  | 'chart'
  | 'blank';

// Shape types
export type Shape = TextBox | AutoShape | Picture | Connector | Table | Chart;

export interface BaseShape {
  shapeType: 'textbox' | 'autoshape' | 'picture' | 'connector' | 'table' | 'chart';
  position: Position;
  id?: string;
  name?: string;
  hyperlink?: string;
}

export interface TextBox extends BaseShape {
  shapeType: 'textbox';
  paragraphs: Paragraph[];
  margin?: Spacing;
  fill?: Fill;
  textWrap?: boolean;
  role?: 'title' | 'subtitle' | 'body' | 'placeholder'; // Semantic role
  placeholderType?: string; // PowerPoint placeholder type
}

export interface AutoShape extends BaseShape {
  shapeType: 'autoshape';
  type: AutoShapeType;
  paragraphs?: Paragraph[];
  margin?: Spacing;
  fill?: Fill;
  stroke?: Stroke;
  shadow?: Shadow;
  borderRadius?: number;
  textWrap?: boolean;
  isIcon?: boolean; // Flag to indicate this shape should be replaced with an icon
  iconQuery?: string; // Query to search for appropriate icon
}

export interface Picture extends BaseShape {
  shapeType: 'picture';
  picture: PictureInfo;
  margin?: Spacing;
  clip?: boolean;
  opacity?: number;
  invert?: boolean;
  borderRadius?: number[];
  shape?: 'rectangle' | 'circle';
  objectFit?: ObjectFit;
  isIcon?: boolean; // Flag to indicate this shape should be replaced with an icon
  iconQuery?: string; // Query to search for appropriate icon
  type?: 'icon' | 'image'; // Explicit classification: icon (small) or image (large)
}

export interface Connector extends BaseShape {
  shapeType: 'connector';
  type: 'straight' | 'elbow' | 'curve';
  thickness: number;
  color: string;
  opacity?: number;
}

export interface Table extends BaseShape {
  shapeType: 'table';
  rows: number;
  columns: number;
  cells: TableCell[][];
  headerRow?: boolean;
}

export interface TableCell {
  text: string;
  font?: Font;
  fill?: Fill;
  alignment?: 'left' | 'center' | 'right';
  rowSpan?: number;
  colSpan?: number;
}

export interface Chart extends BaseShape {
  shapeType: 'chart';
  chartType: 'bar' | 'line' | 'pie' | 'area' | 'scatter' | 'other';
  title?: string;
  hasData?: boolean;
  dataReference?: string;
}

export interface Position {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface Paragraph {
  text?: string;
  textRuns?: TextRun[];
  font?: Font;
  alignment?: 'left' | 'center' | 'right' | 'justify';
  spacing?: Spacing;
  lineHeight?: number;
}

export interface TextRun {
  text: string;
  font?: Font;
}

export interface Font {
  name: string;
  size: number;
  color: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontWeight?: number;
}

export interface Fill {
  color: string;
  opacity?: number;
}

export interface Stroke {
  color: string;
  thickness: number;
  opacity?: number;
}

export interface Shadow {
  radius: number;
  offset: number;
  color: string;
  opacity: number;
  angle: number;
}

export interface Spacing {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

export interface PictureInfo {
  path: string;
  isNetwork: boolean;
}

export interface ObjectFit {
  fit: 'contain' | 'cover' | 'fill';
  focus?: [number, number];
}

export interface ColorScheme {
  primary: string;
  secondary: string;
  accent: string;
  background: string;
  text: string;
}

export type AutoShapeType = 'rectangle' | 'roundedRectangle' | 'ellipse' | 'triangle';

// Presentation generation types
export interface GeneratedPresentation {
  id: string;
  metadata: PresentationMetadata;
  slides: GeneratedSlide[];
  template: PresentationTemplate;
}

export interface PresentationMetadata {
  title: string;
  createdAt: string;
  slideCount: number;
}

export interface GeneratedSlide {
  id: string;
  content: Record<string, any>;
  layoutId: string;
  note?: string;
}

// Outline and structure types
export interface PresentationOutline {
  slides: SlideOutline[];
}

export interface SlideOutline {
  content: string;
  layoutType?: LayoutType;
}

export interface PresentationStructure {
  slides: SlideStructure[];
}

export interface SlideStructure {
  layoutId: string;
  content: Record<string, any>;
}

// Export options
export interface ExportOptions {
  format: 'pptx' | 'pdf';
  outputPath: string;
  title?: string;
}

// Library configuration
export interface PresentonConfig {
  llmCompletion: LLMCompletionFunction;
  tempDir?: string;
  openaiApiKey?: string; // For image generation
  iconsJsonPath?: string; // Path to icons.json file
}



