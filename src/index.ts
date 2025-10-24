/**
 * Presenton TypeScript Library
 * 
 * A powerful library for AI-powered presentation generation with template support.
 * 
 * @packageDocumentation
 */

export { Presenton } from './presenton';
export { ImageGenerator } from './image-generator';
export { IconSelector } from './icon-selector';

export type {
  // Main types
  PresentationTemplate,
  GeneratedPresentation,
  ExportOptions,
  PresentonConfig,
  
  // LLM types
  LLMCompletionFunction,
  LLMMessage,
  LLMCompletionOptions,
  
  // Template types
  TemplateMetadata,
  SlideTemplate,
  LayoutType,
  
  // Shape types
  Shape,
  TextBox,
  AutoShape,
  Picture,
  Connector,
  BaseShape,
  
  // Style types
  Position,
  Paragraph,
  TextRun,
  Font,
  Fill,
  Stroke,
  Shadow,
  Spacing,
  PictureInfo,
  ObjectFit,
  ColorScheme,
  AutoShapeType,
  
  // Generation types
  PresentationMetadata,
  GeneratedSlide,
  PresentationOutline,
  SlideOutline,
  PresentationStructure,
  SlideStructure,
} from './types';


