# Presenton - AI-Powered Presentation Generator

Generate professional PowerPoint presentations automatically using AI and customizable templates.

##  Features

-  **AI-Powered Content Generation** - Automatically creates presentation content using LLMs (OpenAI, Anthropic, etc.)
-  **Template-Based Design** - Uses your existing PowerPoint templates to maintain brand consistency
-  **Multi-Format Export** - Export to PPTX and PDF formats
-  **Image Generation** - Automatically generates images using DALL-E (optional)
-  **Smart Icon Selection** - Chooses appropriate icons from 9,000+ icon database
-  **Layout Preservation** - Maintains exact template layouts and styling
-  **Customizable Tone** - Professional, casual, or custom presentation styles

## Prerequisites

- **Node.js** 18+ 
- **LibreOffice** (required for PDF export)

### Install LibreOffice

#### Windows
```bash
# Using Chocolatey
choco install libreoffice

# Or download from:
# https://www.libreoffice.org/download/download/
```

#### macOS
```bash
brew install --cask libreoffice
```

#### Linux
```bash
# Ubuntu/Debian
sudo apt-get install libreoffice

# Fedora
sudo dnf install libreoffice
```

### ! ! !   after this step please set System variable   ! ! !
```
path-> soffice location
```

##  Quick Start

### 1.Install Dependencies

```bash
npm install
```

### 2.Build the Project

```bash
npm run build
```

### 3. Set Up OpenAI API Key

Create a `.env` file in the project root:

```bash
OPENAI_API_KEY=your-openai-api-key-here
```

### 4. Parse Your Template

```bash
npm run parse
```

This will parse the template and create a JSON structure.

### 5. Generate Presentation

```bash
npm run generate "Your Topic Here" 10
```

This will generate a 10-slide presentation about your topic.

### 6. Export to PDF

```bash
npm run export:pdf
```

This will convert the latest generated PPTX to PDF format.

##  Directory Structure

```
presenton-ts/
├── examples/
│   ├── deck/                      # Input: PowerPoint templates
│   │   └── ai.pptx               # Your template file
│   ├── results/                   # Output: Generated files
│   │   ├── temple-template.json  # Parsed template
│   │   ├── presentation_*.pptx   # Generated presentations
│   │   └── exported-presentation.pdf  # Exported PDF
│   └── *.ts                       # Example scripts
├── src/                           # Source code
├── dist/                          # Compiled JavaScript
└── package.json
```

## Key Locations

| Purpose | Location | Description |
|---------|----------|-------------|
| **Input Template** | `examples/deck/ai.pptx` | Place your PowerPoint template here |
| **Parsed Template** | `examples/results/temple-template.json` | Generated JSON structure |
| **Generated PPTX** | `examples/results/presentation_*.pptx` | AI-generated presentations |
| **Exported PDF** | `examples/results/exported-presentation.pdf` | Converted PDF output |
| **Generated Images** | `examples/results/temp/images/` | AI-generated images |



## Issue: "OpenAI API error"

**Solution:**
1. Check your API key in `.env`
2. Verify your OpenAI account has credits
3. Check API rate limits

---

## Issue: "Content length violations"

This is normal! The AI sometimes generates content that's too long or too short for template elements. The system automatically adjusts:

```
 Content length violation: body[1]: 397 chars > 288 max
   Truncating intelligently...
```

The warnings are informational - the system handles them automatically.

---

## Issue: "Slide count mismatch"

If you see:
```
Expected 12 slides, got 13
Truncating to 12 slides to match outline
```

This is **automatically handled**. The AI occasionally miscounts slides, but the system corrects it.

---

##  API Reference

### Parse Template

```typescript
import { Presenton } from './dist';

const presenton = new Presenton({ llmCompletion: yourLLM });
const template = await presenton.createTemplate('./template.pptx');
```

### Generate Presentation

```typescript
const presentation = await presenton.generatePresentation(
  topic: string,           // "Future of AI"
  template: Template,      // Parsed template
  slideCount: number,      // 10
  options?: {
    language?: string,     // Default: 'English'
    tone?: string,         // Default: 'professional'
    verbosity?: string,    // Default: 'standard'
  }
);
```

### Export to PPTX

```typescript
await presenton.exportPresentation(
  presentation,
  './output/presentation.pptx',
  'pptx'
);
```

### Export to PDF

```typescript
await presenton.exportPresentation(
  presentation,
  './output/presentation.pdf',
  'pdf'  // Uses LibreOffice → Puppeteer fallback
);
```

##  Acknowledgments

- **OpenAI** - GPT models for content generation
- **LibreOffice** - High-quality PDF conversion
- **pptxgenjs** - PowerPoint generation library
- **Puppeteer** - PDF fallback conversion
