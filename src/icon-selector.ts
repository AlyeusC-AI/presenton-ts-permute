import * as fs from 'fs';
import * as path from 'path';

export interface Icon {
  name: string;
  content: string;
  style: string;
  tags: string;
  set_id: number;
}

export interface IconDatabase {
  sets: Array<{ label: string; id: number }>;
  groups: any[];
  icons: Icon[];
}

/**
 * IconSelector - Finds appropriate icons from the icon database
 */
export class IconSelector {
  private icons: Icon[] = [];
  private tagIndex: Map<string, Icon[]> = new Map();

  constructor(iconsJsonPath?: string) {
    const defaultPath = path.join(__dirname, 'icons.json');
    const jsonPath = iconsJsonPath || defaultPath;

    if (fs.existsSync(jsonPath)) {
      const data = fs.readFileSync(jsonPath, 'utf-8');
      const iconDb: IconDatabase = JSON.parse(data);
      this.icons = iconDb.icons;
      this.buildTagIndex();
      console.log(`---Loaded ${this.icons.length} icons`);
    } else {
      console.warn(` Icons file not found at ${jsonPath}`);
    }
  }

  /**
   * Build an index of tags to icons for faster searching
   */
  private buildTagIndex(): void {
    for (const icon of this.icons) {
      // Extract tags
      const tags = icon.tags.split(',').map(t => t.trim().toLowerCase());
      const nameWords = icon.name.split('-');

      // Index by tags
      for (const tag of tags) {
        if (!this.tagIndex.has(tag)) {
          this.tagIndex.set(tag, []);
        }
        this.tagIndex.get(tag)!.push(icon);
      }

      // Index by name words
      for (const word of nameWords) {
        const cleanWord = word.toLowerCase();
        if (!this.tagIndex.has(cleanWord)) {
          this.tagIndex.set(cleanWord, []);
        }
        this.tagIndex.get(cleanWord)!.push(icon);
      }
    }
  }

  /**
   * Search for icons by query string
   */
  public searchIcons(query: string, limit: number = 5): Icon[] {
    if (!query || this.icons.length === 0) {
      return [];
    }

    const queryWords = query.toLowerCase()
      .split(/[\s,]+/)
      .filter(w => w.length > 2); // Skip very short words

    const scoreMap = new Map<string, number>();

    for (const word of queryWords) {
      // Exact tag match
      if (this.tagIndex.has(word)) {
        for (const icon of this.tagIndex.get(word)!) {
          scoreMap.set(icon.name, (scoreMap.get(icon.name) || 0) + 10);
        }
      }

      // Partial tag match
      for (const [tag, icons] of this.tagIndex.entries()) {
        if (tag.includes(word) || word.includes(tag)) {
          for (const icon of icons) {
            scoreMap.set(icon.name, (scoreMap.get(icon.name) || 0) + 5);
          }
        }
      }
    }

    // Sort by score and return top results
    const results = Array.from(scoreMap.entries())
      .sort((a, b) => b[1] - a[1])
      .slice(0, limit)
      .map(([name]) => this.icons.find(i => i.name === name)!)
      .filter(Boolean);

    return results;
  }

  /**
   * Get a specific icon by name
   */
  public getIconByName(name: string): Icon | undefined {
    return this.icons.find(i => i.name === name);
  }

  /**
   * Get a random icon (for fallback)
   */
  public getRandomIcon(): Icon | undefined {
    if (this.icons.length === 0) return undefined;
    return this.icons[Math.floor(Math.random() * this.icons.length)];
  }

  /**
   * Save icon SVG to a temporary file with optional color override
   */
  public saveIconToFile(icon: Icon, outputDir: string, color?: string): string {
    const colorSuffix = color ? `_${color.replace('#', '')}` : '';
    const fileName = `${icon.name}${colorSuffix}.svg`;
    const filePath = path.join(outputDir, fileName);

    if (!fs.existsSync(outputDir)) {
      fs.mkdirSync(outputDir, { recursive: true });
    }

    // Apply color if specified
    let svgContent = icon.content;
    if (color) {
      svgContent = this.applyColorToSVG(svgContent, color);
    }

    fs.writeFileSync(filePath, svgContent, 'utf-8');
    return filePath;
  }

  /**
   * Apply color to SVG by replacing fill and stroke attributes
   */
  private applyColorToSVG(svgContent: string, color: string): string {
    // Ensure color has # prefix
    const hexColor = color.startsWith('#') ? color : `#${color}`;

    // Replace stroke colors (for outlined icons)
    let modified = svgContent.replace(/stroke="[^"]*"/g, `stroke="${hexColor}"`);
    modified = modified.replace(/stroke:[^;"]*[;"]/g, `stroke:${hexColor};`);

    // Replace fill colors (for filled icons)
    // But preserve 'fill="none"' for outline-only icons
    modified = modified.replace(/fill="(?!none)[^"]*"/g, `fill="${hexColor}"`);
    modified = modified.replace(/fill:(?!none)[^;"]*[;"]/g, `fill:${hexColor};`);

    return modified;
  }
}

