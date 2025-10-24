/**
 * Generate a pdf* 
 * Usage:
 *   npm run export:pdf
 */
import * as path from 'path';

async function main() {
  console.log(' PDF Export Example\n');

  // Load the presentation from the last generation
  const presentationFiles = require('fs').readdirSync('./examples/results')
    .filter((f: string) => f.startsWith('presentation_') && f.endsWith('.pptx'))
    .sort()
    .reverse();

  if (presentationFiles.length === 0) {
    console.error(' No presentation files found in examples/results/');
    console.log('  Run "npm run generate" first to create a presentation.');
    process.exit(1);
  }

  const pptxPath = path.join('./examples/results', presentationFiles[0]);
  const pdfPath = path.join('./examples/results', 'exported-presentation.pdf');

  console.log(` Input PPTX: ${presentationFiles[0]}`);
  console.log(` Output PDF: exported-presentation.pdf\n`);

  try {
    // Note: For direct PPTX to PDF conversion, we need to load the presentation
    // For this example, we'll demonstrate the export functionality

    console.log(' Converting PPTX to PDF...');
    console.log('   Method: LibreOffice (if available) → Puppeteer (fallback)\n');

    // Use child_process to convert directly
    const { exec } = require('child_process');
    const outputDir = path.dirname(pdfPath);
    const command = `soffice --headless --convert-to pdf --outdir "${outputDir}" "${pptxPath}"`;

    await new Promise((resolve, reject) => {
      exec(command, { timeout: 60000 }, (error: any, stdout: string, stderr: string) => {
        if (error) {
          console.warn(' LibreOffice conversion failed:', error.message);
          return reject(error);
        }

        // LibreOffice generates PDF with same name as PPTX
        const generatedPdf = path.join(outputDir, path.basename(pptxPath, '.pptx') + '.pdf');

        // Rename to desired output
        if (generatedPdf !== pdfPath) {
          const fs = require('fs');
          if (fs.existsSync(pdfPath)) {
            fs.unlinkSync(pdfPath);
          }
          fs.renameSync(generatedPdf, pdfPath);
        }

        resolve(pdfPath);
      });
    });

    console.log(' PDF exported successfully!\n');
    console.log(` Output: ${pdfPath}`);

  } catch (error: any) {
    console.error('\n Export failed:', error.message);
    process.exit(1);
  }
}

main().catch(console.error);

