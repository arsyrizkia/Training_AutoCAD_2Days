const pptxgen = require('pptxgenjs');
const html2pptx = require('/Users/arsyrizkia/Documents/GitHub/DataBIBNSP/.claude/skills/pptx/scripts/html2pptx');
const cheerio = require('cheerio');
const sharp = require('sharp');
const fs = require('fs');
const path = require('path');

const SLIDES_DIR = __dirname;
const TMP_DIR = path.join(SLIDES_DIR, 'tmp_convert');
const OUTPUT_FILE = path.join(SLIDES_DIR, 'Training_AutoCAD_Day1_Final.pptx');

// Gradient definitions for each slide type
const GRADIENTS = {
    theory: { color1: '1A5276', color2: '2980B9' },
    workshop: { color1: '27AE60', color2: '2ECC71' },
    sectionPurple: { color1: '8E44AD', color2: '9B59B6' },
    sectionTeal: { color1: '16A085', color2: '1ABC9C' },
    project: { color1: 'E67E22', color2: 'F39C12' }
};

// Create gradient PNG
async function createGradientPng(name, color1, color2, width, height, filename) {
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}">
        <defs>
            <linearGradient id="g" x1="0%" y1="0%" x2="100%" y2="100%">
                <stop offset="0%" style="stop-color:#${color1}"/>
                <stop offset="100%" style="stop-color:#${color2}"/>
            </linearGradient>
        </defs>
        <rect width="100%" height="100%" fill="url(#g)"/>
    </svg>`;

    await sharp(Buffer.from(svg)).png().toFile(filename);
    return filename;
}

// Detect slide type from filename
function detectSlideType(filename) {
    if (filename.includes('section_')) return 'section';
    if (filename.includes('workshop_') || filename.includes('miniproject_') || filename.includes('finalproject_')) return 'workshop';
    if (filename.includes('closing')) return 'closing';
    return 'theory';
}

// Extract presenter notes from original HTML
function extractPresenterNotes(html) {
    const $ = cheerio.load(html);
    const notesDiv = $('.presenter-notes');
    if (!notesDiv.length) return '';

    let notes = notesDiv.text()
        .replace(/\s+/g, ' ')
        .replace(/CATATAN PRESENTER/g, '\n\nCATATAN PRESENTER')
        .replace(/Durasi:/g, '\nDurasi:')
        .replace(/Script \(Baca Langsung\):/g, '\n\nScript:\n')
        .replace(/Poin Utama:/g, '\n\nPoin Utama:\n')
        .replace(/Transisi:/g, '\n\nTransisi:\n')
        .replace(/DEMO LANGSUNG/g, '\n\nDEMO:\n')
        .replace(/Instruksi untuk Peserta:/g, '\n\nInstruksi:\n')
        .replace(/Masalah Umum:/g, '\n\nMasalah Umum:\n')
        .trim();
    return notes;
}

// Timeout wrapper for html2pptx
function withTimeout(promise, ms, file) {
    return Promise.race([
        promise,
        new Promise((_, reject) =>
            setTimeout(() => reject(new Error(`Timeout after ${ms}ms for ${file}`)), ms)
        )
    ]);
}

async function main() {
    console.log('Starting HTML to PPTX conversion (using temp files)...\n');

    // Create temp directory for gradients if not exists
    const gradientsDir = path.join(TMP_DIR, 'gradients');
    if (!fs.existsSync(gradientsDir)) {
        fs.mkdirSync(gradientsDir, { recursive: true });
    }

    // Create gradient PNGs
    console.log('Creating gradient backgrounds...');
    const gradientFiles = {};
    for (const [name, colors] of Object.entries(GRADIENTS)) {
        const filename = path.join(gradientsDir, `gradient_${name}.png`);
        await createGradientPng(name, colors.color1, colors.color2, 960, 50, filename);
        gradientFiles[name] = filename;
    }
    console.log('Gradient backgrounds created.\n');

    // Get all temp HTML files
    const files = fs.readdirSync(TMP_DIR)
        .filter(f => f.startsWith('slide') && f.endsWith('.html'))
        .sort((a, b) => {
            const numA = parseInt(a.match(/slide(\d+)/)[1]);
            const numB = parseInt(b.match(/slide(\d+)/)[1]);
            if (numA !== numB) return numA - numB;
            // Same slide number - put _pt2 after the original
            const isPt2A = a.includes('_pt2');
            const isPt2B = b.includes('_pt2');
            if (isPt2A && !isPt2B) return 1;  // a comes after b
            if (!isPt2A && isPt2B) return -1; // a comes before b
            return a.localeCompare(b); // alphabetical for same type
        });

    console.log(`Found ${files.length} temp slides to process\n`);

    // Create presentation
    const pptx = new pptxgen();
    pptx.layout = 'LAYOUT_16x9';
    pptx.title = 'Training AutoCAD 2D - Day 1';
    pptx.author = 'AutoCAD Training';
    pptx.subject = 'Fundamental Drawing & Modification';

    // Process each slide
    for (let i = 0; i < files.length; i++) {
        const file = files[i];
        const tempHtmlPath = path.join(TMP_DIR, file);
        const originalHtmlPath = path.join(SLIDES_DIR, file);

        console.log(`Processing ${i + 1}/${files.length}: ${file}`);

        // Read temp HTML (our fixed version)
        const tempHtml = fs.readFileSync(tempHtmlPath, 'utf8');

        // Read original HTML for presenter notes (if exists)
        let notes = '';
        if (fs.existsSync(originalHtmlPath)) {
            const originalHtml = fs.readFileSync(originalHtmlPath, 'utf8');
            notes = extractPresenterNotes(originalHtml);
        }

        try {
            // Convert using html2pptx with temp file (with 30 second timeout)
            const { slide } = await withTimeout(
                html2pptx(tempHtmlPath, pptx, { tmpDir: gradientsDir }),
                30000,
                file
            );

            // Add presenter notes
            if (notes) {
                slide.addNotes(notes);
            }
            console.log(`  OK`);
        } catch (err) {
            const errMsg = err.message ? err.message.split('\n')[0] : String(err);
            console.error(`  Error: ${errMsg}`);
            // Create a fallback slide
            const slide = pptx.addSlide();
            const $ = cheerio.load(tempHtml);
            const title = $('h1').first().text().trim() || 'Slide ' + (i + 1);

            slide.addText(title, {
                x: 0.5, y: 2.5, w: 9, h: 1,
                fontSize: 24, bold: true, color: '1A5276',
                align: 'center'
            });

            if (notes) {
                slide.addNotes(notes);
            }
        }
    }

    // Save presentation
    await pptx.writeFile({ fileName: OUTPUT_FILE });
    console.log(`\nPresentation saved: ${OUTPUT_FILE}`);
    console.log(`Total slides: ${files.length}`);
}

main().catch(err => {
    console.error('Error:', err);
    process.exit(1);
});
