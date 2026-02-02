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

// Detect slide type from HTML content
function detectSlideType(filename, html) {
    if (filename.includes('section_')) return 'section';
    if (filename.includes('workshop_') || filename.includes('miniproject_') || filename.includes('finalproject_')) return 'workshop';
    if (html.includes('linear-gradient(135deg, #e67e22') || html.includes('project-badge')) return 'project';
    if (html.includes('linear-gradient(135deg, #27ae60') || html.includes('workshop-badge')) return 'workshop';
    if (html.includes('linear-gradient(135deg, #16a085')) return 'sectionTeal';
    if (html.includes('linear-gradient(135deg, #8e44ad')) return 'sectionPurple';
    if (filename.includes('closing')) return 'closing';
    return 'theory';
}

// Extract presenter notes from HTML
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

// Transform HTML for PPTX conversion
function transformHtmlForPptx(html, slideType, gradientFiles) {
    let $ = cheerio.load(html);

    // Remove presenter notes (hidden anyway)
    $('.presenter-notes').remove();

    // Remove time badge as requested
    $('.time-badge').remove();

    // Handle title bar gradient -> PNG background
    const titleBar = $('.title-bar');
    if (titleBar.length) {
        const gradientFile = gradientFiles[slideType] || gradientFiles.theory;
        // Replace inline style gradient with solid color fallback and PNG
        titleBar.attr('style', function(i, style) {
            if (!style) return style;
            // Replace gradient with solid color
            return style.replace(/linear-gradient\([^)]+\)/g, `url('${gradientFile}')`);
        });
    }

    // For section slides with full gradient background
    if (slideType === 'section' || slideType === 'sectionPurple' || slideType === 'sectionTeal') {
        const body = $('body');
        const gradientFile = gradientFiles[slideType] || gradientFiles.sectionPurple;
        body.css('background-image', `url('${gradientFile}')`);
        body.css('background-size', 'cover');
    }

    // Ensure text is in proper tags (convert span text to p if needed)
    // The html2pptx library needs text in p/h1-h6/ul/ol tags

    return $.html();
}

// Create a simplified HTML version that html2pptx can process
function createSimplifiedHtml(html, slideType, gradientFiles) {
    let $ = cheerio.load(html);

    // Remove presenter notes
    $('.presenter-notes').remove();

    // Remove time badge
    $('.time-badge').remove();

    // Get slide type colors
    let barColor;
    switch(slideType) {
        case 'workshop': barColor = '#27AE60'; break;
        case 'project': barColor = '#E67E22'; break;
        case 'section':
        case 'sectionPurple': barColor = '#8E44AD'; break;
        case 'sectionTeal': barColor = '#16A085'; break;
        default: barColor = '#1A5276';
    }

    // Replace gradient styles with solid colors (gradients don't convert)
    const styleTag = $('style');
    if (styleTag.length) {
        let css = styleTag.html();
        // Replace all linear-gradient with solid colors
        css = css.replace(/linear-gradient\(135deg,\s*#1a5276,\s*#2980b9\)/gi, barColor);
        css = css.replace(/linear-gradient\(135deg,\s*#27ae60,\s*#2ecc71\)/gi, '#27AE60');
        css = css.replace(/linear-gradient\(135deg,\s*#8e44ad,\s*#9b59b6\)/gi, '#8E44AD');
        css = css.replace(/linear-gradient\(135deg,\s*#16a085,\s*#1abc9c\)/gi, '#16A085');
        css = css.replace(/linear-gradient\(135deg,\s*#e67e22,\s*#f39c12\)/gi, '#E67E22');
        css = css.replace(/linear-gradient\([^)]+\)/gi, barColor);
        styleTag.html(css);
    }

    // Also fix inline styles
    $('[style*="linear-gradient"]').each((i, el) => {
        const $el = $(el);
        let style = $el.attr('style');
        style = style.replace(/linear-gradient\([^)]+\)/gi, barColor);
        $el.attr('style', style);
    });

    return $.html();
}

async function main() {
    console.log('Starting HTML to PPTX conversion...\n');

    // Create temp directory
    if (!fs.existsSync(TMP_DIR)) {
        fs.mkdirSync(TMP_DIR, { recursive: true });
    }

    // Create gradient PNGs for title bars (50pt height for title bar)
    console.log('Creating gradient backgrounds...');
    const gradientFiles = {};
    for (const [name, colors] of Object.entries(GRADIENTS)) {
        const filename = path.join(TMP_DIR, `gradient_${name}.png`);
        await createGradientPng(name, colors.color1, colors.color2, 960, 50, filename);
        gradientFiles[name] = filename;
    }

    // Create full-slide gradients for section slides
    for (const name of ['sectionPurple', 'sectionTeal']) {
        const colors = GRADIENTS[name];
        const filename = path.join(TMP_DIR, `gradient_full_${name}.png`);
        await createGradientPng(name, colors.color1, colors.color2, 960, 540, filename);
        gradientFiles[`${name}_full`] = filename;
    }
    console.log('Gradient backgrounds created.\n');

    // Get all slide HTML files
    const files = fs.readdirSync(SLIDES_DIR)
        .filter(f => f.startsWith('slide') && f.endsWith('.html'))
        .sort((a, b) => {
            const numA = parseInt(a.match(/slide(\d+)/)[1]);
            const numB = parseInt(b.match(/slide(\d+)/)[1]);
            return numA - numB;
        });

    console.log(`Found ${files.length} slides to process\n`);

    // Create presentation
    const pptx = new pptxgen();
    pptx.layout = 'LAYOUT_16x9';
    pptx.title = 'Training AutoCAD 2D - Day 1';
    pptx.author = 'AutoCAD Training';
    pptx.subject = 'Fundamental Drawing & Modification';

    // Process each slide
    for (let i = 0; i < files.length; i++) {
        const file = files[i];
        const htmlPath = path.join(SLIDES_DIR, file);
        const originalHtml = fs.readFileSync(htmlPath, 'utf8');

        console.log(`Processing ${i + 1}/${files.length}: ${file}`);

        // Detect slide type
        const slideType = detectSlideType(file, originalHtml);

        // Extract presenter notes BEFORE modifying HTML
        const notes = extractPresenterNotes(originalHtml);

        // Create simplified HTML for conversion
        const simplifiedHtml = createSimplifiedHtml(originalHtml, slideType, gradientFiles);

        // Write temp HTML file
        const tempHtmlPath = path.join(TMP_DIR, file);
        fs.writeFileSync(tempHtmlPath, simplifiedHtml);

        try {
            // Convert using html2pptx
            const { slide } = await html2pptx(tempHtmlPath, pptx, { tmpDir: TMP_DIR });

            // Add presenter notes
            if (notes) {
                slide.addNotes(notes);
            }
        } catch (err) {
            console.error(`  Error processing ${file}:`, err.message);
            // Create a fallback slide
            const slide = pptx.addSlide();
            const $ = cheerio.load(originalHtml);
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

    // Cleanup temp files
    console.log('\nCleaning up temporary files...');
    fs.readdirSync(TMP_DIR).forEach(f => fs.unlinkSync(path.join(TMP_DIR, f)));
    fs.rmdirSync(TMP_DIR);
    console.log('Done!');
}

main().catch(err => {
    console.error('Error:', err);
    process.exit(1);
});
