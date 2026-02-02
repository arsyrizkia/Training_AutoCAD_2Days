const cheerio = require('cheerio');
const fs = require('fs');
const path = require('path');

const SLIDES_DIR = __dirname;
const TMP_DIR = path.join(SLIDES_DIR, 'tmp_convert');

// Detect slide type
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

// Basic transform - just remove presenter notes, time badge, replace gradients
function basicTransform(html, slideType) {
    let $ = cheerio.load(html);

    // Remove presenter notes
    $('.presenter-notes').remove();

    // Remove time badge
    $('.time-badge').remove();

    // Get bar color for gradient replacement
    let barColor;
    switch(slideType) {
        case 'workshop': barColor = '#27AE60'; break;
        case 'project': barColor = '#E67E22'; break;
        case 'section':
        case 'sectionPurple': barColor = '#8E44AD'; break;
        case 'sectionTeal': barColor = '#16A085'; break;
        case 'closing': barColor = '#1A5276'; break;
        default: barColor = '#1A5276';
    }

    // Replace gradients in style tag
    const styleTag = $('style');
    if (styleTag.length) {
        let css = styleTag.html();
        css = css.replace(/linear-gradient\(135deg,\s*#1a5276,\s*#2980b9\)/gi, '#1A5276');
        css = css.replace(/linear-gradient\(135deg,\s*#27ae60,\s*#2ecc71\)/gi, '#27AE60');
        css = css.replace(/linear-gradient\(135deg,\s*#8e44ad,\s*#9b59b6\)/gi, '#8E44AD');
        css = css.replace(/linear-gradient\(135deg,\s*#16a085,\s*#1abc9c\)/gi, '#16A085');
        css = css.replace(/linear-gradient\(135deg,\s*#e67e22,\s*#f39c12\)/gi, '#E67E22');
        css = css.replace(/linear-gradient\([^)]+\)/gi, barColor);
        styleTag.html(css);
    }

    // Fix inline gradient styles
    $('[style*="linear-gradient"]').each((i, el) => {
        let style = $(el).attr('style');
        style = style.replace(/linear-gradient\([^)]+\)/gi, barColor);
        $(el).attr('style', style);
    });

    return $.html();
}

// Main
console.log('Preparing temp HTML files...\n');
console.log('NOTE: Existing temp files will NOT be overwritten!\n');

// Create temp directory if not exists
if (!fs.existsSync(TMP_DIR)) {
    fs.mkdirSync(TMP_DIR, { recursive: true });
}

// Get all slide files from original folder
const files = fs.readdirSync(SLIDES_DIR)
    .filter(f => f.startsWith('slide') && f.endsWith('.html'))
    .sort((a, b) => {
        const numA = parseInt(a.match(/slide(\d+)/)[1]);
        const numB = parseInt(b.match(/slide(\d+)/)[1]);
        return numA - numB;
    });

console.log(`Found ${files.length} original slides\n`);

let created = 0;
let skipped = 0;

// Transform each file
files.forEach((file, i) => {
    const tempPath = path.join(TMP_DIR, file);

    // Skip if temp file already exists
    if (fs.existsSync(tempPath)) {
        console.log(`${i + 1}. ${file} - SKIPPED (already exists)`);
        skipped++;
        return;
    }

    const htmlPath = path.join(SLIDES_DIR, file);
    const html = fs.readFileSync(htmlPath, 'utf8');
    const slideType = detectSlideType(file, html);
    const transformed = basicTransform(html, slideType);

    fs.writeFileSync(tempPath, transformed);
    console.log(`${i + 1}. ${file} - CREATED`);
    created++;
});

console.log(`\n${'='.repeat(40)}`);
console.log(`Created: ${created} new temp files`);
console.log(`Skipped: ${skipped} existing files`);
console.log(`Total: ${files.length} slides`);
console.log(`\nTemp folder: ${TMP_DIR}`);
console.log(`\nNow edit each temp file to wrap text in <p>, <h1>-<h6>, <ul>, <ol> tags!`);
