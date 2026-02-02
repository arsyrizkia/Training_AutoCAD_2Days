const cheerio = require('cheerio');
const fs = require('fs');
const path = require('path');

const TMP_DIR = path.join(__dirname, 'tmp_convert');

// Max usable height: 405pt - 36pt (0.5" margin) = 369pt
// But we need header space too, so content area is about 310pt

// Read all temp HTML files
const files = fs.readdirSync(TMP_DIR)
    .filter(f => f.startsWith('slide') && f.endsWith('.html'));

console.log(`Found ${files.length} files to check\n`);

let fixedCount = 0;

files.forEach(file => {
    const filePath = path.join(TMP_DIR, file);
    let html = fs.readFileSync(filePath, 'utf8');
    const $ = cheerio.load(html, { decodeEntities: false });

    let modified = false;

    // Fix 1: Reduce body height to exactly 405pt and ensure proper structure
    const styleTag = $('style');
    if (styleTag.length) {
        let css = styleTag.html();

        // Ensure body has correct dimensions
        if (!css.includes('height: 405pt') && css.includes('height:')) {
            css = css.replace(/height:\s*\d+pt/g, 'height: 405pt');
            modified = true;
        }

        // Reduce font sizes throughout
        css = css.replace(/font-size:\s*26pt/g, 'font-size: 22pt');
        css = css.replace(/font-size:\s*24pt/g, 'font-size: 20pt');
        css = css.replace(/font-size:\s*16pt/g, 'font-size: 14pt');
        css = css.replace(/font-size:\s*14pt/g, 'font-size: 12pt');
        css = css.replace(/font-size:\s*13pt/g, 'font-size: 11pt');
        css = css.replace(/font-size:\s*12pt/g, 'font-size: 10pt');
        css = css.replace(/font-size:\s*11pt/g, 'font-size: 10pt');

        // Reduce padding
        css = css.replace(/padding:\s*15pt\s+25pt/g, 'padding: 10pt 20pt');
        css = css.replace(/padding:\s*12pt\s+30pt/g, 'padding: 8pt 20pt');
        css = css.replace(/padding:\s*15pt/g, 'padding: 10pt');
        css = css.replace(/padding:\s*12pt/g, 'padding: 8pt');

        // Reduce margins
        css = css.replace(/margin-bottom:\s*12pt/g, 'margin-bottom: 6pt');
        css = css.replace(/margin-bottom:\s*10pt/g, 'margin-bottom: 5pt');
        css = css.replace(/margin:\s*0\s+0\s+12pt\s+0/g, 'margin: 0 0 6pt 0');
        css = css.replace(/margin:\s*0\s+0\s+10pt\s+0/g, 'margin: 0 0 5pt 0');

        // Reduce gaps
        css = css.replace(/gap:\s*20pt/g, 'gap: 10pt');
        css = css.replace(/gap:\s*15pt/g, 'gap: 8pt');

        // Reduce line-height
        css = css.replace(/line-height:\s*1\.6/g, 'line-height: 1.3');
        css = css.replace(/line-height:\s*1\.5/g, 'line-height: 1.3');
        css = css.replace(/line-height:\s*1\.4/g, 'line-height: 1.2');

        styleTag.html(css);
        modified = true;
    }

    // Fix 2: Remove slide-num that's positioned at bottom (causes edge issues)
    const slideNum = $('.slide-num');
    if (slideNum.length) {
        slideNum.remove();
        modified = true;
    }

    // Fix 3: Remove time-badge
    const timeBadge = $('.time-badge');
    if (timeBadge.length) {
        timeBadge.remove();
        modified = true;
    }

    // Fix 4: Limit content in exercises/tasks - keep only first 3-4 items
    const exercises = $('.exercise, .task, .method, .step, .tip-item, .check-item, .ref-item');
    if (exercises.length > 4) {
        exercises.each((i, el) => {
            if (i >= 4) {
                $(el).remove();
                modified = true;
            }
        });
    }

    // Fix 5: Truncate long text in paragraphs
    $('p').each((i, el) => {
        const $el = $(el);
        const text = $el.text();
        if (text.length > 200) {
            // Truncate to first 200 chars
            const truncated = text.substring(0, 200) + '...';
            $el.text(truncated);
            modified = true;
        }
    });

    // Fix 6: Remove nested divs that might cause layout issues - flatten structure
    // Keep only essential structure

    // Fix 7: Ensure body has overflow hidden
    $('body').attr('style', ($('body').attr('style') || '') + '; overflow: hidden;');
    modified = true;

    if (modified) {
        fs.writeFileSync(filePath, $.html());
        console.log(`Fixed: ${file}`);
        fixedCount++;
    }
});

console.log(`\nFixed ${fixedCount} files`);
