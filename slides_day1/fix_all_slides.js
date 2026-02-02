const cheerio = require('cheerio');
const fs = require('fs');
const path = require('path');

const TMP_DIR = path.join(__dirname, 'tmp_convert');

const files = fs.readdirSync(TMP_DIR)
    .filter(f => f.startsWith('slide') && f.endsWith('.html'));

console.log(`Fixing ${files.length} slides for html2pptx compatibility...\n`);

files.forEach(file => {
    const filePath = path.join(TMP_DIR, file);
    let html = fs.readFileSync(filePath, 'utf8');
    const $ = cheerio.load(html, { decodeEntities: false });

    // Fix 1: Update body styling - add padding for margins
    const styleTag = $('style');
    if (styleTag.length) {
        let css = styleTag.html();
        
        // Replace body padding to ensure 36pt margins (0.5")
        css = css.replace(/body\s*\{([^}]*)\}/g, (match, content) => {
            // Remove existing padding and add new
            content = content.replace(/padding[^;]*;?/g, '');
            content = content.replace(/margin[^;]*;?/g, '');
            return `body { ${content} padding: 36pt; margin: 0; box-sizing: border-box; }`;
        });
        
        // Reduce all heights to fit in available space (405pt - 72pt margins = 333pt)
        css = css.replace(/height:\s*280pt/g, 'height: 180pt');
        css = css.replace(/height:\s*200pt/g, 'height: 140pt');
        css = css.replace(/height:\s*125pt/g, 'height: 100pt');
        
        // Remove position: absolute (causes edge issues)
        css = css.replace(/position:\s*absolute[^;]*;?/g, '');
        css = css.replace(/bottom:\s*\d+pt[^;]*;?/g, '');
        css = css.replace(/top:\s*\d+pt[^;]*;?/g, '');
        css = css.replace(/left:\s*\d+pt[^;]*;?/g, '');
        css = css.replace(/right:\s*\d+pt[^;]*;?/g, '');
        
        styleTag.html(css);
    }

    // Fix 2: Remove positioned elements (slide-num, time-badge)
    $('.slide-num, .time-badge').remove();

    // Fix 3: Move backgrounds from span/p to parent div
    $('span, p').each((i, el) => {
        const $el = $(el);
        const style = $el.attr('style') || '';
        const cls = $el.attr('class') || '';
        
        // Check if has background
        if (style.includes('background') || 
            cls.includes('badge') || 
            cls.includes('cmd') || 
            cls.includes('key') ||
            cls.includes('shortcut')) {
            // Wrap in div and move styling
            const parent = $el.parent();
            if (!parent.is('div') || !parent.hasClass('wrapper')) {
                // Keep text, wrap element's styling in a div
                const text = $el.text();
                const bgStyle = style.match(/background[^;]+;?/)?.[0] || '';
                const colorStyle = style.match(/color[^;]+;?/)?.[0] || '';
                const paddingStyle = style.match(/padding[^;]+;?/)?.[0] || '';
                const radiusStyle = style.match(/border-radius[^;]+;?/)?.[0] || '';
                
                if (bgStyle) {
                    // Remove bg from element, wrap in styled div
                    $el.attr('style', (style || '').replace(/background[^;]+;?/g, ''));
                }
            }
        }
    });

    // Fix 4: Ensure all text in p/h tags (not span/div with text)
    $('div').each((i, el) => {
        const $el = $(el);
        const children = $el.children();
        const text = $el.clone().children().remove().end().text().trim();
        
        // If div has direct text (not in child tags), wrap in p
        if (text && children.length === 0) {
            $el.html(`<p>${text}</p>`);
        }
    });

    // Fix 5: Remove transform (not supported)
    $('[style*="transform"]').each((i, el) => {
        const $el = $(el);
        let style = $el.attr('style') || '';
        style = style.replace(/transform[^;]+;?/g, '');
        $el.attr('style', style);
    });

    // Fix 6: Clean up empty style attributes
    $('[style=""]').removeAttr('style');

    // Save
    fs.writeFileSync(filePath, $.html());
    console.log(`Fixed: ${file}`);
});

console.log('\nDone! Run conversion again.');
