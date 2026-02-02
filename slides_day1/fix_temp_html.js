const cheerio = require('cheerio');
const fs = require('fs');
const path = require('path');

const TMP_DIR = path.join(__dirname, 'tmp_convert');

// Get all HTML files in tmp_convert
const files = fs.readdirSync(TMP_DIR)
    .filter(f => f.endsWith('.html'))
    .sort();

console.log(`Found ${files.length} temp HTML files to process\n`);

let fixedCount = 0;

files.forEach(file => {
    const filePath = path.join(TMP_DIR, file);
    let html = fs.readFileSync(filePath, 'utf8');
    let originalHtml = html;

    const $ = cheerio.load(html, { decodeEntities: false });

    // Fix 1: Body height 400pt -> 405pt
    const styleTag = $('style');
    if (styleTag.length) {
        let css = styleTag.html();
        css = css.replace(/height:\s*400pt/g, 'height: 405pt');
        styleTag.html(css);
    }

    // Fix 2: Clean up broken title-bar structure
    $('.title-bar').each((i, el) => {
        const $el = $(el);
        const h = $el.html();
        // Remove empty <p> tags and fix structure
        $el.html(h.replace(/<p>\s*<\/p>/g, '').replace(/<\/p>\s*<p>/g, ''));
    });

    // Fix 3: Wrap all text nodes in divs with <p> tags
    // Target div classes that commonly have unwrapped text
    const textContainerClasses = [
        '.slide-num', '.badge', '.day-badge', '.session-badge', '.duration',
        '.highlight-label', '.stat-num', '.stat-label', '.comp-label', '.comp-text',
        '.era', '.year', '.event', '.benefit-icon', '.benefit-title', '.benefit-desc',
        '.app-icon', '.app-title', '.app-examples', '.idea-icon', '.idea-text',
        '.topic-item', '.option', '.obj-num', '.obj-text', '.check-item',
        '.step-num', '.step-text', '.task-num', '.ref-cmd', '.note',
        '.achievement-item', '.stats-title', '.session-title', '.session-items',
        '.question-title', '.achievement-title'
    ];

    textContainerClasses.forEach(cls => {
        $(cls).each((i, el) => {
            const $el = $(el);
            // Check if content is direct text (not already wrapped in p/h/ul/ol)
            const children = $el.children();
            if (children.length === 0) {
                // Direct text content
                const text = $el.text().trim();
                if (text && !$el.html().includes('<p>')) {
                    $el.html(`<p>${$el.html()}</p>`);
                }
            } else {
                // Check if there's unwrapped text alongside elements
                $el.contents().each((j, node) => {
                    if (node.type === 'text' && node.data.trim()) {
                        // Wrap text node
                        const text = node.data.trim();
                        if (text) {
                            $(node).replaceWith(`<p>${text}</p>`);
                        }
                    }
                });
            }
        });
    });

    // Fix 4: Also check for generic div children with text
    $('div').each((i, el) => {
        const $el = $(el);
        // Skip if already has proper structure or is a known container
        if ($el.hasClass('content') || $el.hasClass('title-bar') ||
            $el.hasClass('presenter-notes') || $el.hasClass('time-badge')) {
            return;
        }

        // Check direct children that might be text
        $el.contents().filter(function() {
            return this.type === 'text' && this.data.trim();
        }).each((j, textNode) => {
            const text = textNode.data.trim();
            // Skip if it's just whitespace between tags
            if (text && !text.match(/^\s*$/)) {
                $(textNode).replaceWith(`<p>${text}</p>`);
            }
        });
    });

    // Fix 5: Convert <br> to <br/> for proper XHTML
    $('br').each((i, el) => {
        // cheerio handles this automatically when we output
    });

    // Fix 6: Convert • bullet lists in <p> to proper <ul><li>
    $('p').each((i, el) => {
        const $el = $(el);
        const html = $el.html();
        if (html && html.includes('•')) {
            const lines = html.split('<br>').map(l => l.trim()).filter(l => l);
            if (lines.length > 1 && lines.every(l => l.startsWith('•'))) {
                const listItems = lines.map(l => `<li>${l.replace(/^•\s*/, '')}</li>`).join('');
                $el.replaceWith(`<ul>${listItems}</ul>`);
            } else if (html.startsWith('•')) {
                // Single bullet item
                $el.html(html.replace(/^•\s*/, ''));
            }
        }
    });

    // Fix 7: Remove SVG elements (they cause className.includes errors in html2pptx)
    // Replace SVG with a placeholder text
    $('svg').each((i, el) => {
        const $el = $(el);
        const parent = $el.parent();
        // Replace SVG with a simple placeholder
        $el.replaceWith('<p style="color: #7f8c8d; font-style: italic;">[Diagram]</p>');
    });

    // Output
    const newHtml = $.html();

    if (newHtml !== originalHtml) {
        fs.writeFileSync(filePath, newHtml);
        console.log(`Fixed: ${file}`);
        fixedCount++;
    } else {
        console.log(`No changes: ${file}`);
    }
});

console.log(`\n${'='.repeat(40)}`);
console.log(`Fixed ${fixedCount} files`);
console.log(`Total processed: ${files.length} files`);
