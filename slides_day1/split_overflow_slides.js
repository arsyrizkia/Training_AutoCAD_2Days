const cheerio = require('cheerio');
const fs = require('fs');
const path = require('path');

const TMP_DIR = path.join(__dirname, 'tmp_convert');

// Slides with significant overflow that need splitting (based on conversion errors)
const OVERFLOW_SLIDES = [
    'slide02_agenda.html',
    'slide03_objectives.html',
    'slide04_icebreaker.html',
    'slide06_why_autocad.html',
    'slide10_interface_overview.html',
    'slide12_workshop_ribbon.html',
    'slide14_workshop_cmdline.html',
    'slide15_settings.html',
    'slide16_workshop_settings.html',
    'slide22_circle.html',
    'slide23_workshop_circle.html',
    'slide25_workshop_rectangle.html',
    'slide26_arc.html',
    'slide27_workshop_arc.html',
    'slide29_workshop_polygon.html',
    'slide30_polyline.html',
    'slide31_workshop_polyline.html',
    'slide32_osnap.html',
    'slide33_workshop_osnap.html',
    'slide34_miniproject_house.html',
    'slide38_workshop_absolute.html',
    'slide39_coord_relative.html',
    'slide40_workshop_relative.html',
    'slide41_coord_polar.html',
    'slide42_workshop_polar.html',
    'slide43_scale.html',
    'slide44_miniproject_triangle.html',
    'slide46_move_copy.html',
];

console.log('Splitting overflow slides into 2 parts...\n');

// Helper to create slide header HTML
function createSlideHeader(title, isWorkshop, slideNum, totalSlides) {
    const bgColor = isWorkshop ? '#27AE60' : '#1A5276';
    const badge = isWorkshop ? `<span class="workshop-badge"><p>WORKSHOP</p></span>` : '';

    return `<div class="title-bar" style="background: ${bgColor};">
    <h1>${title}</h1>
    ${badge}
</div>`;
}

// Process each overflow slide
OVERFLOW_SLIDES.forEach(filename => {
    const filePath = path.join(TMP_DIR, filename);

    if (!fs.existsSync(filePath)) {
        console.log(`Skip: ${filename} (not found)`);
        return;
    }

    const html = fs.readFileSync(filePath, 'utf8');
    const $ = cheerio.load(html, { decodeEntities: false });

    // Get title
    const title = $('h1').first().text().trim();
    const isWorkshop = html.includes('workshop-badge') || filename.includes('workshop_');

    // Get content div
    const contentDiv = $('.content');
    if (!contentDiv.length) {
        console.log(`Skip: ${filename} (no .content div)`);
        return;
    }

    // Get all direct children of content
    const children = contentDiv.children().toArray();

    if (children.length < 2) {
        console.log(`Skip: ${filename} (not enough children to split)`);
        return;
    }

    // Split content in half
    const midpoint = Math.ceil(children.length / 2);
    const firstHalf = children.slice(0, midpoint);
    const secondHalf = children.slice(midpoint);

    // Get the style tag
    const styleContent = $('style').html();

    // Create Part 1 HTML
    const part1Html = `<!DOCTYPE html><html><head><style>
${styleContent}
</style></head><body>
<div class="title-bar"${isWorkshop ? ' style="background: #27AE60;"' : ''}>
    <h1>${title} (1/2)</h1>
    ${isWorkshop ? '<span class="workshop-badge"><p>WORKSHOP</p></span>' : ''}
</div>
<div class="content">
${firstHalf.map(el => $.html(el)).join('\n')}
</div>
<div class="slide-num"><p>Part 1</p></div>
</body></html>`;

    // Create Part 2 HTML
    const part2Html = `<!DOCTYPE html><html><head><style>
${styleContent}
</style></head><body>
<div class="title-bar"${isWorkshop ? ' style="background: #27AE60;"' : ''}>
    <h1>${title} (2/2)</h1>
    ${isWorkshop ? '<span class="workshop-badge"><p>WORKSHOP</p></span>' : ''}
</div>
<div class="content">
${secondHalf.map(el => $.html(el)).join('\n')}
</div>
<div class="slide-num"><p>Part 2</p></div>
</body></html>`;

    // Write part 1 (overwrite original)
    fs.writeFileSync(filePath, part1Html);

    // Write part 2 (new file)
    const part2Filename = filename.replace('.html', '_pt2.html');
    fs.writeFileSync(path.join(TMP_DIR, part2Filename), part2Html);

    console.log(`Split: ${filename} -> ${filename} + ${part2Filename}`);
});

console.log('\nDone! Now run the conversion again.');
