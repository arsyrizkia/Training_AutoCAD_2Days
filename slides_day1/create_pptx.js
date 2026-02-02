const pptxgen = require('pptxgenjs');
const { chromium } = require('playwright');
const path = require('path');
const fs = require('fs');

async function createPresentation() {
    const slidesDir = __dirname;
    const outputFile = path.join(slidesDir, 'Training_AutoCAD_Day1.pptx');
    const tmpDir = '/tmp/autocad_slides';

    // Create temp directory for screenshots
    if (!fs.existsSync(tmpDir)) {
        fs.mkdirSync(tmpDir, { recursive: true });
    }

    // Get all slide HTML files and sort them
    const files = fs.readdirSync(slidesDir)
        .filter(f => f.startsWith('slide') && f.endsWith('.html'))
        .sort((a, b) => {
            const numA = parseInt(a.match(/slide(\d+)/)[1]);
            const numB = parseInt(b.match(/slide(\d+)/)[1]);
            return numA - numB;
        });

    console.log(`Found ${files.length} slides to process`);

    // Create presentation
    const pptx = new pptxgen();
    pptx.layout = 'LAYOUT_16x9';
    pptx.title = 'Training AutoCAD 2D - Day 1';
    pptx.author = 'AutoCAD Training';
    pptx.subject = 'Fundamental Drawing & Modification';

    // Launch browser
    const browser = await chromium.launch();
    const context = await browser.newContext({
        viewport: { width: 960, height: 540 }
    });

    for (let i = 0; i < files.length; i++) {
        const file = files[i];
        const htmlPath = path.join(slidesDir, file);
        const imgPath = path.join(tmpDir, `slide_${String(i + 1).padStart(2, '0')}.png`);

        console.log(`Processing ${i + 1}/${files.length}: ${file}`);

        // Take screenshot
        const page = await context.newPage();
        await page.goto(`file://${htmlPath}`);
        await page.setViewportSize({ width: 960, height: 540 });
        await page.screenshot({ path: imgPath, fullPage: false });
        await page.close();

        // Add slide with image
        const slide = pptx.addSlide();
        slide.addImage({
            path: imgPath,
            x: 0,
            y: 0,
            w: '100%',
            h: '100%'
        });
    }

    await browser.close();

    // Save presentation
    await pptx.writeFile({ fileName: outputFile });
    console.log(`\nPresentation saved: ${outputFile}`);
    console.log(`Total slides: ${files.length}`);

    // Cleanup temp files
    fs.readdirSync(tmpDir).forEach(f => fs.unlinkSync(path.join(tmpDir, f)));
    fs.rmdirSync(tmpDir);
}

createPresentation().catch(console.error);
