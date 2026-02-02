const pptxgen = require('pptxgenjs');
const cheerio = require('cheerio');
const fs = require('fs');
const path = require('path');

// Slide dimensions (16:9)
const SLIDE_W = 10; // inches
const SLIDE_H = 5.625; // inches

// Color mapping (without #)
const COLORS = {
    theoryBar: '1A5276',
    workshopBar: '27AE60',
    sectionBg: '8E44AD',
    projectBar: 'E67E22',
    closingBar: '1A5276',
    white: 'FFFFFF',
    bodyText: '1C2833',
    orange: 'F39C12',
    red: 'C0392B',
    teal: '16A085'
};

function detectSlideType(filename, $) {
    const html = $.html();
    if (filename.includes('section_')) return 'section';
    if (filename.includes('workshop_') || filename.includes('miniproject_') || filename.includes('finalproject_')) return 'workshop';
    if (html.includes('linear-gradient(135deg, #e67e22') || html.includes('project-badge')) return 'project';
    if (html.includes('linear-gradient(135deg, #27ae60') || html.includes('workshop-badge')) return 'workshop';
    if (html.includes('linear-gradient(135deg, #16a085') || filename.includes('section_modify')) return 'section';
    if (html.includes('linear-gradient(135deg, #8e44ad') || filename.includes('section_koordinat')) return 'section';
    if (filename.includes('closing')) return 'closing';
    return 'theory';
}

function getBarColor(slideType) {
    switch(slideType) {
        case 'workshop': return COLORS.workshopBar;
        case 'section': return COLORS.sectionBg;
        case 'project': return COLORS.projectBar;
        case 'closing': return COLORS.closingBar;
        default: return COLORS.theoryBar;
    }
}

function extractTitle($) {
    // Try different title selectors
    let title = $('h1').first().text().trim();
    if (!title) title = $('.title-bar h1').text().trim();
    if (!title) title = $('h1').text().trim();
    return title || 'Untitled Slide';
}

function extractPresenterNotes($) {
    const notesDiv = $('.presenter-notes');
    if (!notesDiv.length) return '';

    // Get text content and clean it up
    let notes = notesDiv.text()
        .replace(/\s+/g, ' ')  // normalize whitespace
        .replace(/CATATAN PRESENTER/g, '\nCATATAN PRESENTER')
        .replace(/Durasi:/g, '\n\nDurasi:')
        .replace(/Script \(Baca Langsung\):/g, '\n\nScript:\n')
        .replace(/Poin Utama:/g, '\n\nPoin Utama:\n')
        .replace(/Tips:/g, '\n\nTips:\n')
        .replace(/Transisi:/g, '\n\nTransisi:\n')
        .replace(/Pertanyaan yang Mungkin Muncul:/g, '\n\nQ&A:\n')
        .replace(/DEMO LANGSUNG:/g, '\n\nDEMO:\n')
        .trim();

    return notes;
}

function extractContent($) {
    const content = [];

    // Extract h2 headings
    $('h2').each((i, el) => {
        const text = $(el).text().trim();
        if (text) content.push({ type: 'heading', text });
    });

    // Extract paragraphs (not in presenter-notes)
    $('.content p, .main p, .left-panel p, .right-panel p').each((i, el) => {
        if (!$(el).closest('.presenter-notes').length) {
            const text = $(el).text().trim();
            if (text) content.push({ type: 'paragraph', text });
        }
    });

    // Extract list items
    $('.content li, .main li, .exercises li').each((i, el) => {
        if (!$(el).closest('.presenter-notes').length) {
            const text = $(el).text().trim();
            if (text) content.push({ type: 'bullet', text });
        }
    });

    return content;
}

function extractBadges($) {
    const badges = [];

    // Workshop badge
    if ($('.workshop-badge').length) {
        badges.push({ text: 'WORKSHOP', color: COLORS.orange });
    }

    // Project badge
    if ($('.project-badge').length) {
        badges.push({ text: 'PROJECT', color: COLORS.red });
    }

    // Important badge
    if ($('.important-badge').length) {
        badges.push({ text: 'CRITICAL', color: COLORS.orange });
    }

    return badges;
}

function extractTimeBadge($) {
    const timeBadge = $('.time-badge').text().trim();
    return timeBadge || null;
}

function extractSlideNumber($) {
    const slideNum = $('.slide-num').text().trim();
    return slideNum || null;
}

function createSlide(pptx, slideData) {
    const slide = pptx.addSlide();
    const { title, slideType, content, badges, timeBadge, slideNum, notes } = slideData;

    const barColor = getBarColor(slideType);
    const barHeight = slideType === 'section' ? SLIDE_H : 0.6;

    if (slideType === 'section') {
        // Full background for section slides
        slide.addShape(pptx.shapes.RECTANGLE, {
            x: 0, y: 0, w: SLIDE_W, h: SLIDE_H,
            fill: { color: barColor }
        });

        // Centered title
        slide.addText(title, {
            x: 0.5, y: SLIDE_H / 2 - 0.5, w: SLIDE_W - 1, h: 1,
            fontSize: 36, bold: true, color: COLORS.white,
            align: 'center', valign: 'middle'
        });
    } else {
        // Title bar
        slide.addShape(pptx.shapes.RECTANGLE, {
            x: 0, y: 0, w: SLIDE_W, h: barHeight,
            fill: { color: barColor }
        });

        // Title text
        slide.addText(title, {
            x: 0.3, y: 0.1, w: SLIDE_W - 2, h: barHeight - 0.2,
            fontSize: 20, bold: true, color: COLORS.white,
            valign: 'middle'
        });

        // Badges
        let badgeX = SLIDE_W - 1.5;
        badges.forEach(badge => {
            slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
                x: badgeX, y: 0.15, w: 1.2, h: 0.35,
                fill: { color: badge.color },
                rectRadius: 0.1
            });
            slide.addText(badge.text, {
                x: badgeX, y: 0.15, w: 1.2, h: 0.35,
                fontSize: 9, bold: true, color: COLORS.white,
                align: 'center', valign: 'middle'
            });
            badgeX -= 1.4;
        });

        // Content area
        let contentY = barHeight + 0.2;
        const contentX = 0.3;
        const contentW = SLIDE_W - 0.6;

        content.forEach(item => {
            if (item.type === 'heading') {
                slide.addText(item.text, {
                    x: contentX, y: contentY, w: contentW, h: 0.4,
                    fontSize: 14, bold: true, color: barColor
                });
                contentY += 0.45;
            } else if (item.type === 'paragraph') {
                slide.addText(item.text, {
                    x: contentX, y: contentY, w: contentW, h: 0.35,
                    fontSize: 11, color: COLORS.bodyText,
                    wrap: true
                });
                contentY += 0.4;
            } else if (item.type === 'bullet') {
                slide.addText(item.text, {
                    x: contentX + 0.2, y: contentY, w: contentW - 0.2, h: 0.3,
                    fontSize: 10, color: COLORS.bodyText,
                    bullet: { type: 'bullet' },
                    wrap: true
                });
                contentY += 0.35;
            }

            // Prevent overflow
            if (contentY > SLIDE_H - 0.5) return;
        });
    }

    // Time badge
    if (timeBadge) {
        slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
            x: 0.2, y: SLIDE_H - 0.4, w: 0.9, h: 0.3,
            fill: { color: '333333' },
            rectRadius: 0.1
        });
        slide.addText(timeBadge, {
            x: 0.2, y: SLIDE_H - 0.4, w: 0.9, h: 0.3,
            fontSize: 8, color: COLORS.white,
            align: 'center', valign: 'middle'
        });
    }

    // Slide number
    if (slideNum) {
        slide.addText(slideNum, {
            x: SLIDE_W - 1, y: SLIDE_H - 0.3, w: 0.8, h: 0.2,
            fontSize: 8, color: '7F8C8D',
            align: 'right'
        });
    }

    // Add presenter notes
    if (notes) {
        slide.addNotes(notes);
    }

    return slide;
}

async function createPresentation() {
    const slidesDir = __dirname;
    const outputFile = path.join(slidesDir, 'Training_AutoCAD_Day1_Editable.pptx');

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

    for (let i = 0; i < files.length; i++) {
        const file = files[i];
        const htmlPath = path.join(slidesDir, file);

        console.log(`Processing ${i + 1}/${files.length}: ${file}`);

        // Read and parse HTML
        const html = fs.readFileSync(htmlPath, 'utf8');
        const $ = cheerio.load(html);

        // Extract slide data
        const slideData = {
            title: extractTitle($),
            slideType: detectSlideType(file, $),
            content: extractContent($),
            badges: extractBadges($),
            timeBadge: extractTimeBadge($),
            slideNum: extractSlideNumber($),
            notes: extractPresenterNotes($)
        };

        // Create slide
        createSlide(pptx, slideData);
    }

    // Save presentation
    await pptx.writeFile({ fileName: outputFile });
    console.log(`\nPresentation saved: ${outputFile}`);
    console.log(`Total slides: ${files.length}`);
    console.log('All slides have editable text and speaker notes!');
}

createPresentation().catch(console.error);
