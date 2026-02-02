const pptxgen = require('pptxgenjs');
const cheerio = require('cheerio');
const fs = require('fs');
const path = require('path');

// Slide dimensions (16:9) - 10" x 5.625"
const SLIDE_W = 10;
const SLIDE_H = 5.625;

// Scale factor: HTML 720pt → 10" (1pt = 10/720 = 0.01389")
const SCALE = 10 / 720;

// Colors (without #)
const COLORS = {
    theoryBar: '1A5276',
    theoryBarLight: '2980B9',
    workshopBar: '27AE60',
    workshopBarLight: '2ECC71',
    sectionPurple: '8E44AD',
    sectionTeal: '16A085',
    projectBar: 'E67E22',
    white: 'FFFFFF',
    bodyText: '1C2833',
    lightGray: 'F8F9FA',
    darkGray: '7F8C8D',
    cmdBoxBg: '1C2833',
    cmdBoxAlt: '2C3E50',
    cmdGreen: '2ECC71',
    orange: 'F39C12',
    red: 'C0392B',
    blue: '3498DB',
    yellowBg: 'FFEAA7',
    greenBg: 'D5F4E6',
    orangeBg: 'FDEBD0',
    darkOrange: 'D35400',
    darkGreen: '1E8449',
    brownOrange: 'A04000'
};

function detectSlideType(filename, $) {
    const html = $.html();
    if (filename.includes('section_')) return 'section';
    if (filename.includes('workshop_') || filename.includes('miniproject_') || filename.includes('finalproject_')) return 'workshop';
    if (html.includes('linear-gradient(135deg, #e67e22') || html.includes('project-badge')) return 'project';
    if (html.includes('linear-gradient(135deg, #27ae60') || html.includes('workshop-badge')) return 'workshop';
    if (html.includes('linear-gradient(135deg, #16a085')) return 'section';
    if (html.includes('linear-gradient(135deg, #8e44ad')) return 'section';
    if (filename.includes('closing')) return 'closing';
    return 'theory';
}

function getBarColor(slideType) {
    switch(slideType) {
        case 'workshop': return COLORS.workshopBar;
        case 'section': return COLORS.sectionPurple;
        case 'project': return COLORS.projectBar;
        case 'closing': return COLORS.theoryBar;
        default: return COLORS.theoryBar;
    }
}

function extractTitle($) {
    let title = $('h1').first().text().trim();
    if (!title) title = $('.title-bar h1').text().trim();
    return title || 'Untitled';
}

function extractPresenterNotes($) {
    const notesDiv = $('.presenter-notes');
    if (!notesDiv.length) return '';

    let notes = notesDiv.text()
        .replace(/\s+/g, ' ')
        .replace(/CATATAN PRESENTER/g, '\n\nCATATAN PRESENTER')
        .replace(/Durasi:/g, '\nDurasi:')
        .replace(/Script \(Baca Langsung\):/g, '\n\nScript:\n')
        .replace(/Poin Utama:/g, '\n\nPoin Utama:\n')
        .replace(/Tips:/g, '\n\nTips:\n')
        .replace(/Transisi:/g, '\n\nTransisi:\n')
        .replace(/DEMO LANGSUNG/g, '\n\nDEMO:\n')
        .replace(/Instruksi untuk Peserta:/g, '\n\nInstruksi:\n')
        .replace(/Masalah Umum:/g, '\n\nMasalah Umum:\n')
        .trim();
    return notes;
}

function extractSlideNumber($) {
    return $('.slide-num').text().trim() || null;
}

function hasTwoColumns($) {
    return $('.content').children().length >= 2 &&
           ($('.main').length > 0 || $('.exercises').length > 0 || $('.left-panel').length > 0);
}

function hasWorkshopBadge($) {
    return $('.workshop-badge').length > 0;
}

function hasProjectBadge($) {
    return $('.project-badge').length > 0;
}

// Extract structured content from HTML
function extractStructuredContent($) {
    const result = {
        cmdBox: null,
        headings: [],
        steps: [],
        bullets: [],
        paragraphs: [],
        exercises: [],
        tipsBox: null,
        exampleBoxes: [],
        challengeBox: null,
        shapePreview: []
    };

    // Command box
    const cmdBox = $('.cmd-box');
    if (cmdBox.length) {
        result.cmdBox = {
            label: cmdBox.find('.cmd-label').text().trim(),
            main: cmdBox.find('.cmd-main').text().trim(),
            alias: cmdBox.find('.cmd-alias').text().trim()
        };
    }

    // Main headings (h2)
    $('.content h2, .main h2, .exercises h2').each((i, el) => {
        if (!$(el).closest('.presenter-notes').length) {
            result.headings.push($(el).text().trim());
        }
    });

    // Steps
    $('.step').each((i, el) => {
        if (!$(el).closest('.presenter-notes').length) {
            const num = $(el).find('.step-num').text().trim();
            const text = $(el).find('.step-text').text().trim();
            result.steps.push({ num, text });
        }
    });

    // Exercises
    $('.exercise').each((i, el) => {
        if (!$(el).closest('.presenter-notes').length) {
            const title = $(el).find('.ex-title').text().trim();
            const steps = $(el).find('.ex-steps').text().trim();
            result.exercises.push({ title, steps });
        }
    });

    // Tips box
    const tipsBox = $('.tips-box');
    if (tipsBox.length) {
        const title = tipsBox.find('h3').text().trim();
        const items = [];
        tipsBox.find('.tip-item').each((i, el) => {
            items.push($(el).text().trim());
        });
        result.tipsBox = { title, items };
    }

    // Example boxes
    $('.example-box').each((i, el) => {
        const title = $(el).find('h3').text().trim();
        const text = $(el).find('.example-text').text().trim();
        const isOrange = $(el).attr('style')?.includes('fdebd0');
        result.exampleBoxes.push({ title, text, isOrange });
    });

    // Challenge box
    const challengeBox = $('.challenge');
    if (challengeBox.length) {
        result.challengeBox = {
            title: challengeBox.find('h3').text().trim(),
            text: challengeBox.find('p').text().trim()
        };
    }

    // Shape preview captions
    $('.shape-caption').each((i, el) => {
        result.shapePreview.push($(el).text().trim());
    });

    // General bullets/list items
    $('.content li, .main li').each((i, el) => {
        if (!$(el).closest('.presenter-notes').length &&
            !$(el).closest('.tips-box').length &&
            !$(el).closest('.exercise').length) {
            result.bullets.push($(el).text().trim());
        }
    });

    // Paragraphs
    $('.content p, .main p, .sidebar p').each((i, el) => {
        if (!$(el).closest('.presenter-notes').length &&
            !$(el).closest('.tips-box').length &&
            !$(el).closest('.example-box').length &&
            !$(el).closest('.challenge').length &&
            !$(el).closest('.exercise').length) {
            const text = $(el).text().trim();
            if (text && text.length > 5) {
                result.paragraphs.push(text);
            }
        }
    });

    return result;
}

function createSectionSlide(pptx, slideData) {
    const slide = pptx.addSlide();
    const { title, notes } = slideData;

    // Full background
    slide.addShape(pptx.shapes.RECTANGLE, {
        x: 0, y: 0, w: SLIDE_W, h: SLIDE_H,
        fill: { color: COLORS.sectionPurple }
    });

    // Centered title
    slide.addText(title, {
        x: 0.5, y: SLIDE_H / 2 - 0.6, w: SLIDE_W - 1, h: 1.2,
        fontSize: 36, bold: true, color: COLORS.white,
        align: 'center', valign: 'middle',
        fontFace: 'Arial'
    });

    if (notes) slide.addNotes(notes);
    return slide;
}

function createTheorySlide(pptx, slideData, $) {
    const slide = pptx.addSlide();
    const { title, slideNum, notes } = slideData;
    const content = extractStructuredContent($);
    const twoCol = hasTwoColumns($);

    const barH = 0.55;
    const barColor = COLORS.theoryBar;

    // Title bar
    slide.addShape(pptx.shapes.RECTANGLE, {
        x: 0, y: 0, w: SLIDE_W, h: barH,
        fill: { color: barColor }
    });

    // Title text
    slide.addText(title, {
        x: 0.25, y: 0.08, w: SLIDE_W - 0.5, h: barH - 0.16,
        fontSize: 20, bold: true, color: COLORS.white,
        valign: 'middle', fontFace: 'Arial'
    });

    // Content area dimensions
    const contentY = barH + 0.15;
    const contentH = SLIDE_H - barH - 0.4;

    if (twoCol) {
        // Two-column layout: main (60%) + sidebar (40%)
        const mainW = 5.8;
        const sideW = 3.8;
        const mainX = 0.2;
        const sideX = mainX + mainW + 0.2;

        let y = contentY;

        // Command box (if present)
        if (content.cmdBox) {
            slide.addShape(pptx.shapes.RECTANGLE, {
                x: mainX, y: y, w: mainW, h: 0.7,
                fill: { color: COLORS.cmdBoxBg }
            });
            slide.addText(content.cmdBox.label || 'Command:', {
                x: mainX + 0.1, y: y + 0.05, w: mainW - 0.2, h: 0.15,
                fontSize: 8, color: COLORS.darkGray, fontFace: 'Arial'
            });
            slide.addText(content.cmdBox.main, {
                x: mainX + 0.1, y: y + 0.2, w: mainW - 0.2, h: 0.3,
                fontSize: 18, bold: true, color: COLORS.cmdGreen, fontFace: 'Courier New'
            });
            if (content.cmdBox.alias) {
                slide.addText(content.cmdBox.alias, {
                    x: mainX + 0.1, y: y + 0.5, w: mainW - 0.2, h: 0.15,
                    fontSize: 10, color: COLORS.orange, fontFace: 'Arial'
                });
            }
            y += 0.8;
        }

        // Main headings
        content.headings.forEach((h, i) => {
            if (i === 0) {
                slide.addText(h, {
                    x: mainX, y: y, w: mainW, h: 0.3,
                    fontSize: 13, bold: true, color: barColor, fontFace: 'Arial'
                });
                y += 0.35;
            }
        });

        // Steps box
        if (content.steps.length > 0) {
            const stepsH = Math.min(content.steps.length * 0.28 + 0.15, 1.8);
            slide.addShape(pptx.shapes.RECTANGLE, {
                x: mainX, y: y, w: mainW, h: stepsH,
                fill: { color: COLORS.lightGray }
            });
            let stepY = y + 0.1;
            content.steps.forEach(step => {
                // Step number circle
                slide.addShape(pptx.shapes.OVAL, {
                    x: mainX + 0.1, y: stepY, w: 0.2, h: 0.2,
                    fill: { color: COLORS.blue }
                });
                slide.addText(step.num, {
                    x: mainX + 0.1, y: stepY, w: 0.2, h: 0.2,
                    fontSize: 8, color: COLORS.white, align: 'center', valign: 'middle'
                });
                slide.addText(step.text, {
                    x: mainX + 0.35, y: stepY, w: mainW - 0.45, h: 0.22,
                    fontSize: 9, color: COLORS.bodyText, fontFace: 'Arial', valign: 'middle'
                });
                stepY += 0.26;
            });
            y += stepsH + 0.1;
        }

        // Additional paragraphs
        content.paragraphs.forEach(p => {
            if (y < SLIDE_H - 0.5) {
                slide.addText(p, {
                    x: mainX, y: y, w: mainW, h: 0.3,
                    fontSize: 9, color: COLORS.darkGray, fontFace: 'Arial'
                });
                y += 0.32;
            }
        });

        // Sidebar
        let sideY = contentY;

        // Tips box
        if (content.tipsBox) {
            const tipsH = Math.min(content.tipsBox.items.length * 0.35 + 0.35, 1.5);
            slide.addShape(pptx.shapes.RECTANGLE, {
                x: sideX, y: sideY, w: sideW, h: tipsH,
                fill: { color: COLORS.lightGray }
            });
            slide.addText(content.tipsBox.title || 'Tips:', {
                x: sideX + 0.1, y: sideY + 0.08, w: sideW - 0.2, h: 0.22,
                fontSize: 11, bold: true, color: COLORS.projectBar, fontFace: 'Arial'
            });
            let tipY = sideY + 0.32;
            content.tipsBox.items.forEach(item => {
                slide.addText(item, {
                    x: sideX + 0.1, y: tipY, w: sideW - 0.2, h: 0.3,
                    fontSize: 8, color: COLORS.bodyText, fontFace: 'Arial'
                });
                tipY += 0.32;
            });
            sideY += tipsH + 0.1;
        }

        // Example boxes
        content.exampleBoxes.forEach(box => {
            if (sideY < SLIDE_H - 0.6) {
                const boxH = 0.9;
                const bgColor = box.isOrange ? COLORS.orangeBg : COLORS.greenBg;
                const titleColor = box.isOrange ? COLORS.darkOrange : COLORS.darkGreen;
                const textColor = box.isOrange ? COLORS.brownOrange : COLORS.darkGreen;

                slide.addShape(pptx.shapes.RECTANGLE, {
                    x: sideX, y: sideY, w: sideW, h: boxH,
                    fill: { color: bgColor }
                });
                slide.addText(box.title, {
                    x: sideX + 0.1, y: sideY + 0.08, w: sideW - 0.2, h: 0.22,
                    fontSize: 10, bold: true, color: titleColor, fontFace: 'Arial'
                });
                slide.addText(box.text, {
                    x: sideX + 0.1, y: sideY + 0.32, w: sideW - 0.2, h: boxH - 0.4,
                    fontSize: 8, color: textColor, fontFace: 'Arial'
                });
                sideY += boxH + 0.1;
            }
        });

    } else {
        // Single column layout
        let y = contentY;

        content.headings.forEach(h => {
            slide.addText(h, {
                x: 0.3, y: y, w: SLIDE_W - 0.6, h: 0.35,
                fontSize: 14, bold: true, color: barColor, fontFace: 'Arial'
            });
            y += 0.4;
        });

        content.bullets.forEach(b => {
            if (y < SLIDE_H - 0.4) {
                slide.addText(b, {
                    x: 0.5, y: y, w: SLIDE_W - 1, h: 0.28,
                    fontSize: 10, color: COLORS.bodyText, fontFace: 'Arial',
                    bullet: { type: 'bullet' }
                });
                y += 0.3;
            }
        });

        content.paragraphs.forEach(p => {
            if (y < SLIDE_H - 0.4) {
                slide.addText(p, {
                    x: 0.3, y: y, w: SLIDE_W - 0.6, h: 0.3,
                    fontSize: 10, color: COLORS.bodyText, fontFace: 'Arial'
                });
                y += 0.35;
            }
        });
    }

    // Slide number (bottom right)
    if (slideNum) {
        slide.addText(slideNum, {
            x: SLIDE_W - 1, y: SLIDE_H - 0.25, w: 0.8, h: 0.2,
            fontSize: 8, color: COLORS.darkGray, align: 'right', fontFace: 'Arial'
        });
    }

    if (notes) slide.addNotes(notes);
    return slide;
}

function createWorkshopSlide(pptx, slideData, $) {
    const slide = pptx.addSlide();
    const { title, slideNum, notes } = slideData;
    const content = extractStructuredContent($);

    const barH = 0.55;
    const barColor = COLORS.workshopBar;

    // Title bar (green)
    slide.addShape(pptx.shapes.RECTANGLE, {
        x: 0, y: 0, w: SLIDE_W, h: barH,
        fill: { color: barColor }
    });

    // Title text
    slide.addText(title, {
        x: 0.25, y: 0.08, w: SLIDE_W - 2, h: barH - 0.16,
        fontSize: 20, bold: true, color: COLORS.white,
        valign: 'middle', fontFace: 'Arial'
    });

    // Workshop badge
    if (hasWorkshopBadge($)) {
        slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
            x: SLIDE_W - 1.3, y: 0.12, w: 1.1, h: 0.3,
            fill: { color: COLORS.orange },
            rectRadius: 0.1
        });
        slide.addText('WORKSHOP', {
            x: SLIDE_W - 1.3, y: 0.12, w: 1.1, h: 0.3,
            fontSize: 9, bold: true, color: COLORS.white,
            align: 'center', valign: 'middle', fontFace: 'Arial'
        });
    }

    // Content area - Two columns: exercises (55%) + visual (45%)
    const contentY = barH + 0.12;
    const exW = 5.5;
    const visW = 4.0;
    const exX = 0.2;
    const visX = exX + exW + 0.1;

    let y = contentY;

    // Exercises heading
    if (content.headings.length > 0) {
        slide.addText(content.headings[0], {
            x: exX, y: y, w: exW, h: 0.28,
            fontSize: 13, bold: true, color: barColor, fontFace: 'Arial'
        });
        y += 0.32;
    }

    // Exercise cards
    content.exercises.forEach((ex, i) => {
        if (y < SLIDE_H - 0.5) {
            const cardH = 0.65;
            // Card background
            slide.addShape(pptx.shapes.RECTANGLE, {
                x: exX, y: y, w: exW, h: cardH,
                fill: { color: COLORS.lightGray }
            });
            // Left border accent
            slide.addShape(pptx.shapes.RECTANGLE, {
                x: exX, y: y, w: 0.04, h: cardH,
                fill: { color: COLORS.blue }
            });
            // Exercise title
            slide.addText(ex.title, {
                x: exX + 0.12, y: y + 0.06, w: exW - 0.2, h: 0.2,
                fontSize: 10, bold: true, color: COLORS.theoryBar, fontFace: 'Arial'
            });
            // Exercise steps
            slide.addText(ex.steps, {
                x: exX + 0.12, y: y + 0.28, w: exW - 0.2, h: cardH - 0.35,
                fontSize: 9, color: COLORS.bodyText, fontFace: 'Arial'
            });
            y += cardH + 0.08;
        }
    });

    // Visual/Preview side
    let visY = contentY;

    // Shape previews
    content.shapePreview.forEach((caption, i) => {
        if (visY < SLIDE_H - 0.8 && i < 2) {
            const previewH = 1.0;
            // Preview box background
            slide.addShape(pptx.shapes.RECTANGLE, {
                x: visX, y: visY, w: visW, h: previewH,
                fill: { color: COLORS.lightGray }
            });
            // White inner box (where shape would be)
            slide.addShape(pptx.shapes.RECTANGLE, {
                x: visX + 0.1, y: visY + 0.25, w: visW - 0.2, h: 0.5,
                fill: { color: COLORS.white },
                line: { color: COLORS.blue, width: 1.5 }
            });
            // Caption
            slide.addText(caption, {
                x: visX, y: visY + previewH - 0.2, w: visW, h: 0.18,
                fontSize: 8, color: COLORS.darkGray, align: 'center', fontFace: 'Arial'
            });
            visY += previewH + 0.1;
        }
    });

    // Challenge box
    if (content.challengeBox && visY < SLIDE_H - 0.5) {
        const chalH = 0.7;
        slide.addShape(pptx.shapes.RECTANGLE, {
            x: visX, y: visY, w: visW, h: chalH,
            fill: { color: COLORS.yellowBg }
        });
        slide.addText(content.challengeBox.title, {
            x: visX + 0.1, y: visY + 0.08, w: visW - 0.2, h: 0.2,
            fontSize: 10, bold: true, color: COLORS.darkOrange, fontFace: 'Arial'
        });
        slide.addText(content.challengeBox.text, {
            x: visX + 0.1, y: visY + 0.32, w: visW - 0.2, h: chalH - 0.4,
            fontSize: 8, color: '856404', fontFace: 'Arial'
        });
    }

    // Slide number (NO time badge per user request)
    if (slideNum) {
        slide.addText(slideNum, {
            x: SLIDE_W - 1, y: SLIDE_H - 0.25, w: 0.8, h: 0.2,
            fontSize: 8, color: COLORS.darkGray, align: 'right', fontFace: 'Arial'
        });
    }

    if (notes) slide.addNotes(notes);
    return slide;
}

function createProjectSlide(pptx, slideData, $) {
    const slide = pptx.addSlide();
    const { title, slideNum, notes } = slideData;
    const content = extractStructuredContent($);

    const barH = 0.55;
    const barColor = COLORS.projectBar;

    // Title bar (orange)
    slide.addShape(pptx.shapes.RECTANGLE, {
        x: 0, y: 0, w: SLIDE_W, h: barH,
        fill: { color: barColor }
    });

    // Title text
    slide.addText(title, {
        x: 0.25, y: 0.08, w: SLIDE_W - 2, h: barH - 0.16,
        fontSize: 20, bold: true, color: COLORS.white,
        valign: 'middle', fontFace: 'Arial'
    });

    // Project badge
    if (hasProjectBadge($)) {
        slide.addShape(pptx.shapes.ROUNDED_RECTANGLE, {
            x: SLIDE_W - 1.3, y: 0.12, w: 1.1, h: 0.3,
            fill: { color: COLORS.red },
            rectRadius: 0.1
        });
        slide.addText('PROJECT', {
            x: SLIDE_W - 1.3, y: 0.12, w: 1.1, h: 0.3,
            fontSize: 9, bold: true, color: COLORS.white,
            align: 'center', valign: 'middle', fontFace: 'Arial'
        });
    }

    // Content
    let y = barH + 0.2;

    content.headings.forEach(h => {
        slide.addText(h, {
            x: 0.3, y: y, w: SLIDE_W - 0.6, h: 0.32,
            fontSize: 13, bold: true, color: barColor, fontFace: 'Arial'
        });
        y += 0.38;
    });

    content.bullets.forEach(b => {
        if (y < SLIDE_H - 0.4) {
            slide.addText(b, {
                x: 0.5, y: y, w: SLIDE_W - 1, h: 0.26,
                fontSize: 10, color: COLORS.bodyText, fontFace: 'Arial',
                bullet: { type: 'bullet' }
            });
            y += 0.3;
        }
    });

    content.paragraphs.forEach(p => {
        if (y < SLIDE_H - 0.4) {
            slide.addText(p, {
                x: 0.3, y: y, w: SLIDE_W - 0.6, h: 0.28,
                fontSize: 10, color: COLORS.bodyText, fontFace: 'Arial'
            });
            y += 0.32;
        }
    });

    // Slide number
    if (slideNum) {
        slide.addText(slideNum, {
            x: SLIDE_W - 1, y: SLIDE_H - 0.25, w: 0.8, h: 0.2,
            fontSize: 8, color: COLORS.darkGray, align: 'right', fontFace: 'Arial'
        });
    }

    if (notes) slide.addNotes(notes);
    return slide;
}

async function createPresentation() {
    const slidesDir = __dirname;
    const outputFile = path.join(slidesDir, 'Training_AutoCAD_Day1_Improved.pptx');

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
            slideNum: extractSlideNumber($),
            notes: extractPresenterNotes($)
        };

        // Create slide based on type
        switch (slideData.slideType) {
            case 'section':
                createSectionSlide(pptx, slideData);
                break;
            case 'workshop':
                createWorkshopSlide(pptx, slideData, $);
                break;
            case 'project':
                createProjectSlide(pptx, slideData, $);
                break;
            default:
                createTheorySlide(pptx, slideData, $);
        }
    }

    // Save presentation
    await pptx.writeFile({ fileName: outputFile });
    console.log(`\nPresentation saved: ${outputFile}`);
    console.log(`Total slides: ${files.length}`);
    console.log('Features:');
    console.log('- Editable text and shapes');
    console.log('- Two-column layouts matching HTML');
    console.log('- Styled boxes (cmd-box, exercise cards, tips, examples)');
    console.log('- No time badge pills');
    console.log('- Full presenter notes on all slides');
}

createPresentation().catch(console.error);
