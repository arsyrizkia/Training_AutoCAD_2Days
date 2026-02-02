#!/usr/bin/env python3
"""Create professional syllabus PDF for AutoCAD Workshop"""

from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.colors import HexColor, black, white
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_JUSTIFY

# Colors
PRIMARY_COLOR = HexColor("#1a5276")  # Dark blue
SECONDARY_COLOR = HexColor("#2980b9")  # Light blue
ACCENT_COLOR = HexColor("#e74c3c")  # Red accent

def create_styles():
    """Create custom paragraph styles"""
    styles = getSampleStyleSheet()

    styles.add(ParagraphStyle(
        'CoverTitle',
        parent=styles['Title'],
        fontSize=28,
        leading=34,
        textColor=PRIMARY_COLOR,
        alignment=TA_CENTER,
        spaceAfter=20,
        fontName='Helvetica-Bold'
    ))

    styles.add(ParagraphStyle(
        'CoverSubtitle',
        parent=styles['Normal'],
        fontSize=16,
        leading=20,
        textColor=SECONDARY_COLOR,
        alignment=TA_CENTER,
        spaceAfter=12,
        fontName='Helvetica'
    ))

    styles.add(ParagraphStyle(
        'SectionHeader',
        parent=styles['Heading1'],
        fontSize=14,
        leading=18,
        textColor=PRIMARY_COLOR,
        spaceBefore=20,
        spaceAfter=10,
        fontName='Helvetica-Bold'
    ))

    styles.add(ParagraphStyle(
        'SubSection',
        parent=styles['Heading2'],
        fontSize=12,
        leading=15,
        textColor=SECONDARY_COLOR,
        spaceBefore=12,
        spaceAfter=6,
        fontName='Helvetica-Bold'
    ))

    styles.add(ParagraphStyle(
        'CustomBody',
        parent=styles['Normal'],
        fontSize=10,
        leading=14,
        textColor=black,
        alignment=TA_JUSTIFY,
        spaceAfter=6,
        fontName='Helvetica'
    ))

    styles.add(ParagraphStyle(
        'BulletText',
        parent=styles['Normal'],
        fontSize=10,
        leading=14,
        textColor=black,
        leftIndent=20,
        spaceAfter=4,
        fontName='Helvetica'
    ))

    return styles

def create_syllabus():
    """Create the complete syllabus PDF"""

    output_path = "/Users/arsyrizkia/Documents/GitHub/DataBIBNSP/Training_AutoCAD_2Days/Silabus_Workshop_AutoCAD.pdf"

    doc = SimpleDocTemplate(
        output_path,
        pagesize=A4,
        rightMargin=2*cm,
        leftMargin=2*cm,
        topMargin=2*cm,
        bottomMargin=2*cm
    )

    styles = create_styles()
    story = []

    # ===== COVER PAGE =====
    story.append(Spacer(1, 3*cm))
    story.append(Paragraph("SILABUS WORKSHOP", styles['CoverTitle']))
    story.append(Spacer(1, 0.5*cm))
    story.append(Paragraph("AutoCAD Dasar", styles['CoverTitle']))
    story.append(Spacer(1, 0.3*cm))
    story.append(Paragraph("2 Hari Pelatihan Intensif", styles['CoverSubtitle']))
    story.append(Spacer(1, 1.5*cm))

    # Decorative line
    line_data = [['─' * 50]]
    line_table = Table(line_data, colWidths=[14*cm])
    line_table.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('TEXTCOLOR', (0, 0), (-1, -1), SECONDARY_COLOR),
        ('FONTSIZE', (0, 0), (-1, -1), 8),
    ]))
    story.append(line_table)
    story.append(Spacer(1, 1.5*cm))

    story.append(Paragraph("Tingkat: Pemula (Beginner)", styles['CoverSubtitle']))
    story.append(Paragraph("Durasi: 12 Jam (2 x 6 Jam)", styles['CoverSubtitle']))
    story.append(Spacer(1, 3*cm))

    # Info box
    info_data = [
        ['Workshop AutoCAD untuk berbagai bidang:'],
        ['Arsitektur • Desain Interior • Teknik Mesin • Sipil']
    ]
    info_table = Table(info_data, colWidths=[14*cm])
    info_table.setStyle(TableStyle([
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (0, 0), 'Helvetica-Bold'),
        ('FONTNAME', (0, 1), (0, 1), 'Helvetica'),
        ('FONTSIZE', (0, 0), (-1, -1), 11),
        ('TEXTCOLOR', (0, 0), (-1, -1), PRIMARY_COLOR),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
    ]))
    story.append(info_table)

    story.append(PageBreak())

    # ===== PAGE 2: DESKRIPSI & TUJUAN =====
    story.append(Paragraph("1. DESKRIPSI WORKSHOP", styles['SectionHeader']))

    deskripsi = """
    Workshop intensif AutoCAD selama 2 hari yang dirancang khusus untuk pemula.
    Pelatihan ini akan membekali peserta dengan kemampuan dasar mengoperasikan
    AutoCAD untuk keperluan gambar teknik di berbagai bidang seperti arsitektur,
    desain interior, teknik mesin, dan teknik sipil. Dengan pendekatan 40% teori
    dan 60% praktek langsung, peserta akan mendapatkan pengalaman hands-on yang
    komprehensif.
    """
    story.append(Paragraph(deskripsi.strip(), styles['CustomBody']))
    story.append(Spacer(1, 0.5*cm))

    story.append(Paragraph("2. TUJUAN PEMBELAJARAN", styles['SectionHeader']))
    story.append(Paragraph("Setelah mengikuti workshop ini, peserta mampu:", styles['CustomBody']))

    tujuan = [
        "1. Memahami interface dan navigasi dasar AutoCAD",
        "2. Menggunakan perintah draw (menggambar) dengan berbagai metode input koordinat",
        "3. Menggunakan perintah modify (modifikasi) untuk mengedit objek",
        "4. Mengelola layer untuk mengorganisir gambar teknik",
        "5. Membuat dimensi (ukuran) dan anotasi sesuai standar",
        "6. Membuat gambar teknik sederhana yang lengkap dan terorganisir"
    ]

    for item in tujuan:
        story.append(Paragraph(f"• {item}", styles['BulletText']))

    story.append(Spacer(1, 0.5*cm))

    story.append(Paragraph("3. PRASYARAT PESERTA", styles['SectionHeader']))

    prasyarat = [
        "Familiar dengan pengoperasian komputer Windows/Mac",
        "Memiliki laptop dengan AutoCAD terinstal (versi 2018 atau lebih baru)",
        "Tidak diperlukan pengalaman CAD sebelumnya",
        "Membawa mouse eksternal (disarankan)"
    ]

    for item in prasyarat:
        story.append(Paragraph(f"• {item}", styles['BulletText']))

    story.append(PageBreak())

    # ===== PAGE 3: JADWAL HARI 1 =====
    story.append(Paragraph("4. JADWAL PELATIHAN", styles['SectionHeader']))
    story.append(Paragraph("HARI 1 - Pengenalan AutoCAD & Perintah Dasar", styles['SubSection']))

    schedule_day1 = [
        ['Waktu', 'Materi', 'Keterangan'],
        ['08:00 - 08:30', 'Pembukaan & Perkenalan', 'Registrasi, perkenalan trainer dan peserta'],
        ['08:30 - 09:30', 'Pengenalan CAD & Interface', 'Apa itu CAD, sejarah, interface AutoCAD\n(Ribbon, Command Line, Drawing Area)'],
        ['09:30 - 09:45', 'Coffee Break', ''],
        ['09:45 - 11:00', 'Perintah Draw Dasar', 'LINE, CIRCLE, ARC, RECTANGLE, POLYGON\nPraktek menggambar bentuk dasar'],
        ['11:00 - 12:00', 'Sistem Koordinat', 'Koordinat Absolut, Relatif, Polar\nPengaturan Units dan Grid'],
        ['12:00 - 13:00', 'Istirahat Makan Siang', ''],
        ['13:00 - 14:00', 'Perintah Modify', 'MOVE, COPY, ROTATE, MIRROR\nTRIM, EXTEND, OFFSET, FILLET'],
        ['14:00 - 15:00', 'Latihan Praktek Hari 1', 'Mini Project: Menggambar\ndenah ruangan sederhana']
    ]

    day1_table = Table(schedule_day1, colWidths=[3*cm, 4.5*cm, 7*cm])
    day1_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), PRIMARY_COLOR),
        ('TEXTCOLOR', (0, 0), (-1, 0), white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('ALIGN', (0, 0), (0, -1), 'CENTER'),
        ('ALIGN', (1, 0), (-1, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, SECONDARY_COLOR),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [white, HexColor("#ecf0f1")]),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('LEFTPADDING', (0, 0), (-1, -1), 6),
    ]))
    story.append(day1_table)

    story.append(Spacer(1, 1*cm))

    # ===== JADWAL HARI 2 =====
    story.append(Paragraph("HARI 2 - Layer, Dimensi, dan Final Project", styles['SubSection']))

    schedule_day2 = [
        ['Waktu', 'Materi', 'Keterangan'],
        ['08:00 - 08:30', 'Review Hari 1', 'Tanya jawab, review materi hari pertama'],
        ['08:30 - 09:30', 'Layer Management', 'Membuat layer, properti layer\n(Color, Linetype, Lineweight)'],
        ['09:30 - 09:45', 'Coffee Break', ''],
        ['09:45 - 11:00', 'Dimensioning & Annotation', 'DIMLINEAR, DIMRADIUS, DIMANGULAR\nDimension Styles, Text & Leader'],
        ['11:00 - 12:00', 'Hatch & Patterns', 'Menambahkan arsiran/pattern\nuntuk material dan area'],
        ['12:00 - 13:00', 'Istirahat Makan Siang', ''],
        ['13:00 - 13:45', 'Blocks & Templates', 'Membuat dan menyisipkan Block\nPengenalan template standar'],
        ['13:45 - 14:30', 'Final Project', 'Membuat gambar teknik lengkap\ndengan layer, dimensi, dan anotasi'],
        ['14:30 - 15:00', 'Print/Plot & Penutupan', 'Layout, Viewport, Plot settings\nPembagian sertifikat']
    ]

    day2_table = Table(schedule_day2, colWidths=[3*cm, 4.5*cm, 7*cm])
    day2_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), PRIMARY_COLOR),
        ('TEXTCOLOR', (0, 0), (-1, 0), white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('ALIGN', (0, 0), (0, -1), 'CENTER'),
        ('ALIGN', (1, 0), (-1, -1), 'LEFT'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, SECONDARY_COLOR),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [white, HexColor("#ecf0f1")]),
        ('TOPPADDING', (0, 0), (-1, -1), 6),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
        ('LEFTPADDING', (0, 0), (-1, -1), 6),
    ]))
    story.append(day2_table)

    story.append(PageBreak())

    # ===== PAGE 4: METODE & FASILITAS =====
    story.append(Paragraph("5. METODE PEMBELAJARAN", styles['SectionHeader']))

    # Method breakdown
    method_data = [
        ['Komponen', 'Persentase', 'Deskripsi'],
        ['Teori & Presentasi', '40%', 'Penjelasan konsep, demonstrasi langsung oleh trainer'],
        ['Praktek Hands-on', '60%', 'Latihan langsung di komputer masing-masing peserta'],
    ]

    method_table = Table(method_data, colWidths=[4*cm, 2.5*cm, 8*cm])
    method_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), SECONDARY_COLOR),
        ('TEXTCOLOR', (0, 0), (-1, 0), white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, -1), 10),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('ALIGN', (1, 0), (1, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, SECONDARY_COLOR),
        ('TOPPADDING', (0, 0), (-1, -1), 8),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 8),
        ('LEFTPADDING', (0, 0), (-1, -1), 8),
    ]))
    story.append(method_table)

    story.append(Spacer(1, 0.5*cm))

    story.append(Paragraph("Pendekatan Pembelajaran:", styles['SubSection']))
    pendekatan = [
        "Demonstrasi langsung: Trainer menunjukkan langkah-langkah di layar",
        "Praktek terbimbing: Peserta mengikuti langkah trainer secara real-time",
        "Latihan mandiri: Peserta mengerjakan tugas dengan pendampingan",
        "Diskusi & tanya jawab: Sesi interaktif untuk klarifikasi"
    ]
    for item in pendekatan:
        story.append(Paragraph(f"• {item}", styles['BulletText']))

    story.append(Spacer(1, 0.8*cm))

    story.append(Paragraph("6. FASILITAS PESERTA", styles['SectionHeader']))

    fasilitas = [
        "Modul pelatihan dalam format PDF",
        "File latihan dan template AutoCAD (.dwg)",
        "Cheat sheet perintah-perintah penting AutoCAD",
        "Coffee break dan makan siang",
        "Sertifikat kehadiran workshop",
        "Akses grup diskusi/support pasca-pelatihan"
    ]

    for item in fasilitas:
        story.append(Paragraph(f"✓ {item}", styles['BulletText']))

    story.append(Spacer(1, 0.8*cm))

    story.append(Paragraph("7. EVALUASI", styles['SectionHeader']))

    evaluasi = [
        "Kehadiran minimal 80% dari total jam pelatihan",
        "Menyelesaikan latihan praktek harian",
        "Menyelesaikan final project pada hari kedua",
        "Peserta yang memenuhi kriteria akan mendapat sertifikat"
    ]

    for item in evaluasi:
        story.append(Paragraph(f"• {item}", styles['BulletText']))

    story.append(Spacer(1, 1.5*cm))

    # Footer note
    footer_text = """
    <i>Silabus ini dapat disesuaikan berdasarkan kebutuhan peserta dan perkembangan selama pelatihan.</i>
    """
    story.append(Paragraph(footer_text.strip(), styles['CustomBody']))

    # Build PDF
    doc.build(story)
    print(f"PDF created successfully: {output_path}")

if __name__ == "__main__":
    create_syllabus()
