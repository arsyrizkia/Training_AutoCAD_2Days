const pptxgen = require('pptxgenjs');
const html2pptx = require('/Users/arsyrizkia/Documents/GitHub/DataBIBNSP/.claude/skills/pptx/scripts/html2pptx');
const fs = require('fs');
const path = require('path');

// Color scheme - Professional Blue
const COLORS = {
    primary: '1a5276',      // Dark blue
    secondary: '2980b9',    // Medium blue
    accent: '3498db',       // Light blue
    dark: '1c2833',         // Almost black
    light: 'ecf0f1',        // Light gray
    white: 'ffffff',
    orange: 'e67e22'        // Accent orange
};

const slidesDir = '/Users/arsyrizkia/Documents/GitHub/DataBIBNSP/Training_AutoCAD_2Days/slides_day1';

// Slide content definitions
const slides = [
    // 1. Title Slide
    {
        name: 'slide01_title',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.header { background: #${COLORS.primary}; height: 280pt; display: flex; flex-direction: column; justify-content: center; align-items: center; }
.footer { background: #${COLORS.white}; height: 125pt; display: flex; justify-content: center; align-items: center; }
h1 { color: #${COLORS.white}; font-size: 42pt; margin: 0; text-align: center; }
h2 { color: #${COLORS.accent}; font-size: 24pt; margin: 15pt 0 0 0; text-align: center; }
p { color: #${COLORS.dark}; font-size: 16pt; margin: 0; }
</style></head><body>
<div class="header">
    <h1>PENGENALAN AutoCAD</h1>
    <h2>Workshop Hari 1</h2>
</div>
<div class="footer">
    <p>Pelatihan Dasar AutoCAD - 2 Hari</p>
</div>
</body></html>`
    },
    // 2. Agenda
    {
        name: 'slide02_agenda',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 25pt 40pt; }
ul { margin: 0; padding-left: 25pt; }
li { color: #${COLORS.dark}; font-size: 16pt; margin-bottom: 12pt; line-height: 1.4; }
</style></head><body>
<div class="title-bar"><h1>Agenda Hari Ini</h1></div>
<div class="content">
<ul>
    <li>Pengenalan CAD dan Sejarah AutoCAD</li>
    <li>Mengenal Interface AutoCAD</li>
    <li>Pengaturan Awal (Units, Grid, Snap)</li>
    <li>Navigasi Drawing (Zoom, Pan)</li>
    <li>Perintah Draw Dasar</li>
    <li>Sistem Koordinat (Absolut, Relatif, Polar)</li>
    <li>Perintah Modify</li>
    <li>Latihan Praktek</li>
</ul>
</div>
</body></html>`
    },
    // 3. Apa itu CAD?
    {
        name: 'slide03_what_is_cad',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 25pt 40pt; display: flex; gap: 30pt; }
.left { flex: 1; }
.right { flex: 1; background: #${COLORS.light}; border-radius: 8pt; padding: 20pt; }
h2 { color: #${COLORS.primary}; font-size: 20pt; margin: 0 0 15pt 0; }
p { color: #${COLORS.dark}; font-size: 14pt; margin: 0 0 12pt 0; line-height: 1.5; }
ul { margin: 0; padding-left: 20pt; }
li { color: #${COLORS.dark}; font-size: 13pt; margin-bottom: 8pt; }
</style></head><body>
<div class="title-bar"><h1>Apa itu CAD?</h1></div>
<div class="content">
<div class="left">
    <h2>Computer-Aided Design</h2>
    <p>CAD adalah teknologi penggunaan komputer untuk membuat, memodifikasi, menganalisis, dan mengoptimalkan desain.</p>
    <p>Menggantikan metode gambar manual dengan presisi dan efisiensi tinggi.</p>
</div>
<div class="right">
    <h2>Sejarah Singkat</h2>
    <ul>
        <li>1960-an: Konsep CAD pertama</li>
        <li>1982: AutoCAD diluncurkan</li>
        <li>1990-an: CAD 3D berkembang</li>
        <li>2000-an: Cloud & Mobile CAD</li>
        <li>Sekarang: AI-assisted Design</li>
    </ul>
</div>
</div>
</body></html>`
    },
    // 4. Mengapa AutoCAD?
    {
        name: 'slide04_why_autocad',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; flex-wrap: wrap; gap: 15pt; justify-content: center; }
.box { background: #${COLORS.light}; border-left: 4pt solid #${COLORS.secondary}; padding: 15pt; width: 200pt; }
h3 { color: #${COLORS.primary}; font-size: 14pt; margin: 0 0 8pt 0; }
p { color: #${COLORS.dark}; font-size: 11pt; margin: 0; line-height: 1.4; }
</style></head><body>
<div class="title-bar"><h1>Mengapa Memilih AutoCAD?</h1></div>
<div class="content">
<div class="box"><h3>Standar Industri</h3><p>Digunakan di seluruh dunia sebagai software CAD terpopuler</p></div>
<div class="box"><h3>Presisi Tinggi</h3><p>Akurasi hingga 16 digit desimal untuk gambar teknik</p></div>
<div class="box"><h3>Multi-Disiplin</h3><p>Arsitektur, Mesin, Sipil, Interior, dan lainnya</p></div>
<div class="box"><h3>Format Universal</h3><p>File .DWG dapat dibuka di berbagai software CAD</p></div>
<div class="box"><h3>Produktivitas</h3><p>Fitur otomatis dan shortcut untuk kerja lebih cepat</p></div>
<div class="box"><h3>Mudah Dipelajari</h3><p>Interface intuitif dengan banyak sumber belajar</p></div>
</div>
</body></html>`
    },
    // 5. Interface AutoCAD - Overview
    {
        name: 'slide05_interface_overview',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; }
h2 { color: #${COLORS.primary}; font-size: 18pt; margin: 0 0 15pt 0; }
.grid { display: flex; flex-wrap: wrap; gap: 12pt; }
.item { background: #${COLORS.light}; padding: 12pt 15pt; border-radius: 6pt; width: 310pt; }
h3 { color: #${COLORS.secondary}; font-size: 14pt; margin: 0 0 5pt 0; }
p { color: #${COLORS.dark}; font-size: 11pt; margin: 0; }
</style></head><body>
<div class="title-bar"><h1>Mengenal Interface AutoCAD</h1></div>
<div class="content">
<h2>Komponen Utama Interface</h2>
<div class="grid">
<div class="item"><h3>1. Ribbon Menu</h3><p>Menu utama berisi tab dan panel perintah</p></div>
<div class="item"><h3>2. Quick Access Toolbar</h3><p>Akses cepat ke perintah yang sering digunakan</p></div>
<div class="item"><h3>3. Drawing Area</h3><p>Area kerja utama untuk menggambar</p></div>
<div class="item"><h3>4. Command Line</h3><p>Input perintah dengan keyboard</p></div>
<div class="item"><h3>5. Status Bar</h3><p>Pengaturan cepat (Grid, Snap, Ortho)</p></div>
<div class="item"><h3>6. Navigation Bar</h3><p>Tools navigasi (Zoom, Pan, Orbit)</p></div>
</div>
</div>
</body></html>`
    },
    // 6. Ribbon Menu Detail
    {
        name: 'slide06_ribbon',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; }
h2 { color: #${COLORS.primary}; font-size: 16pt; margin: 0 0 15pt 0; }
.tabs { display: flex; gap: 8pt; margin-bottom: 20pt; }
.tab { background: #${COLORS.secondary}; color: #${COLORS.white}; padding: 8pt 12pt; border-radius: 4pt; font-size: 11pt; }
ul { margin: 0; padding-left: 20pt; }
li { color: #${COLORS.dark}; font-size: 13pt; margin-bottom: 10pt; line-height: 1.4; }
</style></head><body>
<div class="title-bar"><h1>Ribbon Menu</h1></div>
<div class="content">
<h2>Tab Utama pada Ribbon:</h2>
<div class="tabs">
<p class="tab">Home</p><p class="tab">Insert</p><p class="tab">Annotate</p><p class="tab">View</p><p class="tab">Manage</p>
</div>
<ul>
    <li><b>Home Tab:</b> Perintah Draw, Modify, Layers, Properties</li>
    <li><b>Insert Tab:</b> Block, Reference, Import file</li>
    <li><b>Annotate Tab:</b> Dimension, Text, Leaders</li>
    <li><b>View Tab:</b> Pengaturan tampilan, Viewport</li>
    <li><b>Manage Tab:</b> Settings, Customization</li>
</ul>
</div>
</body></html>`
    },
    // 7. Command Line
    {
        name: 'slide07_command_line',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 25pt; }
.left { flex: 1; }
.right { flex: 1; }
h2 { color: #${COLORS.primary}; font-size: 16pt; margin: 0 0 12pt 0; }
p { color: #${COLORS.dark}; font-size: 13pt; margin: 0 0 10pt 0; line-height: 1.4; }
.cmd-box { background: #${COLORS.dark}; padding: 15pt; border-radius: 4pt; margin-top: 10pt; }
.cmd { color: #${COLORS.white}; font-family: Courier New, monospace; font-size: 12pt; margin: 0; }
ul { margin: 0; padding-left: 18pt; }
li { color: #${COLORS.dark}; font-size: 12pt; margin-bottom: 8pt; }
</style></head><body>
<div class="title-bar"><h1>Command Line</h1></div>
<div class="content">
<div class="left">
    <h2>Mengapa Command Line Penting?</h2>
    <p>Command Line adalah cara tercepat untuk mengeksekusi perintah di AutoCAD.</p>
    <p>Ketik nama perintah dan tekan ENTER.</p>
    <div class="cmd-box">
        <p class="cmd">Command: LINE</p>
        <p class="cmd">Specify first point:</p>
    </div>
</div>
<div class="right">
    <h2>Tips Penggunaan:</h2>
    <ul>
        <li>Tekan F2 untuk history command</li>
        <li>Gunakan TAB untuk autocomplete</li>
        <li>ESC untuk membatalkan perintah</li>
        <li>ENTER untuk mengulang perintah terakhir</li>
        <li>Spasi = Enter</li>
    </ul>
</div>
</div>
</body></html>`
    },
    // 8. Pengaturan Awal
    {
        name: 'slide08_settings',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; }
h2 { color: #${COLORS.primary}; font-size: 16pt; margin: 0 0 12pt 0; }
.grid { display: flex; gap: 20pt; }
.box { flex: 1; background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; }
h3 { color: #${COLORS.secondary}; font-size: 14pt; margin: 0 0 8pt 0; }
p { color: #${COLORS.dark}; font-size: 11pt; margin: 0 0 6pt 0; line-height: 1.4; }
.cmd { background: #${COLORS.dark}; color: #${COLORS.white}; padding: 3pt 6pt; border-radius: 3pt; font-family: Courier New; font-size: 10pt; }
</style></head><body>
<div class="title-bar"><h1>Pengaturan Awal</h1></div>
<div class="content">
<h2>Sebelum Mulai Menggambar</h2>
<div class="grid">
<div class="box">
    <h3>Units (Satuan)</h3>
    <p>Perintah: <span class="cmd">UNITS</span></p>
    <p>Pilih satuan: Millimeters, Centimeters, Meters, Inches, dll.</p>
    <p>Precision: Tentukan jumlah desimal</p>
</div>
<div class="box">
    <h3>Grid</h3>
    <p>Tekan <span class="cmd">F7</span> on/off</p>
    <p>Tampilan kotak-kotak pembantu untuk orientasi gambar</p>
</div>
<div class="box">
    <h3>Snap</h3>
    <p>Tekan <span class="cmd">F9</span> on/off</p>
    <p>Kursor melompat ke titik grid terdekat</p>
</div>
</div>
</div>
</body></html>`
    },
    // 9. Navigasi
    {
        name: 'slide09_navigation',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; }
.grid { display: flex; gap: 15pt; flex-wrap: wrap; }
.item { background: #${COLORS.light}; padding: 12pt 15pt; border-radius: 6pt; width: 200pt; }
h3 { color: #${COLORS.secondary}; font-size: 13pt; margin: 0 0 6pt 0; }
p { color: #${COLORS.dark}; font-size: 11pt; margin: 0; line-height: 1.4; }
.key { background: #${COLORS.secondary}; color: #${COLORS.white}; padding: 2pt 6pt; border-radius: 3pt; font-size: 10pt; }
</style></head><body>
<div class="title-bar"><h1>Navigasi Drawing</h1></div>
<div class="content">
<div class="grid">
<div class="item"><h3>Zoom In/Out</h3><p>Scroll mouse ke atas/bawah atau ketik <span class="key">ZOOM</span></p></div>
<div class="item"><h3>Zoom Extents</h3><p>Double-click scroll atau <span class="key">Z</span> + <span class="key">E</span></p></div>
<div class="item"><h3>Zoom Window</h3><p><span class="key">Z</span> + <span class="key">W</span> lalu pilih area</p></div>
<div class="item"><h3>Pan</h3><p>Tekan scroll + geser mouse atau <span class="key">PAN</span></p></div>
<div class="item"><h3>Zoom Previous</h3><p><span class="key">Z</span> + <span class="key">P</span> kembali ke view sebelumnya</p></div>
<div class="item"><h3>Zoom All</h3><p><span class="key">Z</span> + <span class="key">A</span> lihat semua objek + limits</p></div>
</div>
</div>
</body></html>`
    },
    // 10. Section: Perintah Draw
    {
        name: 'slide10_draw_section',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.primary}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; justify-content: center; align-items: center; }
h1 { color: #${COLORS.white}; font-size: 48pt; margin: 0; text-align: center; }
h2 { color: #${COLORS.accent}; font-size: 24pt; margin: 20pt 0 0 0; text-align: center; }
</style></head><body>
<div>
    <h1>PERINTAH DRAW</h1>
    <h2>Menggambar Objek Dasar</h2>
</div>
</body></html>`
    },
    // 11. LINE Command
    {
        name: 'slide11_line',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 25pt; }
.left { flex: 1; }
.right { flex: 1; background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; }
h2 { color: #${COLORS.primary}; font-size: 18pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 12pt; margin: 0 0 8pt 0; line-height: 1.4; }
.cmd { background: #${COLORS.dark}; color: #${COLORS.white}; padding: 2pt 6pt; border-radius: 3pt; font-family: Courier New; font-size: 11pt; }
ol { margin: 0; padding-left: 20pt; }
li { color: #${COLORS.dark}; font-size: 12pt; margin-bottom: 6pt; }
h3 { color: #${COLORS.secondary}; font-size: 14pt; margin: 0 0 8pt 0; }
</style></head><body>
<div class="title-bar"><h1>LINE - Menggambar Garis</h1></div>
<div class="content">
<div class="left">
    <h2>Perintah: <span class="cmd">LINE</span> atau <span class="cmd">L</span></h2>
    <p>Menggambar garis lurus dari satu titik ke titik lain.</p>
    <h3>Cara Penggunaan:</h3>
    <ol>
        <li>Ketik L lalu ENTER</li>
        <li>Klik titik pertama</li>
        <li>Klik titik kedua</li>
        <li>Tekan ENTER untuk selesai</li>
    </ol>
</div>
<div class="right">
    <h3>Tips:</h3>
    <p>Aktifkan <b>ORTHO (F8)</b> untuk garis horizontal/vertikal sempurna</p>
    <p>Ketik <b>C</b> untuk menutup (Close) bentuk</p>
    <p>Ketik <b>U</b> untuk Undo segmen terakhir</p>
</div>
</div>
</body></html>`
    },
    // 12. CIRCLE Command
    {
        name: 'slide12_circle',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 25pt; }
.left { flex: 1; }
.right { flex: 1; }
h2 { color: #${COLORS.primary}; font-size: 18pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 12pt; margin: 0 0 8pt 0; line-height: 1.4; }
.cmd { background: #${COLORS.dark}; color: #${COLORS.white}; padding: 2pt 6pt; border-radius: 3pt; font-family: Courier New; font-size: 11pt; }
.option { background: #${COLORS.light}; padding: 10pt; border-radius: 4pt; margin-bottom: 8pt; }
h3 { color: #${COLORS.secondary}; font-size: 12pt; margin: 0 0 4pt 0; }
</style></head><body>
<div class="title-bar"><h1>CIRCLE - Menggambar Lingkaran</h1></div>
<div class="content">
<div class="left">
    <h2>Perintah: <span class="cmd">CIRCLE</span> atau <span class="cmd">C</span></h2>
    <p>Menggambar lingkaran dengan berbagai metode.</p>
    <p><b>Default:</b> Center + Radius</p>
    <p>Klik titik pusat, lalu tentukan radius.</p>
</div>
<div class="right">
    <p><b>Opsi Lain:</b></p>
    <div class="option"><h3>Center + Diameter</h3><p>Ketik D setelah titik pusat</p></div>
    <div class="option"><h3>2 Points (2P)</h3><p>Diameter dari 2 titik</p></div>
    <div class="option"><h3>3 Points (3P)</h3><p>Lingkaran melalui 3 titik</p></div>
    <div class="option"><h3>Tan Tan Radius (TTR)</h3><p>Tangent ke 2 objek</p></div>
</div>
</div>
</body></html>`
    },
    // 13. RECTANGLE Command
    {
        name: 'slide13_rectangle',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 25pt; }
.left { flex: 1; }
.right { flex: 1; background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; }
h2 { color: #${COLORS.primary}; font-size: 18pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 12pt; margin: 0 0 8pt 0; line-height: 1.4; }
.cmd { background: #${COLORS.dark}; color: #${COLORS.white}; padding: 2pt 6pt; border-radius: 3pt; font-family: Courier New; font-size: 11pt; }
ol { margin: 0; padding-left: 20pt; }
li { color: #${COLORS.dark}; font-size: 12pt; margin-bottom: 6pt; }
h3 { color: #${COLORS.secondary}; font-size: 14pt; margin: 0 0 8pt 0; }
</style></head><body>
<div class="title-bar"><h1>RECTANGLE - Menggambar Persegi</h1></div>
<div class="content">
<div class="left">
    <h2>Perintah: <span class="cmd">RECTANG</span> atau <span class="cmd">REC</span></h2>
    <p>Membuat persegi panjang dengan cepat.</p>
    <h3>Cara Penggunaan:</h3>
    <ol>
        <li>Ketik REC lalu ENTER</li>
        <li>Klik sudut pertama</li>
        <li>Klik sudut berlawanan ATAU</li>
        <li>Ketik @lebar,tinggi (contoh: @100,50)</li>
    </ol>
</div>
<div class="right">
    <h3>Opsi Tambahan:</h3>
    <p><b>Chamfer (C):</b> Sudut terpotong miring</p>
    <p><b>Fillet (F):</b> Sudut membulat</p>
    <p><b>Width (W):</b> Ketebalan garis</p>
    <p><b>Dimensions (D):</b> Input ukuran langsung</p>
</div>
</div>
</body></html>`
    },
    // 14. ARC Command
    {
        name: 'slide14_arc',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 25pt; }
.left { flex: 1; }
.right { flex: 1; }
h2 { color: #${COLORS.primary}; font-size: 18pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 12pt; margin: 0 0 8pt 0; line-height: 1.4; }
.cmd { background: #${COLORS.dark}; color: #${COLORS.white}; padding: 2pt 6pt; border-radius: 3pt; font-family: Courier New; font-size: 11pt; }
.method { background: #${COLORS.light}; padding: 8pt 12pt; border-radius: 4pt; margin-bottom: 6pt; }
h3 { color: #${COLORS.secondary}; font-size: 11pt; margin: 0; }
</style></head><body>
<div class="title-bar"><h1>ARC - Menggambar Busur</h1></div>
<div class="content">
<div class="left">
    <h2>Perintah: <span class="cmd">ARC</span> atau <span class="cmd">A</span></h2>
    <p>Membuat busur (bagian lingkaran).</p>
    <p><b>Default:</b> 3-Point Arc</p>
    <p>Tentukan titik awal, titik tengah, dan titik akhir.</p>
</div>
<div class="right">
    <p><b>Metode Menggambar Arc:</b></p>
    <div class="method"><h3>3-Point (Default)</h3></div>
    <div class="method"><h3>Start, Center, End</h3></div>
    <div class="method"><h3>Start, Center, Angle</h3></div>
    <div class="method"><h3>Start, End, Radius</h3></div>
    <div class="method"><h3>Center, Start, End</h3></div>
    <div class="method"><h3>Continue (dari garis/arc sebelumnya)</h3></div>
</div>
</div>
</body></html>`
    },
    // 15. POLYGON & POLYLINE
    {
        name: 'slide15_polygon_polyline',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 20pt; }
.box { flex: 1; background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; }
h2 { color: #${COLORS.primary}; font-size: 16pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 11pt; margin: 0 0 6pt 0; line-height: 1.4; }
.cmd { background: #${COLORS.dark}; color: #${COLORS.white}; padding: 2pt 6pt; border-radius: 3pt; font-family: Courier New; font-size: 10pt; }
ul { margin: 8pt 0 0 0; padding-left: 18pt; }
li { color: #${COLORS.dark}; font-size: 11pt; margin-bottom: 4pt; }
</style></head><body>
<div class="title-bar"><h1>POLYGON & POLYLINE</h1></div>
<div class="content">
<div class="box">
    <h2>POLYGON <span class="cmd">POL</span></h2>
    <p>Membuat polygon beraturan (segitiga, segi-6, dll)</p>
    <ul>
        <li>Tentukan jumlah sisi (3-1024)</li>
        <li>Pilih Inscribed atau Circumscribed</li>
        <li>Tentukan radius</li>
    </ul>
</div>
<div class="box">
    <h2>POLYLINE <span class="cmd">PL</span></h2>
    <p>Garis berkelanjutan yang terhubung sebagai satu objek</p>
    <ul>
        <li>Gabungan garis dan arc</li>
        <li>Bisa diatur ketebalannya</li>
        <li>Lebih efisien dari LINE terpisah</li>
        <li>Mudah diedit dengan PEDIT</li>
    </ul>
</div>
</div>
</body></html>`
    },
    // 16. Section: Sistem Koordinat
    {
        name: 'slide16_coord_section',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.secondary}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; justify-content: center; align-items: center; }
h1 { color: #${COLORS.white}; font-size: 48pt; margin: 0; text-align: center; }
h2 { color: #${COLORS.light}; font-size: 24pt; margin: 20pt 0 0 0; text-align: center; }
</style></head><body>
<div>
    <h1>SISTEM KOORDINAT</h1>
    <h2>Absolut, Relatif, dan Polar</h2>
</div>
</body></html>`
    },
    // 17. Koordinat Absolut
    {
        name: 'slide17_coord_absolute',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 25pt; }
.left { flex: 1; }
.right { flex: 1; background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; }
h2 { color: #${COLORS.primary}; font-size: 18pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 12pt; margin: 0 0 8pt 0; line-height: 1.4; }
.example { background: #${COLORS.dark}; padding: 12pt; border-radius: 4pt; margin-top: 10pt; }
.code { color: #${COLORS.white}; font-family: Courier New; font-size: 12pt; margin: 0 0 4pt 0; }
h3 { color: #${COLORS.secondary}; font-size: 14pt; margin: 0 0 8pt 0; }
</style></head><body>
<div class="title-bar"><h1>Koordinat Absolut</h1></div>
<div class="content">
<div class="left">
    <h2>Format: X,Y</h2>
    <p>Posisi diukur dari titik origin (0,0)</p>
    <p>Origin berada di pojok kiri bawah drawing area.</p>
    <div class="example">
        <p class="code">Command: LINE</p>
        <p class="code">First point: 0,0</p>
        <p class="code">Next point: 100,0</p>
        <p class="code">Next point: 100,50</p>
    </div>
</div>
<div class="right">
    <h3>Kapan Digunakan?</h3>
    <p>Ketika posisi pasti dari origin diketahui.</p>
    <p>Cocok untuk titik pertama objek.</p>
    <p>Jarang digunakan untuk titik-titik selanjutnya.</p>
</div>
</div>
</body></html>`
    },
    // 18. Koordinat Relatif
    {
        name: 'slide18_coord_relative',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 25pt; }
.left { flex: 1; }
.right { flex: 1; background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; }
h2 { color: #${COLORS.primary}; font-size: 18pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 12pt; margin: 0 0 8pt 0; line-height: 1.4; }
.example { background: #${COLORS.dark}; padding: 12pt; border-radius: 4pt; margin-top: 10pt; }
.code { color: #${COLORS.white}; font-family: Courier New; font-size: 12pt; margin: 0 0 4pt 0; }
.highlight { color: #${COLORS.orange}; }
h3 { color: #${COLORS.secondary}; font-size: 14pt; margin: 0 0 8pt 0; }
</style></head><body>
<div class="title-bar"><h1>Koordinat Relatif</h1></div>
<div class="content">
<div class="left">
    <h2>Format: @X,Y</h2>
    <p>Posisi diukur dari titik <b>terakhir</b> (bukan origin).</p>
    <p>Tanda <b>@</b> menunjukkan koordinat relatif.</p>
    <div class="example">
        <p class="code">Command: LINE</p>
        <p class="code">First point: 0,0</p>
        <p class="code">Next point: <span class="highlight">@100,0</span></p>
        <p class="code">Next point: <span class="highlight">@0,50</span></p>
    </div>
</div>
<div class="right">
    <h3>Paling Sering Digunakan!</h3>
    <p>Ideal untuk menggambar berdasarkan ukuran.</p>
    <p>@100,0 = 100 unit ke kanan</p>
    <p>@0,50 = 50 unit ke atas</p>
    <p>@-30,0 = 30 unit ke kiri</p>
</div>
</div>
</body></html>`
    },
    // 19. Koordinat Polar
    {
        name: 'slide19_coord_polar',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 25pt; }
.left { flex: 1; }
.right { flex: 1; background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; }
h2 { color: #${COLORS.primary}; font-size: 18pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 12pt; margin: 0 0 8pt 0; line-height: 1.4; }
.example { background: #${COLORS.dark}; padding: 12pt; border-radius: 4pt; margin-top: 10pt; }
.code { color: #${COLORS.white}; font-family: Courier New; font-size: 12pt; margin: 0 0 4pt 0; }
.highlight { color: #${COLORS.orange}; }
h3 { color: #${COLORS.secondary}; font-size: 14pt; margin: 0 0 8pt 0; }
</style></head><body>
<div class="title-bar"><h1>Koordinat Polar</h1></div>
<div class="content">
<div class="left">
    <h2>Format: @jarak&lt;sudut</h2>
    <p>Menggunakan jarak dan sudut dari titik terakhir.</p>
    <p>Sudut diukur dari arah jam 3 (0 derajat).</p>
    <div class="example">
        <p class="code">Command: LINE</p>
        <p class="code">First point: 0,0</p>
        <p class="code">Next point: <span class="highlight">@100&lt;0</span></p>
        <p class="code">Next point: <span class="highlight">@50&lt;90</span></p>
    </div>
</div>
<div class="right">
    <h3>Referensi Sudut:</h3>
    <p>0° = Kanan (East)</p>
    <p>90° = Atas (North)</p>
    <p>180° = Kiri (West)</p>
    <p>270° = Bawah (South)</p>
    <p>@100&lt;45 = 100 unit arah 45°</p>
</div>
</div>
</body></html>`
    },
    // 20. Skala Gambar
    {
        name: 'slide20_scale',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; }
h2 { color: #${COLORS.primary}; font-size: 16pt; margin: 0 0 15pt 0; }
p { color: #${COLORS.dark}; font-size: 12pt; margin: 0 0 10pt 0; line-height: 1.4; }
.table { display: flex; flex-direction: column; gap: 4pt; margin-top: 15pt; }
.row { display: flex; }
.cell { padding: 8pt 12pt; font-size: 11pt; }
.header { background: #${COLORS.primary}; color: #${COLORS.white}; font-weight: bold; flex: 1; }
.data { background: #${COLORS.light}; color: #${COLORS.dark}; flex: 1; }
</style></head><body>
<div class="title-bar"><h1>Skala dalam Gambar Teknik</h1></div>
<div class="content">
<h2>Prinsip: Gambar di AutoCAD = Ukuran Sebenarnya (1:1)</h2>
<p>Skala hanya diterapkan saat PRINT/PLOT, bukan saat menggambar.</p>
<p>Jika dinding panjangnya 5 meter, gambar 5000mm (atau 5m jika unit = meter).</p>
<div class="table">
<div class="row">
<p class="cell header">Skala</p><p class="cell header">Penggunaan</p><p class="cell header">1mm di kertas =</p>
</div>
<div class="row">
<p class="cell data">1:1</p><p class="cell data">Detail kecil</p><p class="cell data">1mm asli</p>
</div>
<div class="row">
<p class="cell data">1:50</p><p class="cell data">Denah ruangan</p><p class="cell data">50mm asli</p>
</div>
<div class="row">
<p class="cell data">1:100</p><p class="cell data">Denah bangunan</p><p class="cell data">100mm asli</p>
</div>
<div class="row">
<p class="cell data">1:200</p><p class="cell data">Site plan</p><p class="cell data">200mm asli</p>
</div>
</div>
</div>
</body></html>`
    },
    // 21. Section: Perintah Modify
    {
        name: 'slide21_modify_section',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.orange}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; justify-content: center; align-items: center; }
h1 { color: #${COLORS.white}; font-size: 48pt; margin: 0; text-align: center; }
h2 { color: #${COLORS.dark}; font-size: 24pt; margin: 20pt 0 0 0; text-align: center; }
</style></head><body>
<div>
    <h1>PERINTAH MODIFY</h1>
    <h2>Mengedit dan Memodifikasi Objek</h2>
</div>
</body></html>`
    },
    // 22. MOVE & COPY
    {
        name: 'slide22_move_copy',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 20pt; }
.box { flex: 1; background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; }
h2 { color: #${COLORS.primary}; font-size: 16pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 11pt; margin: 0 0 6pt 0; line-height: 1.4; }
.cmd { background: #${COLORS.dark}; color: #${COLORS.white}; padding: 2pt 6pt; border-radius: 3pt; font-family: Courier New; font-size: 10pt; }
ol { margin: 8pt 0 0 0; padding-left: 18pt; }
li { color: #${COLORS.dark}; font-size: 11pt; margin-bottom: 4pt; }
</style></head><body>
<div class="title-bar"><h1>MOVE & COPY</h1></div>
<div class="content">
<div class="box">
    <h2>MOVE <span class="cmd">M</span></h2>
    <p>Memindahkan objek ke lokasi baru</p>
    <ol>
        <li>Ketik M, ENTER</li>
        <li>Pilih objek, ENTER</li>
        <li>Klik base point</li>
        <li>Klik destination point</li>
    </ol>
</div>
<div class="box">
    <h2>COPY <span class="cmd">CO</span></h2>
    <p>Menyalin objek (objek asli tetap ada)</p>
    <ol>
        <li>Ketik CO, ENTER</li>
        <li>Pilih objek, ENTER</li>
        <li>Klik base point</li>
        <li>Klik destination (bisa berkali-kali)</li>
    </ol>
</div>
</div>
</body></html>`
    },
    // 23. ROTATE & MIRROR
    {
        name: 'slide23_rotate_mirror',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 20pt; }
.box { flex: 1; background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; }
h2 { color: #${COLORS.primary}; font-size: 16pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 11pt; margin: 0 0 6pt 0; line-height: 1.4; }
.cmd { background: #${COLORS.dark}; color: #${COLORS.white}; padding: 2pt 6pt; border-radius: 3pt; font-family: Courier New; font-size: 10pt; }
ol { margin: 8pt 0 0 0; padding-left: 18pt; }
li { color: #${COLORS.dark}; font-size: 11pt; margin-bottom: 4pt; }
</style></head><body>
<div class="title-bar"><h1>ROTATE & MIRROR</h1></div>
<div class="content">
<div class="box">
    <h2>ROTATE <span class="cmd">RO</span></h2>
    <p>Memutar objek pada titik pusat</p>
    <ol>
        <li>Ketik RO, ENTER</li>
        <li>Pilih objek, ENTER</li>
        <li>Klik base point (pusat rotasi)</li>
        <li>Ketik sudut (contoh: 45)</li>
    </ol>
    <p>Positif = berlawanan jarum jam</p>
</div>
<div class="box">
    <h2>MIRROR <span class="cmd">MI</span></h2>
    <p>Mencerminkan objek</p>
    <ol>
        <li>Ketik MI, ENTER</li>
        <li>Pilih objek, ENTER</li>
        <li>Klik 2 titik garis cermin</li>
        <li>Delete source? Y/N</li>
    </ol>
    <p>Ideal untuk gambar simetris</p>
</div>
</div>
</body></html>`
    },
    // 24. OFFSET
    {
        name: 'slide24_offset',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 25pt; }
.left { flex: 1; }
.right { flex: 1; background: #${COLORS.accent}; padding: 15pt; border-radius: 6pt; }
h2 { color: #${COLORS.primary}; font-size: 18pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 12pt; margin: 0 0 8pt 0; line-height: 1.4; }
.cmd { background: #${COLORS.dark}; color: #${COLORS.white}; padding: 2pt 6pt; border-radius: 3pt; font-family: Courier New; font-size: 11pt; }
ol { margin: 10pt 0 0 0; padding-left: 20pt; }
li { color: #${COLORS.dark}; font-size: 12pt; margin-bottom: 6pt; }
h3 { color: #${COLORS.white}; font-size: 14pt; margin: 0 0 8pt 0; }
.tip { color: #${COLORS.white}; font-size: 11pt; margin: 0 0 6pt 0; }
</style></head><body>
<div class="title-bar"><h1>OFFSET - Perintah Penting!</h1></div>
<div class="content">
<div class="left">
    <h2>Perintah: <span class="cmd">OFFSET</span> atau <span class="cmd">O</span></h2>
    <p>Membuat objek paralel dengan jarak tertentu.</p>
    <p><b>Sangat penting untuk menggambar dinding!</b></p>
    <ol>
        <li>Ketik O, ENTER</li>
        <li>Ketik jarak (contoh: 150 untuk dinding 15cm)</li>
        <li>Klik objek yang akan di-offset</li>
        <li>Klik sisi tujuan offset</li>
    </ol>
</div>
<div class="right">
    <h3>Tips Penggunaan:</h3>
    <p class="tip">Untuk dinding 15cm, offset 150mm dari garis as</p>
    <p class="tip">Bisa offset berkali-kali dengan jarak sama</p>
    <p class="tip">Bekerja pada LINE, ARC, CIRCLE, POLYLINE</p>
</div>
</div>
</body></html>`
    },
    // 25. TRIM & EXTEND
    {
        name: 'slide25_trim_extend',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 20pt; }
.box { flex: 1; background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; }
h2 { color: #${COLORS.primary}; font-size: 16pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 11pt; margin: 0 0 6pt 0; line-height: 1.4; }
.cmd { background: #${COLORS.dark}; color: #${COLORS.white}; padding: 2pt 6pt; border-radius: 3pt; font-family: Courier New; font-size: 10pt; }
ol { margin: 8pt 0 0 0; padding-left: 18pt; }
li { color: #${COLORS.dark}; font-size: 11pt; margin-bottom: 4pt; }
.tip { background: #${COLORS.orange}; color: #${COLORS.white}; padding: 8pt; border-radius: 4pt; margin-top: 8pt; font-size: 10pt; }
</style></head><body>
<div class="title-bar"><h1>TRIM & EXTEND</h1></div>
<div class="content">
<div class="box">
    <h2>TRIM <span class="cmd">TR</span></h2>
    <p>Memotong objek pada batas tertentu</p>
    <ol>
        <li>Ketik TR, ENTER</li>
        <li>Pilih cutting edge, ENTER</li>
        <li>Klik bagian yang akan dipotong</li>
    </ol>
    <p class="tip">Tip: ENTER langsung untuk memilih semua objek sebagai cutting edge</p>
</div>
<div class="box">
    <h2>EXTEND <span class="cmd">EX</span></h2>
    <p>Memperpanjang objek ke batas tertentu</p>
    <ol>
        <li>Ketik EX, ENTER</li>
        <li>Pilih boundary edge, ENTER</li>
        <li>Klik objek yang akan diperpanjang</li>
    </ol>
    <p class="tip">Tip: Tekan SHIFT saat di TRIM untuk switch ke EXTEND</p>
</div>
</div>
</body></html>`
    },
    // 26. FILLET & CHAMFER
    {
        name: 'slide26_fillet_chamfer',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; display: flex; gap: 20pt; }
.box { flex: 1; background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; }
h2 { color: #${COLORS.primary}; font-size: 16pt; margin: 0 0 10pt 0; }
p { color: #${COLORS.dark}; font-size: 11pt; margin: 0 0 6pt 0; line-height: 1.4; }
.cmd { background: #${COLORS.dark}; color: #${COLORS.white}; padding: 2pt 6pt; border-radius: 3pt; font-family: Courier New; font-size: 10pt; }
ol { margin: 8pt 0 0 0; padding-left: 18pt; }
li { color: #${COLORS.dark}; font-size: 11pt; margin-bottom: 4pt; }
</style></head><body>
<div class="title-bar"><h1>FILLET & CHAMFER</h1></div>
<div class="content">
<div class="box">
    <h2>FILLET <span class="cmd">F</span></h2>
    <p>Membuat sudut membulat (radius)</p>
    <ol>
        <li>Ketik F, ENTER</li>
        <li>Ketik R (radius), tentukan nilai</li>
        <li>Klik garis pertama</li>
        <li>Klik garis kedua</li>
    </ol>
    <p>Radius 0 = menyambung sudut tajam</p>
</div>
<div class="box">
    <h2>CHAMFER <span class="cmd">CHA</span></h2>
    <p>Membuat sudut terpotong miring</p>
    <ol>
        <li>Ketik CHA, ENTER</li>
        <li>Ketik D (distance), tentukan nilai</li>
        <li>Klik garis pertama</li>
        <li>Klik garis kedua</li>
    </ol>
    <p>Bisa sama atau beda jarak tiap sisi</p>
</div>
</div>
</body></html>`
    },
    // 27. Shortcut Cheat Sheet
    {
        name: 'slide27_shortcuts',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 15pt 25pt; display: flex; gap: 15pt; }
.col { flex: 1; }
h2 { color: #${COLORS.primary}; font-size: 13pt; margin: 0 0 8pt 0; }
.row { display: flex; margin-bottom: 4pt; }
.key { background: #${COLORS.primary}; color: #${COLORS.white}; padding: 3pt 8pt; border-radius: 3pt; font-family: Courier New; font-size: 10pt; width: 35pt; text-align: center; }
.desc { color: #${COLORS.dark}; font-size: 10pt; padding: 3pt 8pt; }
</style></head><body>
<div class="title-bar"><h1>Shortcut Commands Cheat Sheet</h1></div>
<div class="content">
<div class="col">
    <h2>DRAW</h2>
    <div class="row"><p class="key">L</p><p class="desc">Line</p></div>
    <div class="row"><p class="key">C</p><p class="desc">Circle</p></div>
    <div class="row"><p class="key">A</p><p class="desc">Arc</p></div>
    <div class="row"><p class="key">REC</p><p class="desc">Rectangle</p></div>
    <div class="row"><p class="key">PL</p><p class="desc">Polyline</p></div>
    <div class="row"><p class="key">POL</p><p class="desc">Polygon</p></div>
</div>
<div class="col">
    <h2>MODIFY</h2>
    <div class="row"><p class="key">M</p><p class="desc">Move</p></div>
    <div class="row"><p class="key">CO</p><p class="desc">Copy</p></div>
    <div class="row"><p class="key">RO</p><p class="desc">Rotate</p></div>
    <div class="row"><p class="key">MI</p><p class="desc">Mirror</p></div>
    <div class="row"><p class="key">O</p><p class="desc">Offset</p></div>
    <div class="row"><p class="key">TR</p><p class="desc">Trim</p></div>
</div>
<div class="col">
    <h2>MODIFY (lanj.)</h2>
    <div class="row"><p class="key">EX</p><p class="desc">Extend</p></div>
    <div class="row"><p class="key">F</p><p class="desc">Fillet</p></div>
    <div class="row"><p class="key">CHA</p><p class="desc">Chamfer</p></div>
    <div class="row"><p class="key">SC</p><p class="desc">Scale</p></div>
    <div class="row"><p class="key">E</p><p class="desc">Erase</p></div>
    <div class="row"><p class="key">X</p><p class="desc">Explode</p></div>
</div>
<div class="col">
    <h2>FUNCTION KEYS</h2>
    <div class="row"><p class="key">F1</p><p class="desc">Help</p></div>
    <div class="row"><p class="key">F3</p><p class="desc">Osnap</p></div>
    <div class="row"><p class="key">F7</p><p class="desc">Grid</p></div>
    <div class="row"><p class="key">F8</p><p class="desc">Ortho</p></div>
    <div class="row"><p class="key">F9</p><p class="desc">Snap</p></div>
    <div class="row"><p class="key">ESC</p><p class="desc">Cancel</p></div>
</div>
</div>
</body></html>`
    },
    // 28. Rangkuman Hari 1
    {
        name: 'slide28_summary',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.primary}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; }
h2 { color: #${COLORS.primary}; font-size: 16pt; margin: 0 0 15pt 0; }
.grid { display: flex; flex-wrap: wrap; gap: 10pt; }
.item { background: #${COLORS.light}; padding: 10pt 15pt; border-radius: 4pt; border-left: 3pt solid #${COLORS.secondary}; }
p { color: #${COLORS.dark}; font-size: 11pt; margin: 0; }
</style></head><body>
<div class="title-bar"><h1>Rangkuman Hari 1</h1></div>
<div class="content">
<h2>Yang Sudah Dipelajari:</h2>
<div class="grid">
<div class="item"><p>Interface AutoCAD (Ribbon, Command Line, Drawing Area)</p></div>
<div class="item"><p>Pengaturan Awal (Units, Grid, Snap)</p></div>
<div class="item"><p>Navigasi (Zoom, Pan)</p></div>
<div class="item"><p>Perintah Draw (LINE, CIRCLE, ARC, RECTANGLE, POLYGON)</p></div>
<div class="item"><p>Sistem Koordinat (Absolut, Relatif, Polar)</p></div>
<div class="item"><p>Perintah Modify (MOVE, COPY, ROTATE, MIRROR, OFFSET, TRIM, EXTEND)</p></div>
<div class="item"><p>Shortcut Commands untuk kerja lebih cepat</p></div>
</div>
</div>
</body></html>`
    },
    // 29. Latihan Praktek
    {
        name: 'slide29_practice',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.title-bar { background: #${COLORS.orange}; padding: 15pt 30pt; }
h1 { color: #${COLORS.white}; font-size: 28pt; margin: 0; }
.content { padding: 20pt 30pt; }
h2 { color: #${COLORS.primary}; font-size: 18pt; margin: 0 0 15pt 0; }
.task { background: #${COLORS.light}; padding: 15pt; border-radius: 6pt; margin-bottom: 12pt; border-left: 4pt solid #${COLORS.orange}; }
h3 { color: #${COLORS.secondary}; font-size: 14pt; margin: 0 0 6pt 0; }
p { color: #${COLORS.dark}; font-size: 12pt; margin: 0; line-height: 1.4; }
</style></head><body>
<div class="title-bar"><h1>Latihan Praktek Hari 1</h1></div>
<div class="content">
<h2>Mini Project: Menggambar Denah Ruangan Sederhana</h2>
<div class="task">
    <h3>Tugas:</h3>
    <p>Buat denah ruangan ukuran 4m x 5m dengan 1 pintu dan 2 jendela.</p>
</div>
<div class="task">
    <h3>Langkah-langkah:</h3>
    <p>1. Gambar outline dinding luar dengan RECTANGLE atau LINE</p>
    <p>2. Gunakan OFFSET untuk membuat ketebalan dinding (15cm)</p>
    <p>3. Gunakan TRIM untuk membuat bukaan pintu dan jendela</p>
    <p>4. Tambahkan simbol pintu dengan ARC</p>
</div>
</div>
</body></html>`
    },
    // 30. Thank You / Next Session
    {
        name: 'slide30_closing',
        html: `<!DOCTYPE html><html><head><style>
html { background: #${COLORS.white}; }
body { width: 720pt; height: 405pt; margin: 0; padding: 0; font-family: Arial, sans-serif; display: flex; flex-direction: column; }
.header { background: #${COLORS.primary}; height: 280pt; display: flex; flex-direction: column; justify-content: center; align-items: center; }
.footer { background: #${COLORS.white}; height: 125pt; display: flex; flex-direction: column; justify-content: center; align-items: center; }
h1 { color: #${COLORS.white}; font-size: 36pt; margin: 0; text-align: center; }
h2 { color: #${COLORS.accent}; font-size: 20pt; margin: 15pt 0 0 0; text-align: center; }
p { color: #${COLORS.dark}; font-size: 14pt; margin: 5pt 0; text-align: center; }
</style></head><body>
<div class="header">
    <h1>Terima Kasih!</h1>
    <h2>Sampai Jumpa di Hari 2</h2>
</div>
<div class="footer">
    <p>Besok: Layer, Dimensi, Hatch, Blocks, dan Final Project</p>
    <p>Selamat Berlatih!</p>
</div>
</body></html>`
    }
];

async function createPresentation() {
    const pptx = new pptxgen();
    pptx.layout = 'LAYOUT_16x9';
    pptx.title = 'Pengenalan AutoCAD - Hari 1';
    pptx.author = 'Workshop AutoCAD';
    pptx.subject = 'Pelatihan Dasar AutoCAD';

    // Write HTML files and convert to slides
    for (let i = 0; i < slides.length; i++) {
        const slide = slides[i];
        const htmlPath = `${slidesDir}/${slide.name}.html`;

        // Write HTML file
        fs.writeFileSync(htmlPath, slide.html);
        console.log(`Created: ${slide.name}.html`);

        // Convert to PowerPoint slide
        try {
            await html2pptx(htmlPath, pptx);
            console.log(`Converted: ${slide.name}`);
        } catch (err) {
            console.error(`Error converting ${slide.name}:`, err.message);
        }
    }

    // Save presentation
    const outputPath = '/Users/arsyrizkia/Documents/GitHub/DataBIBNSP/Training_AutoCAD_2Days/Day1_Presentasi_Pengenalan_AutoCAD.pptx';
    await pptx.writeFile({ fileName: outputPath });
    console.log(`\nPresentation saved: ${outputPath}`);
}

createPresentation().catch(console.error);
