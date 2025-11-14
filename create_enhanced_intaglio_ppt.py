#!/usr/bin/env python3
"""
Script untuk membuat presentasi PowerPoint yang menarik tentang Cetak Dalam (Intaglio dan Rotogravure)
dengan gambar ilustrasi dan penjelasan lengkap
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from PIL import Image, ImageDraw, ImageFont
import os

def create_illustration_image(filename, text, bg_color, text_color):
    """Buat gambar ilustrasi sederhana dengan teks"""
    img = Image.new('RGB', (800, 600), color=bg_color)
    draw = ImageDraw.Draw(img)
    
    # Gunakan font default
    try:
        font = ImageFont.truetype("/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf", 60)
    except:
        font = ImageFont.load_default()
    
    # Hitung posisi teks di tengah
    bbox = draw.textbbox((0, 0), text, font=font)
    text_width = bbox[2] - bbox[0]
    text_height = bbox[3] - bbox[1]
    
    position = ((800 - text_width) // 2, (600 - text_height) // 2)
    draw.text(position, text, fill=text_color, font=font)
    
    img.save(filename)
    return filename

def create_process_diagram(filename, title, steps):
    """Buat diagram proses sederhana"""
    img = Image.new('RGB', (1200, 800), color='white')
    draw = ImageDraw.Draw(img)
    
    try:
        title_font = ImageFont.truetype("/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf", 40)
        step_font = ImageFont.truetype("/usr/share/fonts/dejavu/DejaVuSans.ttf", 24)
    except:
        title_font = ImageFont.load_default()
        step_font = ImageFont.load_default()
    
    # Judul
    draw.text((50, 30), title, fill='#003366', font=title_font)
    
    # Gambar langkah-langkah
    y_pos = 120
    step_height = 100
    
    for i, step in enumerate(steps):
        # Box untuk setiap langkah
        box_color = '#4A90E2' if i % 2 == 0 else '#50C878'
        draw.rectangle([50, y_pos, 1150, y_pos + step_height], fill=box_color, outline='#003366', width=3)
        
        # Nomor langkah
        draw.text((70, y_pos + 20), f"{i+1}.", fill='white', font=title_font)
        
        # Teks langkah
        draw.text((150, y_pos + 30), step, fill='white', font=step_font)
        
        # Arrow ke langkah berikutnya
        if i < len(steps) - 1:
            arrow_y = y_pos + step_height + 10
            draw.line([600, arrow_y, 600, arrow_y + 30], fill='#003366', width=5)
            draw.polygon([590, arrow_y + 30, 610, arrow_y + 30, 600, arrow_y + 40], fill='#003366')
        
        y_pos += step_height + 50
    
    img.save(filename)
    return filename

def create_comparison_diagram(filename):
    """Buat diagram perbandingan teknik cetak"""
    img = Image.new('RGB', (1200, 800), color='white')
    draw = ImageDraw.Draw(img)
    
    try:
        title_font = ImageFont.truetype("/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf", 36)
        text_font = ImageFont.truetype("/usr/share/fonts/dejavu/DejaVuSans.ttf", 20)
    except:
        title_font = ImageFont.load_default()
        text_font = ImageFont.load_default()
    
    # Judul
    draw.text((350, 30), "Perbandingan Teknik Cetak", fill='#003366', font=title_font)
    
    # Kolom 1: Cetak Tinggi (Relief)
    draw.rectangle([50, 120, 350, 700], fill='#FFE5E5', outline='#CC0000', width=3)
    draw.text((100, 140), "CETAK TINGGI", fill='#CC0000', font=title_font)
    draw.text((70, 200), "• Tinta di permukaan", fill='#000000', font=text_font)
    draw.text((70, 250), "• Contoh: Stempel", fill='#000000', font=text_font)
    draw.text((70, 300), "• Relief printing", fill='#000000', font=text_font)
    
    # Kolom 2: Cetak Datar (Planografi)
    draw.rectangle([400, 120, 700, 700], fill='#E5F5FF', outline='#0066CC', width=3)
    draw.text((430, 140), "CETAK DATAR", fill='#0066CC', font=title_font)
    draw.text((420, 200), "• Tinta di permukaan", fill='#000000', font=text_font)
    draw.text((420, 250), "• Contoh: Offset", fill='#000000', font=text_font)
    draw.text((420, 300), "• Lithography", fill='#000000', font=text_font)
    
    # Kolom 3: Cetak Dalam (Intaglio)
    draw.rectangle([750, 120, 1050, 700], fill='#E5FFE5', outline='#009900', width=3)
    draw.text((790, 140), "CETAK DALAM", fill='#009900', font=title_font)
    draw.text((770, 200), "• Tinta di ukiran", fill='#000000', font=text_font)
    draw.text((770, 250), "• Contoh: Uang", fill='#000000', font=text_font)
    draw.text((770, 300), "• Intaglio", fill='#000000', font=text_font)
    
    img.save(filename)
    return filename

def add_title_slide(prs, title, subtitle):
    """Tambahkan slide judul"""
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    subtitle_shape = slide.placeholders[1]
    
    title_shape.text = title
    subtitle_shape.text = subtitle
    
    # Format title
    title_frame = title_shape.text_frame
    title_frame.paragraphs[0].font.size = Pt(54)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Format subtitle
    for paragraph in subtitle_shape.text_frame.paragraphs:
        paragraph.font.size = Pt(28)
        paragraph.font.color.rgb = RGBColor(70, 70, 70)
    
    return slide

def add_content_slide(prs, title, content_points):
    """Tambahkan slide dengan bullet points"""
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    body_shape = slide.placeholders[1]
    
    title_shape.text = title
    
    # Format title
    title_frame = title_shape.text_frame
    title_frame.paragraphs[0].font.size = Pt(36)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Add content
    text_frame = body_shape.text_frame
    text_frame.clear()
    
    for i, point in enumerate(content_points):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        
        p.text = point
        p.level = 0
        p.font.size = Pt(20)
        p.space_after = Pt(14)
    
    return slide

def add_image_slide(prs, title, image_path, caption=""):
    """Tambahkan slide dengan gambar"""
    slide_layout = prs.slide_layouts[5]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Add title
    left = Inches(0.5)
    top = Inches(0.3)
    width = Inches(9)
    height = Inches(0.8)
    
    title_box = slide.shapes.add_textbox(left, top, width, height)
    title_frame = title_box.text_frame
    title_frame.text = title
    title_frame.paragraphs[0].font.size = Pt(36)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # Add image if exists
    if os.path.exists(image_path):
        left = Inches(1)
        top = Inches(1.5)
        width = Inches(8)
        
        try:
            slide.shapes.add_picture(image_path, left, top, width=width)
        except Exception as e:
            print(f"Error adding image {image_path}: {e}")
    
    # Add caption if provided
    if caption:
        left = Inches(0.5)
        top = Inches(6.5)
        width = Inches(9)
        height = Inches(0.8)
        
        caption_box = slide.shapes.add_textbox(left, top, width, height)
        caption_frame = caption_box.text_frame
        caption_frame.text = caption
        caption_frame.paragraphs[0].font.size = Pt(16)
        caption_frame.paragraphs[0].font.italic = True
        caption_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    return slide

def add_two_column_slide(prs, title, left_content, right_content):
    """Tambahkan slide dengan dua kolom"""
    slide_layout = prs.slide_layouts[5]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Add title
    left = Inches(0.5)
    top = Inches(0.3)
    width = Inches(9)
    height = Inches(0.8)
    
    title_box = slide.shapes.add_textbox(left, top, width, height)
    title_frame = title_box.text_frame
    title_frame.text = title
    title_frame.paragraphs[0].font.size = Pt(36)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # Left column
    left = Inches(0.5)
    top = Inches(1.5)
    width = Inches(4.5)
    height = Inches(5)
    
    left_box = slide.shapes.add_textbox(left, top, width, height)
    left_frame = left_box.text_frame
    left_frame.word_wrap = True
    
    for i, point in enumerate(left_content):
        if i == 0:
            p = left_frame.paragraphs[0]
        else:
            p = left_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(18)
        p.space_after = Pt(12)
    
    # Right column
    left = Inches(5.5)
    top = Inches(1.5)
    width = Inches(4.5)
    height = Inches(5)
    
    right_box = slide.shapes.add_textbox(left, top, width, height)
    right_frame = right_box.text_frame
    right_frame.word_wrap = True
    
    for i, point in enumerate(right_content):
        if i == 0:
            p = right_frame.paragraphs[0]
        else:
            p = right_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(18)
        p.space_after = Pt(12)
    
    return slide

def add_image_text_slide(prs, title, image_path, text_content):
    """Tambahkan slide dengan gambar di kiri dan teks di kanan"""
    slide_layout = prs.slide_layouts[5]  # Blank layout
    slide = prs.slides.add_slide(slide_layout)
    
    # Add title
    left = Inches(0.5)
    top = Inches(0.3)
    width = Inches(9)
    height = Inches(0.8)
    
    title_box = slide.shapes.add_textbox(left, top, width, height)
    title_frame = title_box.text_frame
    title_frame.text = title
    title_frame.paragraphs[0].font.size = Pt(36)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # Add image on left
    if os.path.exists(image_path):
        left = Inches(0.5)
        top = Inches(1.5)
        width = Inches(4.5)
        
        try:
            slide.shapes.add_picture(image_path, left, top, width=width)
        except Exception as e:
            print(f"Error adding image {image_path}: {e}")
    
    # Add text on right
    left = Inches(5.5)
    top = Inches(1.5)
    width = Inches(4.5)
    height = Inches(5)
    
    text_box = slide.shapes.add_textbox(left, top, width, height)
    text_frame = text_box.text_frame
    text_frame.word_wrap = True
    
    for i, point in enumerate(text_content):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        p.text = point
        p.font.size = Pt(18)
        p.space_after = Pt(12)
    
    return slide

def create_presentation():
    """Buat presentasi lengkap dengan gambar ilustrasi"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Buat folder untuk gambar ilustrasi
    img_dir = "/vercel/sandbox/ppt_images"
    os.makedirs(img_dir, exist_ok=True)
    
    print("Membuat gambar ilustrasi...")
    
    # Buat gambar ilustrasi
    intro_img = create_illustration_image(
        f"{img_dir}/intro.png",
        "CETAK DALAM",
        (0, 51, 102),
        (255, 255, 255)
    )
    
    intaglio_process = create_process_diagram(
        f"{img_dir}/intaglio_process.png",
        "Proses Cetak Intaglio",
        [
            "Persiapan Plat - Ukir atau etsa permukaan logam",
            "Aplikasi Tinta - Oleskan tinta ke seluruh permukaan",
            "Penyekaan - Bersihkan permukaan, tinta tersisa di ukiran",
            "Pencetakan - Tekan kertas lembab dengan tekanan tinggi",
            "Hasil - Gambar tajam dengan tinta terangkat"
        ]
    )
    
    rotogravure_process = create_process_diagram(
        f"{img_dir}/rotogravure_process.png",
        "Proses Rotogravure",
        [
            "Persiapan Silinder - Lapisi silinder tembaga",
            "Pengukiran - Ukir sel-sel dengan laser/diamond",
            "Pencetakan - Silinder berputar dalam bak tinta",
            "Doctor Blade - Seka kelebihan tinta",
            "Transfer - Tinta ditransfer ke substrat",
            "Pengeringan - Keringkan dengan udara panas/UV"
        ]
    )
    
    comparison_img = create_comparison_diagram(f"{img_dir}/comparison.png")
    
    security_img = create_illustration_image(
        f"{img_dir}/security.png",
        "KEAMANAN\nTINGGI",
        (0, 102, 51),
        (255, 255, 255)
    )
    
    applications_img = create_illustration_image(
        f"{img_dir}/applications.png",
        "APLIKASI\nLUAS",
        (102, 51, 0),
        (255, 255, 255)
    )
    
    print("Membuat slide presentasi...")
    
    # Slide 1: Judul
    add_title_slide(
        prs,
        "CETAK DALAM",
        "Intaglio & Rotogravure\nTeknik Percetakan Berkualitas Tinggi"
    )
    
    # Slide 2: Pendahuluan dengan gambar
    add_image_text_slide(
        prs,
        "Apa itu Cetak Dalam?",
        intro_img,
        [
            "✓ Teknik percetakan dengan gambar terukir di bawah permukaan",
            "",
            "✓ Tinta berada di bagian yang terukir/terpahat",
            "",
            "✓ Menghasilkan kualitas cetak sangat tinggi",
            "",
            "✓ Detail tajam dan presisi tinggi",
            "",
            "✓ Digunakan untuk uang kertas, perangko, dan dokumen penting"
        ]
    )
    
    # Slide 3: Sejarah
    add_content_slide(
        prs,
        "Sejarah Cetak Dalam",
        [
            "📜 Abad ke-15: Teknik ukiran tembaga pertama kali digunakan di Eropa",
            "",
            "🎨 Abad ke-17: Berkembang untuk reproduksi karya seni berkualitas tinggi",
            "",
            "⚙️ 1879: Karl Klietsch mengembangkan proses rotogravure modern",
            "",
            "📰 Awal abad ke-20: Rotogravure populer untuk majalah dan katalog",
            "",
            "🔒 Saat ini: Standar untuk aplikasi keamanan dan cetak premium"
        ]
    )
    
    # Slide 4: Perbandingan Teknik Cetak
    add_image_slide(
        prs,
        "Perbandingan Teknik Cetak",
        comparison_img,
        "Cetak Dalam (Intaglio) - Tinta berada di bagian yang terukir"
    )
    
    # Slide 5: Prinsip Dasar Intaglio
    add_content_slide(
        prs,
        "Prinsip Dasar Intaglio",
        [
            "1️⃣ PERSIAPAN PLAT",
            "   • Permukaan logam (tembaga/seng) diukir atau dietsa",
            "   • Membentuk gambar dengan kedalaman tertentu",
            "",
            "2️⃣ APLIKASI TINTA",
            "   • Tinta diaplikasikan ke seluruh permukaan plat",
            "   • Tinta mengisi semua bagian yang terukir",
            "",
            "3️⃣ PENYEKAAN (WIPING)",
            "   • Permukaan dibersihkan dengan hati-hati",
            "   • Tinta hanya tersisa di bagian yang terukir"
        ]
    )
    
    # Slide 6: Proses Intaglio (lanjutan)
    add_content_slide(
        prs,
        "Prinsip Dasar Intaglio (Lanjutan)",
        [
            "4️⃣ PENCETAKAN",
            "   • Kertas lembab ditempatkan di atas plat",
            "   • Ditekan dengan tekanan sangat tinggi (±100 ton)",
            "   • Kertas masuk ke dalam ukiran dan mengambil tinta",
            "",
            "5️⃣ HASIL AKHIR",
            "   • Tinta ditransfer dari ukiran ke kertas",
            "   • Menghasilkan gambar yang tajam dan detail",
            "   • Tinta sedikit terangkat (tactile effect)",
            "   • Kualitas cetak sangat tinggi dan tahan lama"
        ]
    )
    
    # Slide 7: Proses Intaglio dengan Diagram
    add_image_slide(
        prs,
        "Diagram Proses Cetak Intaglio",
        intaglio_process,
        "5 Langkah Utama dalam Proses Cetak Intaglio"
    )
    
    # Slide 8: Jenis-jenis Teknik Intaglio
    add_two_column_slide(
        prs,
        "Jenis-jenis Teknik Intaglio",
        [
            "🔨 ENGRAVING (Ukiran):",
            "• Menggunakan burin untuk mengukir langsung",
            "• Garis tajam dan presisi tinggi",
            "• Untuk uang kertas dan sertifikat",
            "• Memerlukan keahlian tinggi",
            "",
            "⚗️ ETCHING (Etsa):",
            "• Menggunakan asam untuk mengikis plat",
            "• Lebih fleksibel untuk detail artistik",
            "• Populer untuk karya seni cetak",
            "• Dapat membuat gradasi halus"
        ],
        [
            "✏️ DRYPOINT:",
            "• Menggunakan jarum untuk menggores",
            "• Garis lebih lembut dan ekspresif",
            "• Efek artistik yang unik",
            "• Hasil cetakan terbatas",
            "",
            "🎨 AQUATINT:",
            "• Untuk menciptakan area bernada",
            "• Menggunakan resin dan asam",
            "• Efek seperti cat air",
            "• Kombinasi dengan etching"
        ]
    )
    
    # Slide 9: Rotogravure - Pengenalan
    add_content_slide(
        prs,
        "Rotogravure: Evolusi Modern Cetak Dalam",
        [
            "🔄 Rotogravure adalah evolusi modern dari teknik intaglio tradisional",
            "",
            "⚙️ Menggunakan silinder tembaga yang diukir dengan sel-sel kecil (cells)",
            "",
            "🚀 Cocok untuk produksi massal dengan kecepatan sangat tinggi",
            "",
            "🎨 Kualitas gambar konsisten dan reproduksi warna sangat baik",
            "",
            "📦 Aplikasi: majalah, katalog, kemasan fleksibel, wallpaper, label"
        ]
    )
    
    # Slide 10: Proses Rotogravure dengan Diagram
    add_image_slide(
        prs,
        "Diagram Proses Rotogravure",
        rotogravure_process,
        "6 Langkah Utama dalam Proses Rotogravure Modern"
    )
    
    # Slide 11: Detail Proses Rotogravure
    add_content_slide(
        prs,
        "Detail Proses Rotogravure",
        [
            "🔧 PERSIAPAN SILINDER:",
            "   • Silinder tembaga dilapisi dengan photoresist atau chrome",
            "   • Diameter silinder disesuaikan dengan ukuran cetakan",
            "",
            "⚡ PENGUKIRAN DIGITAL:",
            "   • Laser engraving atau electromechanical engraving",
            "   • Kedalaman sel menentukan jumlah tinta (tone/warna)",
            "   • Sel lebih dalam = warna lebih gelap",
            "",
            "🖨️ PENCETAKAN BERKECEPATAN TINGGI:",
            "   • Kecepatan hingga 15 meter/detik",
            "   • Doctor blade menyeka kelebihan tinta dengan presisi"
        ]
    )
    
    # Slide 12: Keunggulan & Kekurangan
    add_two_column_slide(
        prs,
        "Keunggulan & Kekurangan Rotogravure",
        [
            "✅ KEUNGGULAN:",
            "",
            "• Kualitas gambar sangat tinggi",
            "• Reproduksi warna konsisten",
            "• Cocok untuk volume besar",
            "• Berbagai substrat (kertas, plastik, foil)",
            "• Silinder tahan jutaan impresi",
            "• Kecepatan cetak sangat tinggi",
            "• Gradasi warna halus",
            "• Hasil cetak tajam dan detail"
        ],
        [
            "❌ KEKURANGAN:",
            "",
            "• Biaya setup sangat tinggi",
            "• Tidak ekonomis untuk print run kecil",
            "• Waktu persiapan silinder lama",
            "• Perubahan desain = silinder baru",
            "• Memerlukan operator terampil",
            "• Penggunaan solvent tinggi",
            "• Break-even point tinggi",
            "• Investasi mesin mahal"
        ]
    )
    
    # Slide 13: Aplikasi Intaglio
    add_image_text_slide(
        prs,
        "Aplikasi Intaglio Tradisional",
        security_img,
        [
            "💵 UANG KERTAS:",
            "Fitur keamanan utama pada mata uang di seluruh dunia",
            "",
            "📮 PERANGKO:",
            "Kualitas tinggi dan detail tajam",
            "",
            "📜 SERTIFIKAT:",
            "Surat saham, obligasi, ijazah",
            "",
            "🎨 KARYA SENI:",
            "Reproduksi lukisan berkualitas museum",
            "",
            "💌 UNDANGAN MEWAH:",
            "Pernikahan dan acara formal",
            "",
            "🛂 DOKUMEN IDENTITAS:",
            "Paspor dengan fitur anti-pemalsuan"
        ]
    )
    
    # Slide 14: Aplikasi Rotogravure
    add_image_text_slide(
        prs,
        "Aplikasi Rotogravure",
        applications_img,
        [
            "📰 PENERBITAN:",
            "Majalah berkualitas tinggi, katalog, suplemen koran",
            "",
            "📦 KEMASAN FLEKSIBEL:",
            "Snack bags, food packaging, label produk",
            "",
            "🏠 DEKORASI:",
            "Wallpaper, laminasi furnitur, flooring",
            "",
            "🚬 PRODUK TEMBAKAU:",
            "Bungkus rokok dengan cetak premium",
            "",
            "🎁 GIFT WRAP:",
            "Kertas kado dengan desain kompleks",
            "",
            "👕 TRANSFER PRINTING:",
            "Untuk tekstil dan keramik"
        ]
    )
    
    # Slide 15: Perbandingan dengan Teknik Lain
    add_two_column_slide(
        prs,
        "Perbandingan dengan Teknik Cetak Lain",
        [
            "🆚 OFFSET (Lithography):",
            "• Intaglio: Kualitas lebih tinggi",
            "• Offset: Lebih ekonomis medium run",
            "• Intaglio: Gradasi lebih halus",
            "• Offset: Setup lebih cepat",
            "",
            "🆚 FLEXOGRAPHY:",
            "• Rotogravure: Kualitas superior",
            "• Flexo: Setup lebih cepat",
            "• Rotogravure: Fotografi lebih baik",
            "• Flexo: Lebih ekonomis short run"
        ],
        [
            "🆚 DIGITAL PRINTING:",
            "• Digital: Tanpa setup cost",
            "• Intaglio/Roto: Ekonomis volume besar",
            "• Digital: Fleksibel untuk variasi",
            "• Intaglio/Roto: Kualitas lebih tinggi",
            "",
            "🆚 SCREEN PRINTING:",
            "• Screen: Lapisan tinta tebal",
            "• Intaglio: Detail lebih tajam",
            "• Screen: Warna solid lebih baik",
            "• Intaglio: Gradasi lebih halus"
        ]
    )
    
    # Slide 16: Fitur Keamanan
    add_content_slide(
        prs,
        "Fitur Keamanan Intaglio",
        [
            "👆 TACTILE EFFECT:",
            "   • Tinta terangkat dapat dirasakan dengan sentuhan",
            "   • Sulit dipalsukan dengan printer biasa",
            "",
            "🔬 MICROPRINTING:",
            "   • Teks sangat kecil (< 0.2mm) yang tajam",
            "   • Tidak dapat difotokopi dengan jelas",
            "",
            "📏 FINE LINE PATTERNS:",
            "   • Garis-garis halus dengan presisi tinggi",
            "   • Pola guilloche yang kompleks",
            "",
            "👁️ LATENT IMAGES:",
            "   • Gambar tersembunyi terlihat dari sudut tertentu",
            "   • Efek optik khusus"
        ]
    )
    
    # Slide 17: Teknologi Modern
    add_content_slide(
        prs,
        "Teknologi Modern dalam Cetak Dalam",
        [
            "⚡ LASER ENGRAVING:",
            "   • Pengukiran silinder dengan presisi tinggi menggunakan laser",
            "   • Kontrol kedalaman sel yang sangat akurat",
            "",
            "💎 ELECTROMECHANICAL ENGRAVING:",
            "   • Diamond stylus yang dikontrol komputer",
            "   • Kecepatan dan konsistensi tinggi",
            "",
            "🖥️ DIRECT LASER IMAGING:",
            "   • Transfer gambar langsung ke silinder tanpa film",
            "   • Workflow digital penuh",
            "",
            "🎨 AUTOMATED COLOR MANAGEMENT:",
            "   • Sistem kontrol warna otomatis real-time",
            "   • Konsistensi warna sepanjang print run"
        ]
    )
    
    # Slide 18: Teknologi Ramah Lingkungan
    add_content_slide(
        prs,
        "Inovasi Ramah Lingkungan",
        [
            "🌱 SOLVENTLESS INKS:",
            "   • Tinta tanpa pelarut berbahaya",
            "   • Tinta berbasis air dan UV-curable",
            "",
            "♻️ DAUR ULANG:",
            "   • Silinder tembaga dapat didaur ulang 100%",
            "   • Dapat digunakan kembali setelah re-chroming",
            "",
            "⚡ EFISIENSI ENERGI:",
            "   • Mesin modern lebih hemat energi",
            "   • Sistem pengeringan yang efisien",
            "",
            "🔄 WASTE REDUCTION:",
            "   • Sistem recovery solvent",
            "   • Minimalisasi limbah tinta"
        ]
    )
    
    # Slide 19: Pertimbangan Lingkungan
    add_two_column_slide(
        prs,
        "Aspek Keberlanjutan",
        [
            "⚠️ TANTANGAN:",
            "",
            "• Penggunaan solvent tradisional",
            "• Konsumsi energi tinggi",
            "• Limbah tinta dan kimia",
            "• Emisi VOC (Volatile Organic Compounds)",
            "• Penggunaan air untuk pembersihan",
            "• Limbah plat dan silinder"
        ],
        [
            "✅ SOLUSI MODERN:",
            "",
            "• Tinta berbasis air",
            "• Tinta UV-curable",
            "• Sistem recovery solvent",
            "• Mesin hemat energi",
            "• Sertifikasi ISO 14001",
            "• Daur ulang material",
            "• Optimasi proses digital"
        ]
    )
    
    # Slide 20: Tren Masa Depan
    add_content_slide(
        prs,
        "Tren Masa Depan",
        [
            "🤖 DIGITALISASI & AUTOMATION:",
            "   • Integrasi dengan workflow digital penuh",
            "   • AI untuk quality control dan optimasi proses",
            "",
            "🌍 SUSTAINABLE PRINTING:",
            "   • Fokus pada tinta dan proses ramah lingkungan",
            "   • Pengurangan jejak karbon",
            "",
            "📱 SMART PACKAGING:",
            "   • Rotogravure untuk kemasan dengan fitur interaktif",
            "   • Integrasi NFC dan QR codes",
            "",
            "🔬 NANO-TECHNOLOGY:",
            "   • Penggunaan nano-particles untuk efek khusus",
            "   • Fitur keamanan tingkat lanjut"
        ]
    )
    
    # Slide 21: Hybrid Solutions
    add_content_slide(
        prs,
        "Hybrid Printing Solutions",
        [
            "🔀 KOMBINASI TEKNOLOGI:",
            "   • Rotogravure + Digital printing",
            "   • Intaglio + Offset untuk keamanan maksimal",
            "   • Flexo + Rotogravure untuk efisiensi",
            "",
            "💡 KEUNTUNGAN HYBRID:",
            "   • Fleksibilitas tinggi",
            "   • Kualitas optimal",
            "   • Efisiensi biaya",
            "   • Personalisasi dengan volume tinggi",
            "",
            "🎯 APLIKASI:",
            "   • Kemasan dengan variabel data",
            "   • Dokumen keamanan dengan personalisasi",
            "   • Label premium dengan nomor seri"
        ]
    )
    
    # Slide 22: Studi Kasus - Uang Kertas
    add_content_slide(
        prs,
        "Studi Kasus: Pencetakan Uang Kertas",
        [
            "💵 PROSES MULTI-LAYER:",
            "   • Kombinasi offset, intaglio, dan screen printing",
            "   • Setiap layer menambah fitur keamanan",
            "",
            "🔒 FITUR KEAMANAN INTAGLIO:",
            "   • Portrait dengan detail tinggi",
            "   • Tactile effect pada angka nominal",
            "   • Microprinting di berbagai area",
            "   • Fine line patterns yang kompleks",
            "",
            "✅ HASIL:",
            "   • Dokumen yang sangat sulit dipalsukan",
            "   • Kualitas yang konsisten",
            "   • Tahan lama dalam sirkulasi",
            "   • Dapat diverifikasi dengan mudah"
        ]
    )
    
    # Slide 23: Studi Kasus - Kemasan Premium
    add_content_slide(
        prs,
        "Studi Kasus: Kemasan Premium",
        [
            "📦 ROTOGRAVURE UNTUK KEMASAN:",
            "   • Kemasan makanan dengan fotografi berkualitas tinggi",
            "   • Reproduksi warna yang akurat dan konsisten",
            "",
            "🎨 KEUNGGULAN:",
            "   • Gradasi warna halus untuk gambar produk",
            "   • Konsistensi warna sepanjang jutaan unit",
            "   • Cetak pada berbagai material (foil, plastik, kertas)",
            "   • Kecepatan produksi tinggi",
            "",
            "💼 NILAI BISNIS:",
            "   • Meningkatkan daya tarik produk di rak",
            "   • Brand consistency yang sempurna",
            "   • Efisiensi biaya untuk volume besar",
            "   • Kualitas premium yang membedakan dari kompetitor"
        ]
    )
    
    # Slide 24: Tips Memilih Teknik Cetak
    add_two_column_slide(
        prs,
        "Kapan Menggunakan Cetak Dalam?",
        [
            "✅ PILIH INTAGLIO JIKA:",
            "",
            "• Memerlukan keamanan tinggi",
            "• Kualitas premium mutlak",
            "• Detail sangat tajam",
            "• Tactile effect diperlukan",
            "• Dokumen penting/berharga",
            "• Budget memadai",
            "• Volume menengah-tinggi"
        ],
        [
            "✅ PILIH ROTOGRAVURE JIKA:",
            "",
            "• Volume sangat besar (jutaan)",
            "• Kualitas gambar tinggi",
            "• Konsistensi warna penting",
            "• Fotografi berkualitas tinggi",
            "• Kemasan fleksibel",
            "• Print run panjang",
            "• ROI jangka panjang"
        ]
    )
    
    # Slide 25: Kesimpulan
    add_content_slide(
        prs,
        "Kesimpulan",
        [
            "📌 Cetak dalam (intaglio) adalah teknik percetakan berkualitas tertinggi dengan sejarah panjang",
            "",
            "🔒 Intaglio tradisional tetap penting untuk aplikasi keamanan dan karya seni",
            "",
            "🚀 Rotogravure adalah solusi ideal untuk produksi massal berkualitas tinggi",
            "",
            "🌱 Teknologi terus berkembang dengan fokus pada efisiensi dan keberlanjutan",
            "",
            "💎 Kombinasi kualitas superior dan fitur keamanan menjadikannya pilihan utama",
            "",
            "🔮 Masa depan cetak dalam akan terintegrasi dengan teknologi digital modern"
        ]
    )
    
    # Slide 26: Referensi & Sumber
    add_content_slide(
        prs,
        "Referensi & Sumber Belajar",
        [
            "📚 BUKU & PUBLIKASI:",
            "   • 'The Complete Guide to Prints and Printmaking' - John Dawson",
            "   • 'Gravure: Process and Technology' - GATF",
            "",
            "🌐 ORGANISASI INDUSTRI:",
            "   • European Rotogravure Association (ERA)",
            "   • Gravure Association of the Americas (GAA)",
            "",
            "🎓 PELATIHAN:",
            "   • Technical Association of the Graphic Arts (TAGA)",
            "   • Printing Industries of America",
            "",
            "🔬 JURNAL ILMIAH:",
            "   • Journal of Print and Media Technology Research"
        ]
    )
    
    # Slide 27: Terima Kasih
    add_title_slide(
        prs,
        "TERIMA KASIH",
        "Pertanyaan & Diskusi\n\nSemoga presentasi ini bermanfaat!"
    )
    
    # Save presentation
    output_file = "/vercel/sandbox/Cetak_Dalam_Intaglio_Rotogravure_Lengkap.pptx"
    prs.save(output_file)
    print(f"✓ Presentasi berhasil dibuat: {output_file}")
    return output_file

if __name__ == "__main__":
    print("=" * 70)
    print("MEMBUAT PRESENTASI POWERPOINT TENTANG CETAK DALAM")
    print("=" * 70)
    print()
    
    output_file = create_presentation()
    
    print()
    print("=" * 70)
    print("✅ PRESENTASI SELESAI DIBUAT!")
    print("=" * 70)
    print(f"\n📁 File: {output_file}")
    print("\n📊 RINGKASAN PRESENTASI:")
    print("   • 27 slide lengkap dengan ilustrasi")
    print("   • Penjelasan detail tentang Intaglio dan Rotogravure")
    print("   • Diagram proses yang jelas")
    print("   • Perbandingan dengan teknik cetak lain")
    print("   • Aplikasi praktis dan studi kasus")
    print("   • Teknologi modern dan tren masa depan")
    print("   • Aspek keamanan dan keberlanjutan")
    print("   • Tips memilih teknik cetak yang tepat")
    print("\n🎨 FITUR VISUAL:")
    print("   • Gambar ilustrasi untuk setiap konsep penting")
    print("   • Diagram proses step-by-step")
    print("   • Layout variatif (teks, gambar, dua kolom)")
    print("   • Warna dan desain yang menarik")
    print("\n✨ Presentasi siap digunakan untuk pembelajaran atau presentasi profesional!")
    print("=" * 70)
