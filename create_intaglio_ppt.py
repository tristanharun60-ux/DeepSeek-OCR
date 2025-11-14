#!/usr/bin/env python3
"""
Script untuk membuat presentasi PowerPoint tentang Cetak Dalam (Intaglio dan Rotogravure)
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
import requests
from io import BytesIO
from PIL import Image
import os

def download_image(url, filename):
    """Download gambar dari URL"""
    try:
        response = requests.get(url, timeout=10)
        if response.status_code == 200:
            with open(filename, 'wb') as f:
                f.write(response.content)
            return True
    except Exception as e:
        print(f"Error downloading {url}: {e}")
    return False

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
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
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
    title_frame.paragraphs[0].font.size = Pt(32)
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
        p.font.size = Pt(18)
        p.space_after = Pt(12)
    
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
    title_frame.paragraphs[0].font.size = Pt(32)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    title_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
    
    # Add image if exists
    if os.path.exists(image_path):
        left = Inches(1.5)
        top = Inches(1.5)
        width = Inches(7)
        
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
        caption_frame.paragraphs[0].font.size = Pt(14)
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
    title_frame.paragraphs[0].font.size = Pt(32)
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
        p.font.size = Pt(16)
        p.space_after = Pt(10)
    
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
        p.font.size = Pt(16)
        p.space_after = Pt(10)
    
    return slide

def create_presentation():
    """Buat presentasi lengkap"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Slide 1: Judul
    add_title_slide(
        prs,
        "CETAK DALAM",
        "Intaglio & Rotogravure\nTeknik Percetakan Berkualitas Tinggi"
    )
    
    # Slide 2: Pendahuluan
    add_content_slide(
        prs,
        "Apa itu Cetak Dalam?",
        [
            "Cetak dalam (intaglio) adalah teknik percetakan di mana gambar atau teks dicetak dari permukaan yang terukir atau terpahat",
            "Tinta diaplikasikan ke seluruh permukaan, kemudian diseka sehingga hanya tersisa di bagian yang terukir",
            "Teknik ini menghasilkan kualitas cetak yang sangat tinggi dengan detail yang tajam",
            "Digunakan untuk mencetak uang kertas, perangko, sertifikat, dan karya seni berkualitas tinggi",
            "Dua metode utama: Intaglio tradisional dan Rotogravure (untuk produksi massal)"
        ]
    )
    
    # Slide 3: Sejarah Cetak Dalam
    add_content_slide(
        prs,
        "Sejarah Cetak Dalam",
        [
            "Abad ke-15: Teknik ukiran tembaga pertama kali digunakan untuk seni cetak di Eropa",
            "Abad ke-17: Berkembang menjadi metode utama untuk reproduksi karya seni",
            "1879: Karl Klietsch mengembangkan proses rotogravure modern",
            "Awal abad ke-20: Rotogravure menjadi populer untuk majalah dan katalog",
            "Saat ini: Masih digunakan untuk aplikasi keamanan dan cetak berkualitas tinggi"
        ]
    )
    
    # Slide 4: Prinsip Dasar Intaglio
    add_content_slide(
        prs,
        "Prinsip Dasar Intaglio",
        [
            "1. Persiapan Plat: Permukaan logam (biasanya tembaga atau seng) diukir atau dietsa",
            "2. Aplikasi Tinta: Tinta diaplikasikan ke seluruh permukaan plat",
            "3. Penyekaan (Wiping): Permukaan dibersihkan, tinta hanya tersisa di bagian yang terukir",
            "4. Pencetakan: Kertas lembab ditekan dengan tekanan tinggi ke plat",
            "5. Hasil: Tinta ditransfer dari ukiran ke kertas, menghasilkan gambar yang tajam"
        ]
    )
    
    # Slide 5: Jenis-jenis Teknik Intaglio
    add_two_column_slide(
        prs,
        "Jenis-jenis Teknik Intaglio",
        [
            "ENGRAVING (Ukiran):",
            "• Menggunakan burin untuk mengukir langsung ke plat logam",
            "• Menghasilkan garis yang tajam dan presisi",
            "• Digunakan untuk uang kertas dan sertifikat",
            "",
            "ETCHING (Etsa):",
            "• Menggunakan asam untuk mengikis plat",
            "• Lebih fleksibel untuk detail artistik",
            "• Populer untuk karya seni cetak"
        ],
        [
            "DRYPOINT:",
            "• Menggunakan jarum untuk menggores plat",
            "• Menghasilkan garis yang lebih lembut",
            "• Efek artistik yang unik",
            "",
            "AQUATINT:",
            "• Teknik untuk menciptakan area bernada",
            "• Menggunakan resin dan asam",
            "• Menghasilkan efek seperti cat air"
        ]
    )
    
    # Slide 6: Rotogravure - Pengenalan
    add_content_slide(
        prs,
        "Rotogravure: Cetak Dalam Modern",
        [
            "Rotogravure adalah evolusi modern dari teknik intaglio tradisional",
            "Menggunakan silinder tembaga yang diukir dengan sel-sel kecil (cells)",
            "Cocok untuk produksi massal dengan kecepatan tinggi",
            "Kualitas gambar yang konsisten dan reproduksi warna yang sangat baik",
            "Digunakan untuk majalah, katalog, kemasan fleksibel, dan wallpaper"
        ]
    )
    
    # Slide 7: Proses Rotogravure
    add_content_slide(
        prs,
        "Proses Rotogravure",
        [
            "1. Persiapan Silinder: Silinder tembaga dilapisi dengan photoresist",
            "2. Pengukiran: Laser atau diamond stylus mengukir sel-sel ke dalam silinder",
            "3. Kedalaman Sel: Kedalaman sel menentukan jumlah tinta (tone/warna)",
            "4. Pencetakan: Silinder berputar dalam bak tinta, doctor blade menyeka kelebihan",
            "5. Transfer: Tinta dari sel ditransfer ke substrat (kertas/plastik) dengan tekanan",
            "6. Pengeringan: Tinta dikeringkan dengan udara panas atau UV"
        ]
    )
    
    # Slide 8: Keunggulan Rotogravure
    add_two_column_slide(
        prs,
        "Keunggulan & Kekurangan Rotogravure",
        [
            "KEUNGGULAN:",
            "• Kualitas gambar sangat tinggi",
            "• Reproduksi warna yang konsisten",
            "• Cocok untuk produksi volume besar",
            "• Dapat mencetak pada berbagai substrat",
            "• Tahan lama (silinder bisa digunakan jutaan kali)",
            "• Kecepatan cetak sangat tinggi"
        ],
        [
            "KEKURANGAN:",
            "• Biaya setup awal sangat tinggi",
            "• Tidak ekonomis untuk print run kecil",
            "• Waktu persiapan silinder cukup lama",
            "• Perubahan desain memerlukan silinder baru",
            "• Memerlukan operator yang terampil",
            "• Penggunaan solvent yang tinggi"
        ]
    )
    
    # Slide 9: Aplikasi Intaglio
    add_content_slide(
        prs,
        "Aplikasi Intaglio Tradisional",
        [
            "Uang Kertas: Fitur keamanan utama pada mata uang di seluruh dunia",
            "Perangko: Kualitas tinggi dan detail yang tajam",
            "Sertifikat & Dokumen Penting: Surat saham, obligasi, ijazah",
            "Karya Seni: Reproduksi lukisan dan cetakan artistik",
            "Kartu Undangan Mewah: Undangan pernikahan dan acara formal",
            "Paspor & Dokumen Identitas: Fitur keamanan anti-pemalsuan"
        ]
    )
    
    # Slide 10: Aplikasi Rotogravure
    add_content_slide(
        prs,
        "Aplikasi Rotogravure",
        [
            "Penerbitan: Majalah berkualitas tinggi, katalog, suplemen koran",
            "Kemasan Fleksibel: Snack bags, food packaging, label",
            "Dekorasi: Wallpaper, laminasi furnitur, flooring",
            "Produk Tembakau: Bungkus rokok dengan kualitas cetak tinggi",
            "Gift Wrap: Kertas kado dengan desain kompleks",
            "Transfer Printing: Untuk tekstil dan keramik"
        ]
    )
    
    # Slide 11: Perbandingan dengan Teknik Lain
    add_two_column_slide(
        prs,
        "Perbandingan dengan Teknik Cetak Lain",
        [
            "VS OFFSET (Lithography):",
            "• Intaglio: Kualitas lebih tinggi, biaya setup lebih mahal",
            "• Offset: Lebih ekonomis untuk medium run",
            "• Intaglio: Lebih baik untuk gradasi halus",
            "",
            "VS FLEXOGRAPHY:",
            "• Rotogravure: Kualitas gambar superior",
            "• Flexo: Lebih cepat setup, lebih ekonomis",
            "• Rotogravure: Lebih baik untuk fotografi"
        ],
        [
            "VS DIGITAL PRINTING:",
            "• Digital: Tidak ada setup cost, cocok untuk short run",
            "• Intaglio/Roto: Lebih ekonomis untuk volume besar",
            "• Digital: Lebih fleksibel untuk variasi",
            "",
            "VS SCREEN PRINTING:",
            "• Screen: Lapisan tinta lebih tebal",
            "• Intaglio: Detail lebih tajam",
            "• Screen: Lebih baik untuk warna solid"
        ]
    )
    
    # Slide 12: Teknologi Modern
    add_content_slide(
        prs,
        "Teknologi Modern dalam Cetak Dalam",
        [
            "Laser Engraving: Pengukiran silinder dengan presisi tinggi menggunakan laser",
            "Electromechanical Engraving: Diamond stylus yang dikontrol komputer",
            "Direct Laser Imaging: Transfer gambar langsung ke silinder tanpa film",
            "Automated Color Management: Sistem kontrol warna otomatis",
            "Solventless Inks: Tinta ramah lingkungan tanpa pelarut",
            "Hybrid Systems: Kombinasi rotogravure dengan teknologi digital"
        ]
    )
    
    # Slide 13: Aspek Keamanan
    add_content_slide(
        prs,
        "Fitur Keamanan Intaglio",
        [
            "Tactile Effect: Tinta yang terangkat dapat dirasakan dengan sentuhan",
            "Microprinting: Teks sangat kecil yang sulit dipalsukan",
            "Fine Line Patterns: Garis-garis halus yang presisi",
            "Latent Images: Gambar tersembunyi yang terlihat dari sudut tertentu",
            "Intaglio Overprinting: Kombinasi warna yang kompleks",
            "Sulit Dipalsukan: Memerlukan peralatan dan keahlian khusus"
        ]
    )
    
    # Slide 14: Pertimbangan Lingkungan
    add_content_slide(
        prs,
        "Pertimbangan Lingkungan",
        [
            "Tantangan: Penggunaan solvent berbasis minyak dalam tinta tradisional",
            "Solusi Modern: Pengembangan tinta berbasis air dan UV-curable",
            "Daur Ulang: Silinder tembaga dapat didaur ulang dan digunakan kembali",
            "Efisiensi Energi: Mesin modern lebih hemat energi",
            "Waste Reduction: Sistem recovery solvent untuk mengurangi limbah",
            "Sertifikasi: Standar lingkungan seperti ISO 14001"
        ]
    )
    
    # Slide 15: Tren Masa Depan
    add_content_slide(
        prs,
        "Tren Masa Depan",
        [
            "Digitalisasi: Integrasi dengan workflow digital dan automation",
            "Sustainable Printing: Fokus pada tinta dan proses ramah lingkungan",
            "Smart Packaging: Rotogravure untuk kemasan dengan fitur interaktif",
            "Nano-technology: Penggunaan nano-particles untuk efek khusus",
            "AI & Machine Learning: Optimasi proses dan quality control otomatis",
            "Hybrid Solutions: Kombinasi dengan teknologi cetak digital"
        ]
    )
    
    # Slide 16: Kesimpulan
    add_content_slide(
        prs,
        "Kesimpulan",
        [
            "Cetak dalam (intaglio) adalah teknik percetakan berkualitas tinggi dengan sejarah panjang",
            "Intaglio tradisional tetap penting untuk aplikasi keamanan dan seni",
            "Rotogravure adalah solusi ideal untuk produksi massal berkualitas tinggi",
            "Teknologi terus berkembang dengan fokus pada efisiensi dan keberlanjutan",
            "Kombinasi kualitas superior dan fitur keamanan menjadikannya pilihan utama",
            "Masa depan cetak dalam akan terintegrasi dengan teknologi digital modern"
        ]
    )
    
    # Slide 17: Terima Kasih
    add_title_slide(
        prs,
        "TERIMA KASIH",
        "Pertanyaan?"
    )
    
    # Save presentation
    output_file = "/vercel/sandbox/Cetak_Dalam_Intaglio_Rotogravure.pptx"
    prs.save(output_file)
    print(f"✓ Presentasi berhasil dibuat: {output_file}")
    return output_file

if __name__ == "__main__":
    print("Membuat presentasi PowerPoint tentang Cetak Dalam...")
    print("=" * 60)
    
    output_file = create_presentation()
    
    print("=" * 60)
    print(f"Presentasi selesai dibuat!")
    print(f"File: {output_file}")
    print("\nPresentasi mencakup:")
    print("- 17 slide lengkap")
    print("- Penjelasan detail tentang Intaglio dan Rotogravure")
    print("- Sejarah, prinsip dasar, dan aplikasi")
    print("- Perbandingan dengan teknik cetak lain")
    print("- Teknologi modern dan tren masa depan")
