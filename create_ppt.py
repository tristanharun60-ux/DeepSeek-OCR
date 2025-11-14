import requests
from pptx import Presentation
from pptx.util import Inches
import os

# Function to download image
def download_image(url, filename):
    response = requests.get(url)
    with open(filename, 'wb') as f:
        f.write(response.content)

# Create presentation
prs = Presentation()

# Title slide
title_slide_layout = prs.slide_layouts[0]
slide = prs.slides.add_slide(title_slide_layout)
title = slide.shapes.title
subtitle = slide.placeholders[1]
title.text = "Cetak Dalam: Intaglio dan Rotogravure"
subtitle.text = "Presentasi Lengkap dengan Penjelasan dan Foto"

# Intaglio History
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]
title_shape.text = 'Intaglio: Sejarah'
tf = body_shape.text_frame
tf.text = 'Intaglio printing adalah teknik cetak di mana gambar diukir ke dalam permukaan dan tinta dipegang di area yang terukir. Berasal dari Eropa setelah pengembangan teknik woodcut. Contoh awal dari akhir abad ke-15, termasuk kartu bermain Jerman yang tidak bertanggal. Berevolusi dari praktik tukang emas mengukir logam. Pada abad ke-15, teknik seperti engraving, drypoint, dan etching (ditemukan oleh Housebook Master dan Daniel Hopfer) digunakan secara luas untuk gambar religius dan sekuler. Intaglio mendominasi printmaking hingga pertengahan abad ke-19, dengan woodcut menurun sekitar 1550. Pada abad ke-19, Karel Klíč memperkenalkan photogravure, menggabungkan intaglio dengan fotografi untuk mereproduksi gambar dalam buku dan album. Pada 1940-an-1950-an, Gualtiero Giori maju intaglio untuk aplikasi keamanan tinggi seperti uang kertas menggunakan mesin cetak multi-warna. Hari ini, tetap menjadi teknik artistik yang berharga, meskipun sebagian besar digantikan oleh metode cetak modern untuk penggunaan komersial.'

# Download and add image for Intaglio History
download_image('https://upload.wikimedia.org/wikipedia/commons/5/5e/Las_tres_Parcas%2C_Hendrick_Goltzius.jpg', 'intaglio_history.jpg')
slide.shapes.add_picture('intaglio_history.jpg', Inches(5), Inches(2), Inches(4), Inches(3))

# Intaglio Process
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]
title_shape.text = 'Intaglio: Proses'
tf = body_shape.text_frame
tf.text = 'Intaglio melibatkan pembuatan area yang terukir pada pelat logam yang menahan tinta, yang kemudian ditransfer ke kertas di bawah tekanan. Langkah-langkah umum adalah: 1. Persiapan: Pelat logam (biasanya tembaga atau seng) dilapisi dengan ground tahan asam. 2. Ukiran: Gambar dipotong ke pelat menggunakan alat seperti burin untuk engraving, jarum etching untuk etching, atau asam korosif. Dalam etching, ground digores untuk mengekspos logam, dan asam menggigit ke area yang terpapar untuk membuat lekukan. Variasi termasuk drypoint (goresan langsung), aquatint (titik-titik asam untuk nada), mezzotint (permukaan kasar untuk gradasi), dan collagraphs (bahan ditempelkan ke pelat). 3. Pembersihan: Setelah proses penggigitan, ground dihapus, dan pelat dibersihkan untuk mengungkap desain yang terukir. 4. Inking: Tinta diaplikasikan ke pelat, mengisi garis-garis yang terukir. Tinta berlebih dihapus dari permukaan datar menggunakan kain, kertas, atau tarlatan, meninggalkan tinta hanya di alur. 5. Printing: Kertas basah ditempatkan di pelat, ditutupi dengan selimut, dan ditekan di bawah tekanan tinggi menggunakan mesin cetak rolling. Tinta ditransfer dari lekukan ke kertas, menciptakan cetakan. 6. Mengulang: Proses diulang untuk setiap cetakan, meskipun pelat aus seiring waktu, membatasi edisi. Metode ini menghasilkan cetakan dengan tinta kaya, tekstur yang berdiri sedikit tinggi pada kertas.'

# Download and add image for Intaglio Process
download_image('https://upload.wikimedia.org/wikipedia/commons/5/5e/Intaglio-printmaking.JPG', 'intaglio_process.jpg')
slide.shapes.add_picture('intaglio_process.jpg', Inches(5), Inches(2), Inches(4), Inches(3))

# Intaglio Advantages and Disadvantages
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]
title_shape.text = 'Intaglio: Keuntungan dan Kerugian'
tf = body_shape.text_frame
tf.text = 'Keuntungan: Menawarkan detail luar biasa, garis halus, dan tekstur, membuatnya ideal untuk presisi artistik dan variasi tonal halus. Menghasilkan nada kontinyu yang halus, terutama dalam photogravure, yang meniru kualitas fotografi. Memberikan fitur keamanan tinggi, seperti tinta yang timbul dan desain rumit, membuatnya sulit dipalsukan (digunakan dalam uang kertas dan prangko). Serbaguna, memungkinkan kombinasi teknik (misalnya, engraving dengan etching) untuk efek kompleks. Menciptakan cetakan berkualitas tinggi dan tahan lama dengan sentuhan embossed yang khas. Kerugian: Sangat intensif tenaga kerja dan memakan waktu, memerlukan keterampilan kerajinan dan proses manual. Terbatas pada edisi kecil karena aus pelat dan degradasi setelah penggunaan berulang. Memerlukan peralatan khusus, bahan (misalnya, asam, mesin cetak), dan lingkungan terkendali, meningkatkan biaya. Tidak cocok untuk produksi massal dibandingkan metode yang lebih cepat seperti offset atau digital. Melibatkan bahan berbahaya, seperti asam, menimbulkan risiko keselamatan.'

# Download and add image for Intaglio Adv/Disadv
download_image('https://upload.wikimedia.org/wikipedia/commons/5/5e/Krause_Intaglio_Printing_Press.jpg', 'intaglio_press.jpg')
slide.shapes.add_picture('intaglio_press.jpg', Inches(5), Inches(2), Inches(4), Inches(3))

# Intaglio Applications and Examples
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]
title_shape.text = 'Intaglio: Aplikasi dan Contoh'
tf = body_shape.text_frame
tf.text = 'Aplikasi: Printmaking artistik, termasuk etching, engraving, dan cetakan edisi terbatas seni rupa. Ilustrasi dan cetakan populer hingga abad ke-19, seperti ikon religius dan gambar sekuler. Cetak keamanan untuk uang kertas, paspor, prangko pos, dan sertifikat, di mana anti-pemalsuan penting. Photogravure untuk reproduksi fotografi dalam buku, album, dan portofolio seni. Kadang-kadang ditiru dalam item modern seperti undangan pernikahan embossed atau kertas surat dekoratif. Contoh: Seniman: Albrecht Dürer (misalnya, "Melencolia I"), Rembrandt, Francisco Goya, Pablo Picasso, M.C. Escher, Käthe Kollwitz, William Blake, Jasper Johns, dan Hendrick Goltzius (misalnya, "The Three Fates"). Produk: Uang kertas forint Hongaria, prangko pos Prancis, kartu bermain Jerman abad ke-15, dan album photogravure abad ke-19.'

# Download and add image for Intaglio Apps/Examples
download_image('https://upload.wikimedia.org/wikipedia/commons/5/5e/Las_tres_Parcas%2C_Hendrick_Goltzius.jpg', 'intaglio_example.jpg')
slide.shapes.add_picture('intaglio_example.jpg', Inches(5), Inches(2), Inches(4), Inches(3))

# Rotogravure History
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]
title_shape.text = 'Rotogravure: Sejarah'
tf = body_shape.text_frame
tf.text = 'Rotogravure, juga dikenal sebagai gravure, adalah proses cetak intaglio di mana gambar diukir ke silinder berputar untuk cetak rotary berkecepatan tinggi. Berkembang pada abad ke-19 dengan kemajuan fotografi yang memungkinkan pelat foto-mekanis. Henry Fox Talbot mereferensikan penggunaan tekstil untuk half-tone pada 1852, dan paten Prancis pada 1860 menggambarkan mesin cetak gravure reel-fed. Pada 1895, Karel Klič dan Samuel Fawcett mendirikan Rembrandt Intaglio Printing Company di Lancaster, memproduksi cetakan seni, dan pada 1906, mereka memasarkan cetakan gravure multi-warna pertama. Pada 1912, digunakan untuk suplemen surat kabar (misalnya, The Illustrated London News dan Der Weltspiegel) dan prangko pos Bavaria. Mendapat popularitas untuk fitur foto surat kabar dan direferensikan dalam karya budaya seperti lagu Irving Berlin "Easter Parade" dan "Hooray for Hollywood." Ringo Starr merilis album berjudul *Ringo\'s Rotogravure* pada 1976. Hari ini, digunakan dalam elektronik cetak di samping teknik lain, meskipun dominasi komersialnya telah berkurang dengan metode digital.'

# Download and add image for Rotogravure History
download_image('https://upload.wikimedia.org/wikipedia/commons/5/5e/Apparaat_voor_het_maken_van_rotogravures_Tour_%C3%A0_polir_pour_cylindres_de_rotogravure_%28titel_op_object%29%2C_RP-F-2001-7-419-72.jpg', 'rotogravure_history.jpg')
slide.shapes.add_picture('rotogravure_history.jpg', Inches(5), Inches(2), Inches(4), Inches(3))

# Rotogravure Process
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]
title_shape.text = 'Rotogravure: Proses'
tf = body_shape.text_frame
tf.text = 'Rotogravure menggunakan mesin cetak rotary dengan silinder yang terukir untuk mentransfer tinta dari sel yang terukir ke substrat. Dapat langsung (tinta ditransfer langsung ke substrat) atau tidak langsung (melalui roller transfer). Komponen utama termasuk silinder terukir, fountain tinta, doctor blade, roller impresi, dan dryer. Langkah-langkahnya: 1. Ukiran Silinder: Silinder baja dilapisi tembaga (atau keramik) diukir menggunakan laser, alat berlian, atau etching kimia. Sel bervariasi dalam ukuran dan kedalaman untuk intensitas warna. Resist melindungi area non-gambar selama etching, kemudian dihilangkan, dan silinder dilapisi kromium. 2. Inking: Silinder berputar dan tenggelam dalam fountain tinta, mengisi sel yang terukir. 3. Penghapusan Tinta: Doctor blade menggores tinta berlebih dari permukaan non-terukir, meninggalkan tinta hanya di sel. 4. Transfer: Substrat (kertas atau film web) kontak dengan silinder melalui roller impresi. Tinta ditransfer ke substrat melalui tegangan permukaan. Untuk gravure tidak langsung, tinta pertama ditransfer ke roller selimut. 5. Pengeringan: Substrat melewati dryer untuk mengatur tinta sebelum unit warna berikutnya (biasanya CMYK untuk cetak full-color). 6. Mengulang: Proses berulang pada kecepatan tinggi (misalnya, 45 ft/s) untuk cetak web kontinyu. Mesin dapat mencetak pada gulungan lebar, menghasilkan jutaan impresi per jam.'

# Download and add image for Rotogravure Process
download_image('https://upload.wikimedia.org/wikipedia/commons/2/2a/Rotogravure_PrintUnit.jpg', 'rotogravure_process.jpg')
slide.shapes.add_picture('rotogravure_process.jpg', Inches(5), Inches(2), Inches(4), Inches(3))

# Rotogravure Advantages and Disadvantages
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]
title_shape.text = 'Rotogravure: Keuntungan dan Kerugian'
tf = body_shape.text_frame
tf.text = 'Keuntungan: Mampu mencetak pada film tipis (misalnya, polyester, polypropylene, nilon, polyethylene, 10-30 μm tebal), memungkinkan kemasan fleksibel. Silinder tahan lama memungkinkan run volume tinggi tanpa degradasi signifikan, memastikan kualitas konsisten. Memberikan reproduksi gambar luar biasa dengan rentang densitas lebar (dari cahaya ke bayangan), ideal untuk seni rupa, fotografi, dan grafis detail. Biaya per unit rendah untuk run cetak besar, membuatnya ekonomis untuk produksi massal. Output konsisten untuk aplikasi industri, dengan nada halus dan fidelitas tinggi. Kerugian: Biaya setup awal tinggi, memerlukan investasi signifikan dalam peralatan dan silinder; profitabilitas sering membutuhkan ratusan ribu salinan. Penampilan rasterized dalam garis dan teks (titik-titik terlihat jika tidak dioptimalkan), yang dapat mengurangi detail halus. Waktu lead panjang karena persiapan silinder offsite dan ukiran. Menggunakan kromium heksavalen dalam pelapisan, zat karsinogen yang diatur oleh OSHA, menimbulkan risiko lingkungan dan kesehatan. Kurang fleksibel untuk run pendek atau data variabel dibandingkan cetak digital.'

# Download and add image for Rotogravure Adv/Disadv
download_image('https://upload.wikimedia.org/wikipedia/commons/6/6a/Rotogravure.svg', 'rotogravure_diagram.jpg')
slide.shapes.add_picture('rotogravure_diagram.jpg', Inches(5), Inches(2), Inches(4), Inches(3))

# Rotogravure Applications and Examples
slide = prs.slides.add_slide(prs.slide_layouts[1])
shapes = slide.shapes
title_shape = shapes.title
body_shape = shapes.placeholders[1]
title_shape.text = 'Rotogravure: Aplikasi dan Contoh'
tf = body_shape.text_frame
tf.text = 'Aplikasi: Cetak komersial volume tinggi di mana kualitas dan konsistensi diutamakan, seperti majalah (run lebih dari 1 juta salinan), kartu pos, dan katalog pesanan surat. Kemasan untuk karton/kotak bergelombang, film fleksibel (misalnya, polyethylene, polypropylene, polyester, BOPP), label, dan vinyl flooring. Sisipan iklan akhir pekan surat kabar dan laminat wallpaper/furniture. Cetak keamanan untuk prangko dan item bernilai tinggi, meskipun kurang umum sekarang. Elektronik cetak dan penggunaan industri khusus. Contoh: Majalah seperti National Geographic atau Time (penggunaan historis untuk spread foto). Kemasan produk untuk makanan, minuman, dan barang konsumen (misalnya, kotak sereal, bungkus plastik). Kartu pos dan katalog dari awal abad ke-20. Prangko pos Bavaria dari 1912. Vinyl flooring dan laminat dalam dekorasi rumah.'

# Download and add image for Rotogravure Apps/Examples
download_image('https://upload.wikimedia.org/wikipedia/commons/5/5e/Fotothek_df_ps_0002179_Arbeitende_%5E_sonstige_Industrie.jpg', 'rotogravure_example.jpg')
slide.shapes.add_picture('rotogravure_example.jpg', Inches(5), Inches(2), Inches(4), Inches(3))

# Save the presentation
prs.save('Cetak_Dalam_PPT.pptx')

# Clean up downloaded images
for file in ['intaglio_history.jpg', 'intaglio_process.jpg', 'intaglio_press.jpg', 'intaglio_example.jpg', 'rotogravure_history.jpg', 'rotogravure_process.jpg', 'rotogravure_diagram.jpg', 'rotogravure_example.jpg']:
    if os.path.exists(file):
        os.remove(file)