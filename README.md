# 🚀 FormatFlow: Smart Academic Word Add-in

**FormatFlow** adalah ekstensi (Add-in) Microsoft Word berbasis AI yang dirancang untuk membantu mahasiswa, dosen, dan penulis akademis menyusun dokumen ilmiah dengan format yang sempurna secara otomatis.

Dibangun dengan **React**, **Fluent UI**, dan **TypeScript**, aplikasi ini menjembatani output AI (ChatGPT/Gemini) ke dalam Microsoft Word dengan styling yang ketat (Times New Roman, Hitam, Heading Standar Indonesia).

![FormatFlow Banner](assets/screenshot-demo.png) 
*(Jangan lupa upload screenshot aplikasi di sini nanti)*

## ✨ Fitur Unggulan (V11)

### 🧠 1. Perencana Cerdas (Smart Planner)
* **Smart Templates:** Pilih jenis dokumen (Jurnal Ilmiah, Laporan Magang, Skripsi), dan instruksi AI akan menyesuaikan otomatis.
* **Auto-Citation Style:** Dukungan format sitasi otomatis (IEEE, APA 7th, Harvard, dll).
* **Deep Dive Method:** Memaksa AI membuat konten mendalam dengan sub-bab bertingkat, bukan sekadar kulit luar.
* **Auto-Save:** Formulir tidak akan hilang jika panel tertutup tidak sengaja.

### 📝 2. Editor & Render Engine
* **Markdown to Word:** Mengubah teks Markdown menjadi format Word native (Heading, Bold, List, Italic) dengan satu klik.
* **Academic Styling:** Otomatis memaksa font **Times New Roman**, warna **Hitam**, dan Judul Bab **Rata Tengah (Center)**.
* **Image Drag & Drop:** Sistem manajemen gambar canggih. Cukup drag file gambar ke panel untuk mengganti placeholder dalam dokumen.

### 🛠️ 3. Alat Bantu (Tools)
* **AI Rephrase:** Perbaiki grammar atau akademiskan kalimat yang kaku langsung di dalam Word.
* **Selection Replacer:** Timpa teks yang diblok di Word dengan hasil perbaikan AI secara instan.

## 💻 Teknologi yang Digunakan

* **Frontend:** React, TypeScript, Fluent UI v9 (Microsoft Design System).
* **Core Logic:** Office.js API.
* **Utilities:** Showdown (Markdown Converter), Regex Parsing.
* **State Management:** React Hooks + LocalStorage.

## 🚀 Cara Menjalankan (Installation)

Jika Anda ingin mencoba menjalankan project ini di komputer Anda:

1.  **Prerequisites:** Pastikan sudah install [Node.js](https://nodejs.org/) (Versi LTS).
2.  **Clone Repo:**
    ```bash
    git clone [https://github.com/naansa-naufalsaputra/FormatFlow.git](https://github.com/naansa-naufalsaputra/FormatFlow.git)
    cd FormatFlow
    ```
3.  **Install Dependencies:**
    ```bash
    npm install
    ```
4.  **Jalankan:**
    ```bash
    npm start
    ```
    Microsoft Word akan otomatis terbuka dengan Add-in di sebelah kanan.

## 📸 Screenshots

| Tab Perencana | Tab Editor | Tab Alat |
| :---: | :---: | :---: |
| ![Planner](assets/planner.png) | ![Editor](assets/editor.png) | ![Tools](assets/tools.png) |

## 🤝 Kontribusi

Proyek ini dikembangkan oleh **Naufal Saputra**. Silakan fork dan pull request jika ada ide fitur baru!

License: MIT
