import * as React from "react";
import {
  Button,
  Textarea,
  Title1,
  Title3,
  Subtitle2,
  Card,
  CardHeader,
  Input,
  Label,
  Dropdown,
  Option,
  TabList,
  Tab,
  SelectTabData,
  Checkbox,
  makeStyles,
  shorthands,
  tokens,
  useId,
} from "@fluentui/react-components";
import type { DropdownProps } from "@fluentui/react-components";
import {
  ClipboardTaskRegular,
  DocumentTextRegular,
  ImageMultipleRegular,
  WrenchRegular,
  TextGrammarArrowRightRegular,
  DeleteRegular,
} from "@fluentui/react-icons";
import showdown from "showdown";

/* global Word, console, navigator, FileReader, localStorage */

const useStyles = makeStyles({
  root: {
    display: "flex",
    flexDirection: "column",
    ...shorthands.gap("20px"),
    ...shorthands.padding("24px"),
    backgroundColor: tokens.colorNeutralBackground2,
    minHeight: "100vh",
  },
  appTitle: {
    marginBottom: "8px",
    color: tokens.colorBrandForeground1,
    textAlign: "center",
  },
  tabList: {
    marginBottom: "16px",
  },
  card: {
    display: "flex",
    flexDirection: "column",
    ...shorthands.gap("16px"),
    ...shorthands.padding("20px"),
    boxShadow: tokens.shadow4, // Soft shadow
    borderRadius: tokens.borderRadiusLarge,
    backgroundColor: tokens.colorNeutralBackground1,
  },
  cardHeaderWithAction: {
    display: "flex",
    justifyContent: "space-between",
    alignItems: "flex-start",
  },
  inputGroup: {
    display: "flex",
    flexDirection: "column",
    ...shorthands.gap("6px"),
  },
  textareaInput: {
    minHeight: "80px",
  },
  // Pro Code Editor Style
  editorArea: {
    minHeight: "500px",
    width: "100%",
    resize: "vertical",
    fontFamily: "'Consolas', 'Monaco', monospace",
    backgroundColor: "#f3f2f1", // Light gray
    ...shorthands.border("1px", "solid", "#d1d1d1"),
    ...shorthands.padding("15px"),
  },
  dropZoneContainer: {
    display: "flex",
    flexDirection: "column",
    ...shorthands.gap("12px"),
    marginTop: "8px",
  },
  dropZone: {
    ...shorthands.border("2px", "dashed", tokens.colorBrandBackground),
    ...shorthands.padding("24px"),
    textAlign: "center",
    backgroundColor: tokens.colorNeutralBackground2,
    cursor: "pointer",
    borderRadius: tokens.borderRadiusMedium,
    transition: "background-color 0.2s",
    ":hover": {
      backgroundColor: tokens.colorNeutralBackground1Hover,
    },
  },
  iconLarge: {
    fontSize: "24px",
    color: tokens.colorBrandForeground1,
  },
});

interface PendingImage {
  id: string; // The Tag for ContentControl
  label: string;
}

const TEMPLATE_JURNAL = "Jurnal Ilmiah (Default)";
const TEMPLATE_LAPORAN = "Laporan Magang/KP";
const TEMPLATE_PROPOSAL = "Proposal Skripsi";
const TEMPLATE_BLOG = "Artikel Blog SEO";
const TEMPLATE_ESAI = "Esai Argumentatif";

const App = () => {
  const styles = useStyles();

  // --- State: Tab Navigation ---
  const [selectedTab, setSelectedTab] = React.useState<string>("planner");

  // --- State: Prompt Builder ---
  const [template, setTemplate] = React.useState(TEMPLATE_JURNAL);
  const [topic, setTopic] = React.useState("");
  const [detail, setDetail] = React.useState("");
  const [chapterCount, setChapterCount] = React.useState("3");
  const [style, setStyle] = React.useState("Akademis");
  const [depth, setDepth] = React.useState("Standar");
  const [citationStyle, setCitationStyle] = React.useState("APA 7th Edition");

  // Note: Checkbox for manual journal override is replaced/subsumed by Template dropdown.
  // We can keep a simplified render logic based on template if needed, 
  // but for copy prompt, the template drives the structure.

  // --- State: Render & Images ---
  const [inputText, setInputText] = React.useState<string>("");
  const [pendingImages, setPendingImages] = React.useState<PendingImage[]>([]);

  // --- State: Tools (Rephrase) ---
  const [rephraseText, setRephraseText] = React.useState("");

  // --- IDs for accessibility ---
  const templateDropdownId = useId("template-dropdown");
  const styleDropdownId = useId("style-dropdown");
  const depthDropdownId = useId("depth-dropdown");
  const citationDropdownId = useId("citation-dropdown");

  // --- Effect: Auto-Load from LocalStorage on Mount ---
  React.useEffect(() => {
    const savedTemplate = localStorage.getItem("ff_template");
    const savedTopic = localStorage.getItem("ff_topic");
    const savedDetail = localStorage.getItem("ff_detail");
    const savedInputText = localStorage.getItem("ff_inputText");

    if (savedTemplate) setTemplate(savedTemplate);
    if (savedTopic) setTopic(savedTopic);
    if (savedDetail) setDetail(savedDetail);
    if (savedInputText) setInputText(savedInputText);
  }, []);

  // --- Effect: Auto-Save to LocalStorage on Change ---
  React.useEffect(() => {
    localStorage.setItem("ff_template", template);
    localStorage.setItem("ff_topic", topic);
    localStorage.setItem("ff_detail", detail);
    localStorage.setItem("ff_inputText", inputText);
  }, [template, topic, detail, inputText]);

  // --- Handlers: Tab ---
  const onTabSelect = (_e: unknown, data: SelectTabData) => {
    setSelectedTab(data.value as string);
  };

  // --- Handlers: Prompt Builder ---
  const handleTemplateChange: DropdownProps["onOptionSelect"] = (_e, data) => {
    if (data.optionValue) {
      setTemplate(data.optionValue);
      // Optional: Set default suggestion depending on template if detail is empty
      if (!detail) {
        if (data.optionValue === TEMPLATE_LAPORAN) setDetail("Laporan kegiatan magang di [Nama Perusahaan], fokus pada bagian [Divisi/Posisi].");
        if (data.optionValue === TEMPLATE_BLOG) setDetail("Artikel SEO friendly tentang [Topik], target audiens [Audiens].");
      }
    }
  };

  const handleStyleChange: DropdownProps["onOptionSelect"] = (_e, data) => {
    if (data.optionValue) setStyle(data.optionValue);
  };

  const handleDepthChange: DropdownProps["onOptionSelect"] = (_e, data) => {
    if (data.optionValue) setDepth(data.optionValue);
  };

  const handleCitationChange: DropdownProps["onOptionSelect"] = (_e, data) => {
    if (data.optionValue) setCitationStyle(data.optionValue);
  };

  const handleResetForm = () => {
    setTopic("");
    setDetail("");
    setInputText("");
    setTemplate(TEMPLATE_JURNAL);
    // Clear Local Storage
    localStorage.removeItem("ff_topic");
    localStorage.removeItem("ff_detail");
    localStorage.removeItem("ff_inputText");
    localStorage.removeItem("ff_template");
  };

  const handleCopyPrompt = async () => {
    let structureInfo = "";

    // TEMPLATE LOGIC
    switch (template) {
      case TEMPLATE_JURNAL:
        structureInfo = `
            STRUKTUR WAJIB (Jurnal Ilmiah):
            1. Judul Utama
            2. Abstrak (Ringkas) and Keywords
            3. Pendahuluan (Latar Belakang, Tujuan)
            4. Metode Penelitian
            5. Pembahasan (Pecah menjadi ${chapterCount} Bab Utama sesuai topik)
            6. Kesimpulan
            7. Daftar Pustaka (Valid & Kredibel)
            `;
        break;
      case TEMPLATE_LAPORAN:
        structureInfo = `
            STRUKTUR WAJIB (Laporan Magang/KP):
            1. Profil Perusahaan/Instansi
            2. Tinjauan Pustaka (Teori Relevan)
            3. Pelaksanaan Kegiatan (Rutin & Proyek Khusus)
            4. Masalah & Solusi di Lapangan
            5. Penutup (Kesimpulan & Saran)
            6. Daftar Pustaka
            `;
        break;
      case TEMPLATE_PROPOSAL:
        structureInfo = `
            STRUKTUR WAJIB (Proposal Skripsi):
            1. Bab 1 Pendahuluan (Latar Belakang, Rumusan Masalah, Tujuan, Manfaat)
            2. Bab 2 Tinjauan Pustaka & Landasan Teori
            3. Bab 3 Metode Penelitian (Jenis, Data, Analisis)
            4. Daftar Pustaka Referensi
            `;
        break;
      case TEMPLATE_BLOG:
        structureInfo = `
            STRUKTUR WAJIB (Artikel Blog SEO):
            1. Catchy Title (H1)
            2. Introduction (Hook & Problem)
            3. Core Content (Subheading H2/H3 yang jelas)
            4. Conclusion & Call to Action
            `;
        break;
      case TEMPLATE_ESAI:
        structureInfo = `
            STRUKTUR WAJIB (Esai Argumentatif):
            1. Pendahuluan (dengan Thesis Statement kuat)
            2. Argumen Utama (Bukti & Analisis)
            3. Counter-Argument (Sanggahan pandangan lawan)
            4. Kesimpulan (Restate Thesis)
            `;
        break;
      default:
        structureInfo = `STRUKTUR WAJIB: Bagi materi ini menjadi tepat ${chapterCount} Bab.`;
    }

    let depthInstruction = "";
    if (depth === "Mendalam") {
      depthInstruction = "PENTING: Bahasan harus SANGAT MENDALAM. Setiap Bagian Utama WAJIB dipecah menjadi Sub-Bab detail. Jangan hanya kulit luarnya saja.";
    } else if (depth === "Ringkas") {
      depthInstruction = "Buatlah ringkas dan padat (To the point).";
    }

    const prompt = `
    Template: ${template}
    Topik: ${topic}
    Detail: ${detail}
    Gaya Bahasa: ${style}
    Kedalaman Materi: ${depth}
    Gaya Sitasi: ${citationStyle}
    
    ${structureInfo}

    ${depthInstruction}

    ATURAN FORMAT & REFERENSI: 
    - Gunakan Markdown standar. 
    - Judul Bab pakai ## (Heading 2), Sub-bab pakai ### (Heading 3).
    - Jika butuh gambar, tulis placeholder persis: {{IMG: DeskripsiSingkat}}.
    - Gunakan gaya sitasi ${citationStyle} secara ketat dan konsisten untuk semua referensi dan daftar pustaka.
    `.trim();

    try {
      await navigator.clipboard.writeText(prompt);
    } catch (err) {
      console.error("Failed to copy text: ", err);
    }
  };

  // --- Handlers: Render Logic (Showdown + Style Injection) ---
  const handleRender = async () => {
    try {
      await Word.run(async (context) => {
        const converter = new showdown.Converter();

        // A. Pre-process text to protect Image Placeholders
        const preProcessedText = inputText.replace(/{{IMG:\s*(.*?)}}/g, (_match, label) => {
          return `<p>|||IMG: ${label.trim()}|||</p>`;
        });

        // B. Convert Markdown to HTML
        let html = converter.makeHtml(preProcessedText);

        // B (Style Injection): Scientific Journal Standards
        // Headings: Center aligned, Black, Times New Roman
        const headingStyle = 'style="color:black; font-family:\'Times New Roman\'; text-align:center;"';
        // Content: Justified or Left, Black, Times New Roman
        const contentStyle = 'style="color:black; font-family:\'Times New Roman\';"';

        html = html.replace(/<h1/g, `<h1 ${headingStyle}`);
        html = html.replace(/<h2/g, `<h2 ${headingStyle}`);
        html = html.replace(/<h3/g, `<h3 ${headingStyle}`);
        html = html.replace(/<p/g, `<p ${contentStyle}`);
        html = html.replace(/<li/g, `<li ${contentStyle}`);

        // C. Insert HTML
        const body = context.document.body;
        body.insertHtml(html, Word.InsertLocation.end);

        // D. Post-process Images
        const searchResults = body.search("|||IMG: *|||", { matchWildcards: true });
        context.load(searchResults, "items");
        await context.sync();

        const newPendingImages: PendingImage[] = [];

        for (let i = 0; i < searchResults.items.length; i++) {
          const resultRange = searchResults.items[i];

          resultRange.load("text");
          await context.sync();

          const cleanText = resultRange.text.replace("|||IMG: ", "").replace("|||", "").trim();
          const tag = `img_${Date.now()}_${i}`;

          const cc = resultRange.insertContentControl();
          cc.tag = tag;
          cc.title = cleanText;
          cc.appearance = "BoundingBox";
          cc.insertText(`[DROP GAMBAR DI SINI: ${cleanText}]`, Word.InsertLocation.replace);

          newPendingImages.push({ id: tag, label: cleanText });
        }

        await context.sync();

        setPendingImages((prev) => [...prev, ...newPendingImages]);
      });
    } catch (error) {
      console.error("Error rendering to Word:", error);
    }
  };

  // --- Handlers: Tools (Rephrase) ---
  const handleRephrasePrompt = async () => {
    const prompt = "Bertindaklah sebagai editor jurnal akademik. Tulis ulang teks berikut agar lebih formal, padat, dan akademis tanpa mengubah makna aslinya:";
    try {
      await navigator.clipboard.writeText(prompt);
    } catch (err) {
      console.error("Failed to copy text: ", err);
    }
  };

  const handleApplyRephrase = async () => {
    if (!rephraseText) return;
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.insertText(rephraseText, Word.InsertLocation.replace);
        await context.sync();
        setRephraseText("");
      });
    } catch (err) {
      console.error("Failed to apply rephrase: ", err);
    }
  };

  // --- Handlers: Image Drop ---
  const handleImageDrop = async (e: React.DragEvent<HTMLDivElement>, tag: string) => {
    e.preventDefault();
    e.stopPropagation();

    const files = e.dataTransfer.files;
    if (files && files.length > 0) {
      const file = files[0];
      const reader = new FileReader();

      reader.onload = async (event) => {
        const base64Data = (event.target?.result as string).split(",")[1];

        try {
          await Word.run(async (context) => {
            const contentControls = context.document.contentControls.getByTag(tag);
            context.load(contentControls, "items");
            await context.sync();

            if (contentControls.items.length > 0) {
              const cc = contentControls.items[0];

              cc.clear();
              const picture = cc.insertInlinePictureFromBase64(base64Data, Word.InsertLocation.start);

              picture.load("width");
              await context.sync();

              picture.width = 400;
              await context.sync();
            }
          });

          setPendingImages((prev) => prev.filter((img) => img.id !== tag));

        } catch (error) {
          console.error("Error inserting image:", error);
        }
      };

      reader.readAsDataURL(file);
    }
  };

  const onDragOver = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
  };

  return (
    <div className={styles.root}>
      <Title1 className={styles.appTitle}>FormatFlow</Title1>

      <TabList
        selectedValue={selectedTab}
        onTabSelect={onTabSelect}
        className={styles.tabList}
      >
        <Tab value="planner">Perencana</Tab>
        <Tab value="editor">Editor</Tab>
        <Tab value="tools">Alat</Tab>
      </TabList>

      {/* --- TAB 1: PERENCANA --- */}
      {selectedTab === "planner" && (
        <Card className={styles.card}>
          <div className={styles.cardHeaderWithAction}>
            <CardHeader
              image={<ClipboardTaskRegular className={styles.iconLarge} />}
              header={<Title3>Siapkan Materi</Title3>}
              description={<Subtitle2>Pilih template dahulu</Subtitle2>}
            />
            {/* RESET BUTTON */}
            <Button
              appearance="subtle"
              icon={<DeleteRegular />}
              onClick={handleResetForm}
              title="Reset Form"
            />
          </div>

          {/* TEMPLATE DROPDOWN */}
          <div className={styles.inputGroup}>
            <Label id={templateDropdownId} weight="semibold">Pilih Template Dokumen</Label>
            <Dropdown
              aria-labelledby={templateDropdownId}
              value={template}
              onOptionSelect={handleTemplateChange}
            >
              <Option value={TEMPLATE_JURNAL}>{TEMPLATE_JURNAL}</Option>
              <Option value={TEMPLATE_LAPORAN}>{TEMPLATE_LAPORAN}</Option>
              <Option value={TEMPLATE_PROPOSAL}>{TEMPLATE_PROPOSAL}</Option>
              <Option value={TEMPLATE_BLOG}>{TEMPLATE_BLOG}</Option>
              <Option value={TEMPLATE_ESAI}>{TEMPLATE_ESAI}</Option>
            </Dropdown>
          </div>

          <div className={styles.inputGroup}>
            <Label htmlFor="input-topic">Topik Utama</Label>
            <Input
              id="input-topic"
              value={topic}
              onChange={(_e, data) => setTopic(data.value)}
              placeholder="Topik pembahasan..."
            />
          </div>

          <div className={styles.inputGroup}>
            <Label htmlFor="input-detail">Detail Instruksi</Label>
            <Textarea
              id="input-detail"
              className={styles.textareaInput}
              value={detail}
              onChange={(_e, data) => setDetail(data.value)}
              placeholder="Detail spesifik..."
            />
          </div>

          {template === TEMPLATE_JURNAL && (
            <div className={styles.inputGroup}>
              <Label htmlFor="input-chapter">Jumlah Bab Pembahasan</Label>
              <Input
                id="input-chapter"
                type="number"
                value={chapterCount}
                onChange={(_e, data) => setChapterCount(data.value)}
                min={1}
                max={20}
              />
            </div>
          )}

          <div className={styles.inputGroup}>
            <Label id={styleDropdownId}>Gaya Bahasa</Label>
            <Dropdown
              aria-labelledby={styleDropdownId}
              value={style}
              onOptionSelect={handleStyleChange}
            >
              <Option value="Akademis">Akademis</Option>
              <Option value="Santai">Santai</Option>
              <Option value="Laporan Bisnis">Laporan Bisnis</Option>
              <Option value="Persuasif">Persuasif</Option>
            </Dropdown>
          </div>

          <div className={styles.inputGroup}>
            <Label id={depthDropdownId}>Kedalaman Materi</Label>
            <Dropdown
              aria-labelledby={depthDropdownId}
              value={depth}
              onOptionSelect={handleDepthChange}
            >
              <Option value="Ringkas">Ringkas</Option>
              <Option value="Standar">Standar</Option>
              <Option value="Mendalam">Mendalam (+Sub-bab)</Option>
            </Dropdown>
          </div>

          <div className={styles.inputGroup}>
            <Label id={citationDropdownId}>Gaya Sitasi</Label>
            <Dropdown
              aria-labelledby={citationDropdownId}
              value={citationStyle}
              onOptionSelect={handleCitationChange}
            >
              <Option value="APA 7th Edition">APA 7th Edition</Option>
              <Option value="IEEE (Numbering)">IEEE (Numbering)</Option>
              <Option value="Harvard">Harvard</Option>
              <Option value="MLA">MLA</Option>
              <Option value="Chicago">Chicago</Option>
            </Dropdown>
          </div>

          <Button appearance="primary" icon={<ClipboardTaskRegular />} onClick={handleCopyPrompt}>
            Salin Prompt ke Clipboard
          </Button>
        </Card>
      )}

      {/* --- TAB 2: EDITOR --- */}
      {selectedTab === "editor" && (
        <div style={{ display: "flex", flexDirection: "column", gap: "20px" }}>
          <Card className={styles.card}>
            <CardHeader
              image={<DocumentTextRegular className={styles.iconLarge} />}
              header={<Title3>Render Dokumen</Title3>}
              description={<Subtitle2>Paste Markdown dari AI di sini</Subtitle2>}
            />

            <div className={styles.inputGroup}>
              {/* Pro Code Editor Style Textarea */}
              <Textarea
                id="input-markdown"
                textarea={{ className: styles.editorArea }}
                value={inputText}
                onChange={(_e, data) => setInputText(data.value)}
                placeholder="# Judul..."
              />
            </div>

            <Button appearance="primary" size="large" icon={<DocumentTextRegular />} onClick={handleRender}>
              Render Dokumen ke Word
            </Button>
          </Card>

          {/* Image Upload in Editor Tab */}
          {pendingImages.length > 0 && (
            <Card className={styles.card}>
              <CardHeader
                image={<ImageMultipleRegular className={styles.iconLarge} />}
                header={<Title3>Upload Gambar</Title3>}
                description={<Subtitle2>{pendingImages.length} slot gambar menunggu</Subtitle2>}
              />
              <div className={styles.dropZoneContainer}>
                {pendingImages.map((img) => (
                  <div key={img.id}>
                    <Label weight="semibold">{img.label}</Label>
                    <div
                      className={styles.dropZone}
                      onDrop={(e) => handleImageDrop(e, img.id)}
                      onDragOver={onDragOver}
                    >
                      Drag gambar ke sini
                    </div>
                  </div>
                ))}
              </div>
            </Card>
          )}
        </div>
      )}

      {/* --- TAB 3: TOOLS (ALAT) --- */}
      {selectedTab === "tools" && (
        <Card className={styles.card}>
          <CardHeader
            image={<WrenchRegular className={styles.iconLarge} />}
            header={<Title3>Perbaiki Tulisan (Rephrase)</Title3>}
            description={<Subtitle2>Alat bantu editing cepat</Subtitle2>}
          />

          <div className={styles.inputGroup}>
            <Label>Langkah 1: Salin Prompt Rephrase</Label>
            <Button icon={<ClipboardTaskRegular />} onClick={handleRephrasePrompt}>
              Salin Prompt Rephrase
            </Button>
          </div>

          <div className={styles.inputGroup}>
            <Label htmlFor="input-rephrase">Langkah 2: Ganti Teks di Word</Label>
            <Textarea
              id="input-rephrase"
              className={styles.textareaInput}
              value={rephraseText}
              onChange={(_e, data) => setRephraseText(data.value)}
              placeholder="Paste hasil perbaikan dari AI di sini..."
            />
          </div>

          <Button
            appearance="primary"
            icon={<TextGrammarArrowRightRegular />}
            onClick={handleApplyRephrase}
            disabled={!rephraseText}
          >
            Terapkan ke Seleksi
          </Button>
        </Card>
      )}
    </div>
  );
};

export default App;
