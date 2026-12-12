import fs from "node:fs";
import path from "node:path";
import { GoogleGenAI } from "@google/genai";
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  AlignmentType,
  PageBreak,
} from "docx";
import PptxGenJS from "pptxgenjs";

const TEMP_DIR = path.resolve("temp_files");
const MODEL_NAME = "gemini-3.8-flash";

function ensureTempDir() {
  if (!fs.existsSync(TEMP_DIR)) {
    fs.mkdirSync(TEMP_DIR, { recursive: true });
  }
}

function getAiClient() {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error("GEMINI_API_KEY topilmadi! .env faylini tekshiring.");
  }
  return new GoogleGenAI({ apiKey });
}

function cleanJsonText(rawText) {
  const text = rawText.replace(/```(?:json)?/gi, "").trim();
  const jsonStart = text.indexOf("{");
  const jsonEnd = text.lastIndexOf("}");

  if (jsonStart === -1 || jsonEnd < jsonStart) {
    return text;
  }

  return text.slice(jsonStart, jsonEnd + 1);
}

function safeFileName(baseName, ext) {
  const clean = (baseName || "hujjat")
    .toLowerCase()
    .replace(/[^a-z0-9_-]+/gi, "_")
    .replace(/^_+|_+$/g, "")
    .slice(0, 32) || "hujjat";
  return path.join(TEMP_DIR, `${clean}_${Date.now()}.${ext}`);
}

const SLIDE_THEMES = {
  minimal: {
    bg: "F8FAFC",
    titleColor: "0F172A",
    bodyColor: "334155",
    accent: "0284C7",
    cardBg: "FFFFFF",
  },
  academic: {
    bg: "FAF8F5",
    titleColor: "1E293B",
    bodyColor: "27272A",
    accent: "1D4ED8",
    cardBg: "FFFFFF",
  },
  dark: {
    bg: "0F172A",
    titleColor: "F8FAFC",
    bodyColor: "CBD5E1",
    accent: "38BDF8",
    cardBg: "1E293B",
  },
  business: {
    bg: "EFF6FF",
    titleColor: "1E3A8A",
    bodyColor: "1E293B",
    accent: "2563EB",
    cardBg: "FFFFFF",
  },
};

function getSlideCount(size) {
  const parsed = Number.parseInt(size, 10);
  if ([6, 10, 15].includes(parsed)) return parsed;
  return 8;
}

async function buildPresentationFile(ai, draft) {
  const slideCount = getSlideCount(draft.size);
  const theme = SLIDE_THEMES[draft.design] || SLIDE_THEMES.minimal;

  const prompt = [
    `Mavzu: "${draft.topic}"`,
    `Til kodi: "${draft.language || "uz"}" (uz = o'zbek, ru = rus, en = ingliz).`,
    `Muallif: "${draft.author || "Ko'rsatilmagan"}".`,
    `Aniq ${slideCount} ta slayddan iborat taqdimot matnini FAQAT JSON formatda qaytaring.`,
    `JSON tuzilmasi quyidagicha bo'lsin:`,
    `{"presentationTitle":"...","slides":[{"title":"...","bullets":["...","...","..."],"note":"..."}]}`,
    `Har bir slaydda 3-5 ta qisqa va aniq tezis (bullet) bo'lsin. Markdown yoki ortiqcha izoh yozmang.`,
  ].join("\n");

  const response = await ai.models.generateContent({
    model: MODEL_NAME,
    contents: prompt,
    config: {
      responseMimeType: "application/json",
    },
  });

  const parsed = JSON.parse(cleanJsonText(response.text || "{}"));
  const slidesData = Array.isArray(parsed.slides) && parsed.slides.length > 0
    ? parsed.slides
    : [
        {
          title: draft.topic,
          bullets: ["Asosiy tushunchalar", "Dolzarbligi", "Xulosa"],
        },
      ];

  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_WIDE";
  pptx.author = draft.author || "Create Slayd bot";
  pptx.title = parsed.presentationTitle || draft.topic;

  // 1-slayd: Muqova
  const cover = pptx.addSlide();
  cover.background = { color: theme.bg };
  cover.addShape(pptx.ShapeType.rect, {
    x: 0,
    y: 0,
    w: 0.35,
    h: 7.5,
    fill: { color: theme.accent },
  });
  cover.addText(parsed.presentationTitle || draft.topic, {
    x: 1.0,
    y: 2.0,
    w: 11.2,
    h: 1.8,
    fontSize: 34,
    bold: true,
    color: theme.titleColor,
  });
  if (draft.author) {
    cover.addText(`Muallif: ${draft.author}`, {
      x: 1.0,
      y: 4.2,
      w: 11.0,
      h: 0.7,
      fontSize: 18,
      color: theme.accent,
    });
  }

  // Asosiy slaydlar
  for (let i = 0; i < slidesData.length; i++) {
    const item = slidesData[i];
    const slide = pptx.addSlide();
    slide.background = { color: theme.bg };

    slide.addShape(pptx.ShapeType.rect, {
      x: 0.6,
      y: 0.45,
      w: 0.14,
      h: 0.65,
      fill: { color: theme.accent },
    });

    slide.addText(`${i + 1}. ${item.title || draft.topic}`, {
      x: 0.9,
      y: 0.42,
      w: 11.5,
      h: 0.72,
      fontSize: 24,
      bold: true,
      color: theme.titleColor,
    });

    slide.addShape(pptx.ShapeType.roundRect, {
      x: 0.6,
      y: 1.35,
      w: 12.1,
      h: 5.35,
      rectRadius: 0.15,
      fill: { color: theme.cardBg },
    });

    const bullets = Array.isArray(item.bullets) ? item.bullets : [String(item.bullets || "")];
    const bulletRuns = bullets.map((b) => ({
      text: String(b),
      options: {
        bullet: true,
        breakLine: true,
        fontSize: 18,
        color: theme.bodyColor,
        paraSpaceAfter: 14,
      },
    }));

    slide.addText(bulletRuns, {
      x: 1.0,
      y: 1.7,
      w: 11.3,
      h: 4.6,
      valign: "top",
    });

    slide.addText(`${i + 2}`, {
      x: 12.0,
      y: 6.9,
      w: 0.7,
      h: 0.4,
      fontSize: 12,
      align: "right",
      color: theme.bodyColor,
    });
  }

  const outPath = safeFileName(draft.topic, "pptx");
  await pptx.writeFile({ fileName: outPath });
  return outPath;
}

function sizeInstruction(category, size) {
  if (["coursework", "referat", "independent_work"].includes(category)) {
    if (size === "small") return "taxminan 5-8 betlik hajmga mos, 3 ta asosiy bo'lim bilan";
    if (size === "large") return "taxminan 15-20 betlik hajmga mos, 4-5 ta batafsil bo'lim bilan";
    return "taxminan 10-15 betlik hajmga mos, 4 ta asosiy bo'lim bilan";
  }
  if (["thesis", "article"].includes(category)) {
    if (size === "small") return "qisqa (2-3 betlik) ilmiy uslubda";
    return "standart (4-6 betlik) ilmiy uslubda";
  }
  return `${size} ta atama va ularning aniq ta'riflari bilan`;
}

async function buildDocxFile(ai, draft) {
  const depthText = sizeInstruction(draft.category, draft.size);

  const prompt = [
    `Hujjat turi: "${draft.categoryTitle}" (${draft.category}).`,
    `Mavzu: "${draft.topic}".`,
    `Til kodi: "${draft.language || "uz"}" (uz = o'zbek, ru = rus, en = ingliz).`,
    `Muallif / muassasa: "${draft.author || "Ko'rsatilmagan"}".`,
    `Hajm va uslub: ${depthText}.`,
    `Matnni FAQAT JSON formatda qaytaring:`,
    `{"docTitle":"...","sections":[{"heading":"...","paragraphs":["...","..."]}]}`,
    `Kirish, asosiy bo'limlar (yoki atamalar) va xulosa qismlarini aniq ajrating. JSON'dan tashqari matn yozmang.`,
  ].join("\n");

  const response = await ai.models.generateContent({
    model: MODEL_NAME,
    contents: prompt,
    config: {
      responseMimeType: "application/json",
    },
  });

  const parsed = JSON.parse(cleanJsonText(response.text || "{}"));
  const sections = Array.isArray(parsed.sections) && parsed.sections.length > 0
    ? parsed.sections
    : [
        {
          heading: "Kirish",
          paragraphs: [response.text || draft.topic],
        },
      ];

  const children = [
    new Paragraph({
      spacing: { before: 1200, after: 400 },
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({
          text: (draft.categoryTitle || "HUJJAT").toUpperCase(),
          bold: true,
          size: 28,
        }),
      ],
    }),
    new Paragraph({
      spacing: { before: 400, after: 800 },
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({
          text: parsed.docTitle || draft.topic,
          bold: true,
          size: 36,
        }),
      ],
    }),
    new Paragraph({
      spacing: { before: 1600, after: 200 },
      alignment: AlignmentType.RIGHT,
      children: [
        new TextRun({
          text: draft.author ? `Bajardi: ${draft.author}` : "Create Slayd bot orqali tayyorlandi",
          size: 24,
        }),
      ],
    }),
    new Paragraph({
      children: [new PageBreak()],
    }),
  ];

  for (const sec of sections) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        spacing: { before: 300, after: 160 },
        children: [
          new TextRun({
            text: String(sec.heading || ""),
            bold: true,
            size: 28,
          }),
        ],
      })
    );

    const paras = Array.isArray(sec.paragraphs) ? sec.paragraphs : [String(sec.paragraphs || "")];
    for (const p of paras) {
      children.push(
        new Paragraph({
          spacing: { after: 140, line: 276 },
          alignment: AlignmentType.BOTH,
          children: [
            new TextRun({
              text: String(p),
              size: 24,
            }),
          ],
        })
      );
    }
  }

  const doc = new Document({
    sections: [{ children }],
  });

  const buffer = await Packer.toBuffer(doc);
  const outPath = safeFileName(draft.topic, "docx");
  fs.writeFileSync(outPath, buffer);
  return outPath;
}

export async function generateDocumentFile(draft) {
  ensureTempDir();
  const ai = getAiClient();

  if (draft.category === "presentation") {
    return buildPresentationFile(ai, draft);
  }

  if (
    ["coursework", "independent_work", "referat", "thesis", "article", "glossary"].includes(
      draft.category
    )
  ) {
    return buildDocxFile(ai, draft);
  }

  throw new Error(`"${draft.category}" bo'limi uchun fayl generatori hali ulanmagan.`);
}

export function cleanupTempFile(filePath) {
  if (filePath && fs.existsSync(filePath)) {
    fs.unlinkSync(filePath);
  }
}