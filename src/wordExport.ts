import {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, BorderStyle, WidthType, ShadingType,
  PageBreak, ImageRun, TabStopType, TabStopPosition,
  VerticalAlign,
} from 'docx';
import { saveAs } from 'file-saver';
import type { Question, ExamInfo, ImageDataMap } from './types';

// ============================================================================
// CONSTANTS
// ============================================================================
const SECTION_ORDER = ['Trắc nghiệm', 'Đúng sai', 'Trả lời ngắn', 'Tự luận'];
const SECTION_LABELS: Record<string, string> = {
  'Trắc nghiệm': 'PHẦN TRẮC NGHIỆM',
  'Đúng sai': 'PHẦN ĐÚNG SAI',
  'Trả lời ngắn': 'PHẦN TRẢ LỜI NGẮN',
  'Tự luận': 'PHẦN TỰ LUẬN',
};

const FONT = 'Times New Roman';
const BLUE = '0070C0';
const RED = 'FF0000';

export function normalizeType(type: string): string {
  const t = (type || '').toLowerCase();
  for (const s of SECTION_ORDER) {
    if (t.includes(s.toLowerCase())) return s;
  }
  return type;
}

// ============================================================================
// TEXT HELPERS
// ============================================================================

function textRuns(text: string, bold = false, color?: string, size = 24): TextRun[] {
  const s = String(text || '');
  if (!s) return [new TextRun({ text: '', size, font: FONT })];
  return [new TextRun({ text: s, bold, size, font: FONT, color })];
}

/** Label in đậm + xanh blue: "Câu 1.", "A.", "a)" ... */
function blueLabel(text: string, size = 24): TextRun {
  return new TextRun({ text, bold: true, size, font: FONT, color: BLUE });
}

const DOTS = '......................................................................................................................................................................................................................................';

// ============================================================================
// ĐÚNG SAI ANSWER HELPERS
// ============================================================================

/** "A,B,D" → {A: true, B: true, C: false, D: true} */
function parseDungSaiAnswer(answerKey: string): Record<string, boolean> {
  const keys = (answerKey || '').toUpperCase().split(/[,;\s]+/).map(s => s.trim()).filter(Boolean);
  return {
    A: keys.includes('A'),
    B: keys.includes('B'),
    C: keys.includes('C'),
    D: keys.includes('D'),
  };
}

/** Tạo runs: "a) Đúng    b) Đúng    c) Sai    d) Đúng" màu đỏ */
function dungSaiAnswerRuns(answerKey: string): TextRun[] {
  const map = parseDungSaiAnswer(answerKey);
  const labels = ['a', 'b', 'c', 'd'];
  const letters = ['A', 'B', 'C', 'D'];
  const runs: TextRun[] = [];

  for (let i = 0; i < 4; i++) {
    const isDung = map[letters[i]];
    if (i > 0) runs.push(new TextRun({ text: '    ', size: 22, font: FONT }));
    runs.push(new TextRun({ text: `${labels[i]}) `, bold: true, size: 22, font: FONT, color: RED }));
    runs.push(new TextRun({ text: isDung ? 'Đúng' : 'Sai', bold: true, size: 22, font: FONT, color: RED }));
  }
  return runs;
}

// ============================================================================
// MAIN EXPORT
// ============================================================================

export async function generateAndDownload(
  examInfo: ExamInfo,
  questions: Question[],
  imageDataMap: ImageDataMap,
  onStatus?: (msg: string) => void,
) {
  onStatus?.('Đang tạo file Word...');

  // Group & sort
  const grouped: Record<string, Question[]> = {};
  for (const q of questions) {
    const norm = normalizeType(q.question_type);
    if (!grouped[norm]) grouped[norm] = [];
    grouped[norm].push(q);
  }
  const orderedSections = SECTION_ORDER.filter(s => grouped[s]?.length);

  const children: any[] = [];
  const center = AlignmentType.CENTER;

  // ---- HEADER ----
  children.push(p(center, 0, [run(examInfo.schoolName || 'TRƯỜNG ...', true, 24)]));
  children.push(p(center, 200, [run(examInfo.department || 'Tổ Toán', false, 24)]));
  children.push(p(center, 0, [run('ĐỀ KIỂM TRA ' + (examInfo.examType || ''), true, 28)]));
  children.push(p(center, 0, [run(examInfo.subject || 'TOÁN', true, 26)]));
  children.push(p(center, 0, [run('Khối: ' + (examInfo.grade || ''), false, 24)]));
  children.push(p(center, 100, [run('Thời gian: ' + (examInfo.duration || '45') + ' phút', false, 24, true)]));

  // Divider
  children.push(new Paragraph({
    spacing: { after: 200 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: '000000' } },
    children: [],
  }));

  // ---- QUESTIONS ----
  let counter = 0;

  for (const sectionType of orderedSections) {
    const qs = grouped[sectionType];
    const label = SECTION_LABELS[sectionType] || 'PHẦN ' + sectionType.toUpperCase();
    const norm = normalizeType(sectionType);

    // Section header
    children.push(new Paragraph({
      spacing: { before: 200, after: 100 },
      children: [new TextRun({ text: label, bold: true, size: 26, font: FONT, underline: {} })],
    }));

    for (const q of qs) {
      counter++;

      // Question text: "Câu X." bold + blue
      const qRuns: TextRun[] = [
        blueLabel(`Câu ${counter}. `),
        ...textRuns(q.question_text),
      ];
      children.push(new Paragraph({ spacing: { before: 120, after: 60 }, children: qRuns }));

      // Image
      if (q.image_id && imageDataMap[q.image_id]?.base64) {
        try {
          const img = imageDataMap[q.image_id];
          const bytes = Uint8Array.from(atob(img.base64), c => c.charCodeAt(0));
          const imgType = (img.mimeType || '').includes('jpeg') ? 'jpg' : 'png';
          children.push(new Paragraph({
            alignment: center,
            spacing: { before: 60, after: 60 },
            children: [new ImageRun({ data: bytes, transformation: { width: 300, height: 200 }, type: imgType as any })],
          }));
        } catch { /* skip */ }
      }

      // ==============================================================
      // TRẮC NGHIỆM: A. B. C. D. bold + blue, 2 cột
      // ==============================================================
      if (norm === 'Trắc nghiệm') {
        const opts = [
          { l: 'A', t: q.option_A },
          { l: 'B', t: q.option_B },
          { l: 'C', t: q.option_C },
          { l: 'D', t: q.option_D },
        ].filter(o => o.t?.trim());

        for (let i = 0; i < opts.length; i += 2) {
          const runs: TextRun[] = [];
          runs.push(new TextRun({ text: '     ', size: 24, font: FONT }));
          runs.push(blueLabel(`${opts[i].l}. `));
          runs.push(...textRuns(opts[i].t));
          if (i + 1 < opts.length) {
            runs.push(new TextRun({ text: '\t', size: 24, font: FONT }));
            runs.push(blueLabel(`${opts[i + 1].l}. `));
            runs.push(...textRuns(opts[i + 1].t));
          }
          children.push(new Paragraph({
            spacing: { after: 20 },
            tabStops: [{ type: TabStopType.LEFT, position: TabStopPosition.MAX / 2 }],
            children: runs,
          }));
        }
      }

      // ==============================================================
      // ĐÚNG SAI: a) b) c) d) bold + blue, 2 cột
      // ==============================================================
      if (norm === 'Đúng sai') {
        const opts = [
          { l: 'a', t: q.option_A },
          { l: 'b', t: q.option_B },
          { l: 'c', t: q.option_C },
          { l: 'd', t: q.option_D },
        ].filter(o => o.t?.trim());

        for (let i = 0; i < opts.length; i += 2) {
          const runs: TextRun[] = [];
          runs.push(new TextRun({ text: '     ', size: 24, font: FONT }));
          runs.push(blueLabel(`${opts[i].l}) `));
          runs.push(...textRuns(opts[i].t));
          if (i + 1 < opts.length) {
            runs.push(new TextRun({ text: '\t', size: 24, font: FONT }));
            runs.push(blueLabel(`${opts[i + 1].l}) `));
            runs.push(...textRuns(opts[i + 1].t));
          }
          children.push(new Paragraph({
            spacing: { after: 20 },
            tabStops: [{ type: TabStopType.LEFT, position: TabStopPosition.MAX / 2 }],
            children: runs,
          }));
        }
      }

      // ==============================================================
      // TRẢ LỜI NGẮN: ô vuông để điền đáp án
      // ==============================================================
      if (norm === 'Trả lời ngắn') {
        const border = { style: BorderStyle.SINGLE, size: 6, color: '000000' };
        const borders = { top: border, bottom: border, left: border, right: border };
        const boxSize = 600; // ~1cm

        const cells: TableCell[] = [];
        for (let b = 0; b < 4; b++) {
          cells.push(new TableCell({
            borders,
            width: { size: boxSize, type: WidthType.DXA },
            verticalAlign: VerticalAlign.CENTER,
            children: [new Paragraph({
              alignment: center,
              children: [new TextRun({ text: ' ', size: 28, font: FONT })],
            })],
          }));
        }

        children.push(new Paragraph({
          spacing: { before: 80, after: 40 },
          children: [
            new TextRun({ text: '     ', size: 24, font: FONT }),
            blueLabel('Đáp án: '),
          ],
        }));
        children.push(new Table({
          width: { size: boxSize * 4 + 200, type: WidthType.DXA },
          rows: [new TableRow({ children: cells })],
        }));
        children.push(new Paragraph({ spacing: { after: 60 }, children: [] }));
      }

      // ==============================================================
      // TỰ LUẬN: dòng chấm
      // ==============================================================
      if (norm === 'Tự luận') {
        for (let l = 0; l < 4; l++) {
          children.push(new Paragraph({
            spacing: { after: 20 },
            children: [new TextRun({ text: DOTS, size: 24, font: FONT, color: 'CCCCCC' })],
          }));
        }
      }
    }
  }

  // ==================================================================
  // ĐÁP ÁN
  // ==================================================================
  children.push(new Paragraph({ children: [new PageBreak()] }));
  children.push(p(center, 200, [run('ĐÁP ÁN', true, 30)]));

  counter = 0;
  for (const sectionType of orderedSections) {
    const qs = grouped[sectionType];
    const label = SECTION_LABELS[sectionType] || sectionType.toUpperCase();
    const norm = normalizeType(sectionType);

    children.push(new Paragraph({
      spacing: { before: 160, after: 80 },
      children: [new TextRun({ text: label, bold: true, size: 24, font: FONT, underline: {} })],
    }));

    // ====== TRẮC NGHIỆM: bảng đáp án A/B/C/D ======
    if (norm === 'Trắc nghiệm') {
      const perRow = 10;
      for (let start = 0; start < qs.length; start += perRow) {
        const batch = qs.slice(start, start + perRow);
        const bdr = { style: BorderStyle.SINGLE, size: 1, color: '000000' };
        const borders = { top: bdr, bottom: bdr, left: bdr, right: bdr };
        const cellW = Math.floor(9000 / Math.min(perRow, batch.length));

        const hCells = batch.map(() => {
          counter++;
          return new TableCell({
            borders, width: { size: cellW, type: WidthType.DXA },
            shading: { fill: 'D9E2F3', type: ShadingType.CLEAR },
            children: [p(center, 0, [run(String(counter), true, 20)])],
          });
        });

        let tmpCounter = counter - batch.length;
        const aCells = batch.map(q => {
          tmpCounter++;
          return new TableCell({
            borders, width: { size: cellW, type: WidthType.DXA },
            children: [p(center, 0, [run(q.answer_key || '', true, 22, false, RED)])],
          });
        });

        children.push(new Table({
          width: { size: 9000, type: WidthType.DXA },
          rows: [new TableRow({ children: hCells }), new TableRow({ children: aCells })],
        }));
        children.push(new Paragraph({ spacing: { after: 60 }, children: [] }));
      }
    }

    // ====== ĐÚNG SAI: "Câu X: a) Đúng  b) Sai  c) Đúng  d) Đúng" ======
    if (norm === 'Đúng sai') {
      for (const q of qs) {
        counter++;
        const runs: TextRun[] = [
          new TextRun({ text: `Câu ${counter}: `, bold: true, size: 22, font: FONT }),
          ...dungSaiAnswerRuns(q.answer_key),
        ];
        children.push(new Paragraph({ spacing: { after: 40 }, children: runs }));

        if (q.solution) {
          children.push(new Paragraph({
            spacing: { after: 40 },
            children: [
              new TextRun({ text: 'Lời giải: ', bold: true, italics: true, size: 22, font: FONT }),
              ...textRuns(q.solution, false, undefined, 22),
            ],
          }));
        }
      }
    }

    // ====== TRẢ LỜI NGẮN / TỰ LUẬN ======
    if (norm === 'Trả lời ngắn' || norm === 'Tự luận') {
      for (const q of qs) {
        counter++;
        const ansRuns: TextRun[] = [
          new TextRun({ text: `Câu ${counter}: `, bold: true, size: 24, font: FONT }),
          ...textRuns(q.answer_key || q.solution || '(Xem lời giải)', false, RED),
        ];
        children.push(new Paragraph({ spacing: { after: 60 }, children: ansRuns }));

        if (q.solution && q.solution !== q.answer_key) {
          children.push(new Paragraph({
            spacing: { after: 40 },
            children: [
              new TextRun({ text: 'Lời giải: ', bold: true, italics: true, size: 22, font: FONT }),
              ...textRuns(q.solution, false, undefined, 22),
            ],
          }));
        }
      }
    }
  }

  // Footer
  children.push(new Paragraph({ spacing: { before: 300 }, children: [] }));
  children.push(p(center, 0, [run('--- HẾT ---', true, 24)]));

  // Build doc
  const doc = new Document({
    styles: { default: { document: { run: { font: FONT, size: 24 } } } },
    sections: [{
      properties: {
        page: {
          size: { width: 11906, height: 16838 },
          margin: { top: 1134, right: 1134, bottom: 1134, left: 1418 },
        },
      },
      children,
    }],
  });

  const blob = await Packer.toBlob(doc);
  const fileName = `De_KT_${examInfo.subject}_Khoi${examInfo.grade}_${Date.now()}.docx`;
  saveAs(blob, fileName);
  return fileName;
}

// ---- Tiny helpers ----
function p(alignment: (typeof AlignmentType)[keyof typeof AlignmentType], after: number, children: TextRun[]) {
  return new Paragraph({ alignment, spacing: { after }, children });
}

function run(text: string, bold = false, size = 24, italics = false, color?: string): TextRun {
  return new TextRun({ text, bold, size, font: FONT, italics, color });
}
