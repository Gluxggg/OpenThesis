// ============================================================
// Built-in templates for the document types that have a public standard
// ============================================================
//
// A `build` without `-t` used to apply the USTB thesis template to every
// document type, so a 公文 came out with a thesis page: 30 mm top and left
// margins plus a 1 cm binding gutter, where GB/T 9704-2012 asks for a 37 mm
// top margin, a 28 mm binding margin and a 156 mm × 225 mm text block.
//
// These presets carry page geometry only. Typography is not repeated here: the
// renderer already resolves every role a template is silent about from its
// per-domain defaults (and 公文 typography always comes from GB/T 9704-2012).

import type { DocumentTemplate } from '@openthesis/document-schema';

/** Millimetres to twips (1 in = 25.4 mm = 1440 twips). */
function mm(value: number): number {
  return Math.round((value * 1440) / 25.4);
}

const A4 = { width: mm(210), height: mm(297) };

/**
 * GB/T 9704-2012《党政机关公文格式》.
 *
 * - 纸张：A4 (210 mm × 297 mm).
 * - 版心：156 mm × 225 mm; 天头（上白边）37 mm ± 1 mm, 订口（左白边）28 mm ± 1 mm.
 *   The remaining margins follow from the text block: right 210 − 28 − 156 = 26 mm,
 *   bottom 297 − 37 − 225 = 35 mm.
 * - 版面：一般每面排 22 行，每行排 28 个字. 225 mm / 22 lines = 28.95 pt, the
 *   fixed line pitch Chinese 公文 templates use, written as a line grid so every
 *   三号 line snaps to one grid line.
 * - 页码：一字线上距版心下边缘 7 mm, i.e. centred about 28 mm above the paper's
 *   bottom edge; a 25 mm footer distance puts a 四号 page number there.
 *
 * Single-sided, so no gutter and no mirrored margins.
 */
export function createOfficialTemplate(): DocumentTemplate {
  return {
    meta: {
      organization: 'GB/T 9704-2012',
      name: '党政机关公文格式',
      documentType: 'official',
      parserVersion: 'builtin',
      parsedAt: '2012-07-01T00:00:00.000Z',
    },
    page: {
      ...A4,
      margins: { top: mm(37), bottom: mm(35), left: mm(28), right: mm(26) },
      headerDistance: mm(15),
      footerDistance: mm(25),
      docGrid: { type: 'lines', linePitch: 579 },
    },
    styles: {},
    styleRoles: {},
    documentType: 'official',
  };
}

/**
 * A neutral single-column journal manuscript.
 *
 * There is no common journal standard, so this is a plain submission layout —
 * A4 with 25 mm margins — under the journal typography defaults (left-aligned
 * headings, 五号 body). Parse the journal's own template for anything stricter.
 */
export function createJournalTemplate(): DocumentTemplate {
  return {
    meta: {
      organization: 'OpenThesis',
      name: '通用期刊投稿稿件',
      documentType: 'journal',
      parserVersion: 'builtin',
      parsedAt: '2026-01-01T00:00:00.000Z',
    },
    page: {
      ...A4,
      margins: { top: mm(25), bottom: mm(25), left: mm(25), right: mm(25) },
      headerDistance: mm(12.5),
      footerDistance: mm(12.5),
    },
    styles: {},
    styleRoles: {},
    documentType: 'journal',
  };
}
