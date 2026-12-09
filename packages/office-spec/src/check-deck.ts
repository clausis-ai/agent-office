import type { SpecIssue } from "./common";
import type { Bullet, DeckSpec } from "./deck";
import { rowShapeMessage } from "./check-workbook";
import { unitPriceTotal } from "./totals";

// Semantic checks for decks. Errors: data that cannot compile (ragged tables,
// series that do not match their categories). Warnings: the fit and density
// limits a finished slide keeps (one message per slide, room to breathe); the
// compiler's text-fit guard is the hard backstop, these steer the model early.

export const DECK_FIT_LIMITS = {
  titleChars: 60,
  bulletsPerSlide: 6,
  bulletChars: 140,
  bulletsCharsPerSlide: 520,
  bulletsPerColumn: 5,
  tableRows: 8,
  tableColumns: 6,
  statValueChars: 8,
  chartCategories: 12,
} as const;

const bulletText = (b: Bullet) => (typeof b === "string" ? b : b.text);

/** A unit after the last digit: up to two words of letters, currency signs, % or dots ("mil. Kč", "MFt", "%"). */
const STAT_UNIT = /^[\p{L}\p{Sc}%‰.]+(?:\s[\p{L}\p{Sc}%‰.]+)?$/u;
const STAT_UNIT_MAX = 12;

/**
 * Length of the figure in a stat value, without its unit: "48,2 mil. Kč" -> 4, "1 250 MFt" -> 5,
 * "€ 3,5 mil." -> 3. The unit is set at the same size but the compiler measures the whole value
 * against its column, so only the figure is capped here. Values with no digit, or a "unit" that
 * reads as words, count in full.
 */
export function statFigureLength(value: string): number {
  const v = value.trim();
  const last = v.search(/\d(?!.*\d)/);
  if (last < 0) return v.length;
  const unit = v.slice(last + 1).trim();
  if (unit && (unit.length > STAT_UNIT_MAX || !STAT_UNIT.test(unit))) return v.length;
  return v.slice(0, last + 1).replace(/^[\p{Sc}+\-−~≈]+\s?/u, "").length;
}

export function checkDeckSpec(spec: DeckSpec): SpecIssue[] {
  const issues: SpecIssue[] = [];
  const err = (path: string, message: string) => issues.push({ path, severity: "error", message });
  const warn = (path: string, message: string) => issues.push({ path, severity: "warning", message });
  const L = DECK_FIT_LIMITS;

  const ids = new Map<string, number>();
  spec.slides.forEach((slide, i) => {
    const sp = `slides[${i}]`;
    if (slide.id) {
      if (ids.has(slide.id)) {
        err(`${sp}.id`, `Duplicate slide id "${slide.id}" (also slides[${ids.get(slide.id)}])`);
      }
      ids.set(slide.id, i);
    }
    if (slide.title.length > L.titleChars && slide.kind !== "title" && slide.kind !== "closing") {
      warn(`${sp}.title`, `Title has ${slide.title.length} characters; keep it under ${L.titleChars}`);
    }

    const checkBullets = (path: string, bullets: readonly Bullet[], max: number) => {
      if (bullets.length > max) {
        warn(path, `${bullets.length} bullets; keep at most ${max} or split the slide`);
      }
      let total = 0;
      bullets.forEach((b, bi) => {
        const text = bulletText(b);
        total += text.length;
        if (text.length > L.bulletChars) {
          warn(`${path}[${bi}]`, `Bullet has ${text.length} characters; keep it under ${L.bulletChars}`);
        }
      });
      if (total > L.bulletsCharsPerSlide) {
        warn(path, `${total} characters of bullets; the slide will be crowded`);
      }
    };

    switch (slide.kind) {
      case "bullets":
        checkBullets(`${sp}.bullets`, slide.bullets, L.bulletsPerSlide);
        break;
      case "twoColumn":
        checkBullets(`${sp}.left.bullets`, slide.left.bullets, L.bulletsPerColumn);
        checkBullets(`${sp}.right.bullets`, slide.right.bullets, L.bulletsPerColumn);
        break;
      case "imageText":
        if (slide.bullets) {
          checkBullets(`${sp}.bullets`, slide.bullets, L.bulletsPerColumn);
        }
        if (!(slide.body || slide.bullets?.length)) {
          warn(sp, "Image slide has no text next to the image");
        }
        break;
      case "table": {
        slide.rows.forEach((row, ri) => {
          if (row.length !== slide.columns.length) {
            err(`${sp}.rows[${ri}]`, rowShapeMessage(row, slide.columns));
          }
        });
        if (slide.align && slide.align.length !== slide.columns.length) {
          err(`${sp}.align`, `align has ${slide.align.length} entries, table has ${slide.columns.length} columns`);
        }
        const unitTotal = unitPriceTotal(slide.columns, slide.rows);
        if (unitTotal) warn(`${sp}.rows[${slide.rows.length - 1}]`, unitTotal);
        if (slide.rows.length > L.tableRows) {
          warn(`${sp}.rows`, `${slide.rows.length} rows; keep at most ${L.tableRows} or move detail to an appendix`);
        }
        if (slide.columns.length > L.tableColumns) {
          warn(`${sp}.columns`, `${slide.columns.length} columns; keep at most ${L.tableColumns}`);
        }
        break;
      }
      case "chart": {
        const { chart } = slide;
        chart.series.forEach((s, i) => {
          if (s.values.length !== chart.categories.length) {
            err(
              `${sp}.chart.series[${i}].values`,
              `Series "${s.name}" has ${s.values.length} values, there are ${chart.categories.length} categories`,
            );
          }
        });
        if (chart.series.every((s) => s.values.every((v) => v === null || v === 0))) {
          err(`${sp}.chart`, "Chart has no data: every value is empty or zero. Give it the figures, or use another slide kind");
        }
        chart.series.forEach((s, i) => {
          if (chart.series.length > 1 && s.values.every((v) => v === null)) {
            warn(`${sp}.chart.series[${i}].values`, `Series "${s.name}" has no values; drop it or fill it`);
          }
        });
        if ((chart.type === "pie" || chart.type === "doughnut") && chart.series.length > 1) {
          warn(`${sp}.chart.series`, `A ${chart.type} chart shows one series; the others are ignored`);
        }
        if ((chart.type === "pie" || chart.type === "doughnut") && chart.series[0]?.values.some((v) => v !== null && v < 0)) {
          err(`${sp}.chart.series[0].values`, `A ${chart.type} chart cannot show negative values`);
        }
        if (chart.categories.length > L.chartCategories) {
          warn(`${sp}.chart.categories`, `${chart.categories.length} categories; labels will crowd`);
        }
        if (chart.type === "waterfall" && chart.series.length !== 1) {
          err(`${sp}.chart.series`, "A waterfall chart takes exactly one series: the start value, then the changes");
        }
        if (chart.series.length > 1 && chart.series.every((s) => s.secondaryAxis)) {
          err(`${sp}.chart.series`, "Every series is on the secondary axis; leave at least one on the primary axis");
        }
        {
          // One axis format for two kinds of figure: a percent format over amounts reads 25000%.
          const pct = (f: string | undefined) => f !== undefined && /%/.test(f.replace(/"[^"]*"/g, ""));
          const big = (vals: readonly (number | null)[]) => vals.some((v) => v !== null && Math.abs(v) > 1.5);
          const primary = chart.series.filter((s) => !s.secondaryAxis);
          const secondary = chart.series.filter((s) => s.secondaryAxis);
          if (pct(chart.numFmt) && big(primary.flatMap((s) => s.values))) {
            warn(
              `${sp}.chart.numFmt`,
              `numFmt ${chart.numFmt} is a percent, but ${primary.map((s) => `"${s.name}"`).join(", ")} on the main axis ${primary.length > 1 ? "have" : "has"} values above 1 (shown as ${Math.round(Math.max(...primary.flatMap((s) => s.values.map((v) => Math.abs(v ?? 0)))) * 100)}%). Give the amounts their own format (#,##0)${secondary.length ? " and the rate secondaryNumFmt 0%" : ", or store rates as shares (4% as 0.04)"}`,
            );
          }
          if (secondary.length && pct(chart.secondaryNumFmt) && big(secondary.flatMap((s) => s.values))) {
            warn(`${sp}.chart.secondaryNumFmt`, `secondaryNumFmt ${chart.secondaryNumFmt} is a percent, but the second axis has values above 1; store rates as shares (4% as 0.04)`);
          }
        }
        if (!["column", "line"].includes(chart.type) && chart.series.some((s) => s.type || s.secondaryAxis)) {
          warn(`${sp}.chart.series`, `A ${chart.type} chart cannot mix series types or use a second axis; series type and secondaryAxis are ignored`);
        }
        break;
      }
      case "comparison":
        slide.rows.forEach((r, ri) => {
          if (r.values.length !== slide.options.length) {
            err(`${sp}.rows[${ri}].values`, `Row has ${r.values.length} values, there are ${slide.options.length} options`);
          }
        });
        if (slide.highlight !== undefined && slide.highlight >= slide.options.length) {
          err(`${sp}.highlight`, `highlight is ${slide.highlight}, but there are ${slide.options.length} options (0-based)`);
        }
        break;
      case "agenda":
        if (slide.current !== undefined && slide.current >= slide.items.length) {
          err(`${sp}.current`, `current is ${slide.current}, but there are ${slide.items.length} items (0-based)`);
        }
        break;
      case "kpis":
        slide.items.forEach((k, ki) => {
          if (statFigureLength(k.value) > L.statValueChars) {
            warn(`${sp}.items[${ki}].value`, `"${k.value}" is long for a KPI; keep the figure under ${L.statValueChars} characters`);
          }
        });
        break;
      case "stat":
        slide.stats.forEach((s, si) => {
          if (statFigureLength(s.value) > L.statValueChars) {
            warn(`${sp}.stats[${si}].value`, `"${s.value}" is long for a big number; keep the figure under ${L.statValueChars} characters (a short unit after it is fine)`);
          }
        });
        break;
      default:
        break;
    }
  });

  if (spec.slides[0]?.kind !== "title") {
    warn("slides[0]", "A deck usually opens with a title slide");
  }
  sectionDividers(spec, warn);
  thinSlides(spec, warn);
  return issues;
}

/**
 * One-item slides: a stat slide with one figure, a bullet slide with one short bullet
 * (short lists of 2-4 render as cards, see the compiler). They leave most of the slide empty and stretch
 * a short deck. Flagged only when the deck has another content slide to merge into, and
 * the advice is always to merge, never to add words the request does not give.
 */
function thinSlides(spec: DeckSpec, warn: (path: string, message: string) => void): void {
  const frame = (k: string) => k === "title" || k === "section" || k === "closing";
  const content = spec.slides.map((s, i) => ({ s, i })).filter(({ s }) => !frame(s.kind));
  if (content.length < 2) return;
  const short = (bs: readonly Bullet[]) => bs.reduce((n, b) => n + bulletText(b).length, 0);
  for (const { s, i } of content) {
    const sp = `slides[${i}]`;
    if (s.kind === "stat" && s.stats.length === 1) {
      const host = content.find(({ s: o, i: j }) => j !== i && ((o.kind === "stat" && o.stats.length < 4) || (o.kind === "chart" && (o.stats?.length ?? 0) < 3)));
      warn(
        sp,
        host
          ? `One figure on its own slide leaves it mostly empty: move it into slides[${host.i}] (a stat slide holds up to 4 figures, a chart slide up to 3 in \`stats\` beside the chart) and drop this slide`
          : "One figure on its own slide leaves it mostly empty: put it with the related figures or chart, or in the title of the slide it explains",
      );
    } else if (s.kind === "bullets" && s.bullets.length === 1 && short(s.bullets) < 120) {
      warn(sp, "One short bullet on a slide leaves it mostly empty: merge it into a neighbouring slide (a chart takeaway, a twoColumn side or the closing subtitle). Do not add words the request does not give");
    }
  }
}

/** Content slides per section a divider is worth: below this a divider is an empty page between two slides. */
export const MIN_SLIDES_PER_SECTION = 2;

/**
 * Section dividers that hold the deck up: a section slide with no content
 * slide after it, and decks where the dividers come one per content slide
 * (12 slides of which 4 green dividers in the board update).
 */
function sectionDividers(spec: DeckSpec, warn: (path: string, message: string) => void): void {
  const frame = (k: string) => k === "title" || k === "section" || k === "closing";
  const content = spec.slides.filter((s) => !frame(s.kind)).length;
  const sections: { index: number; slides: number }[] = [];
  spec.slides.forEach((slide, i) => {
    if (slide.kind === "section") sections.push({ index: i, slides: 0 });
    else if (!frame(slide.kind) && sections.length > 0) sections[sections.length - 1].slides++;
  });
  for (const sec of sections) {
    if (sec.slides === 0) warn(`slides[${sec.index}]`, `Section "${spec.slides[sec.index].title}" has no slides after it; drop the divider`);
  }
  const thin = sections.filter((sec) => sec.slides > 0 && sec.slides < MIN_SLIDES_PER_SECTION);
  if (sections.length >= 2 && thin.length * 2 >= sections.length) {
    warn(
      "slides",
      `${sections.length} section slides for ${content} content slides: a divider before every slide or two is an empty page. Drop the section slides (the titles carry the story), or keep them only for parts of ${MIN_SLIDES_PER_SECTION}+ slides`,
    );
  }
}
