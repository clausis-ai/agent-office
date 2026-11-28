import { mkdir, mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

import { defineEval } from "eve/evals";

// Live depth checks, run locally with FIXTURE_MODEL set
// (`pnpm eval:live --tag depth`). Excluded from CI. Four briefs that need the
// depth features: a KPI deck with an image and a combo chart, a sales workbook
// with conditional formats, validation and a combo chart, a summary of a
// 50,000-row export given as a CSV attachment, and a PDF of a deck. Each logs
// the features the model used. With DEPTH_OUT set, the workbooks are built
// again from the model's spec on this machine and written there, for a check
// in Excel.

const COMPILER = "@vatsonai/office-compile";
const RENDER = "@vatsonai/office-render";

type Call = { name: string; input: unknown; output: unknown };
const ok = (c: Call) => (c.output as { ok?: boolean } | undefined)?.ok === true;

interface Brief {
  id: string;
  tool: string;
  prompt: string;
  attach?: () => Promise<{ name: string; bytes: Uint8Array; mediaType: string }>;
  features: (calls: Call[]) => Record<string, string | number | boolean>;
}

const sheetsOf = (input: unknown) => ((input as { spec?: { sheets?: Record<string, unknown>[] } }).spec?.sheets ?? []) as Record<string, unknown[] | undefined>[];
const chartsOf = (input: unknown) => sheetsOf(input).flatMap((s) => (s.charts ?? []) as { type?: string; series?: { secondaryAxis?: boolean; type?: string }[] }[]);

async function photo(): Promise<{ name: string; bytes: Uint8Array; mediaType: string }> {
  const { rasteriseSvg } = (await import(RENDER)) as typeof import("@vatsonai/office-render");
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 500" width="800" height="500"><rect width="800" height="500" fill="#DCE7E5"/><rect x="80" y="180" width="640" height="260" fill="#0F766E"/><polygon points="60,190 400,60 740,190" fill="#115E59"/><rect x="350" y="300" width="100" height="140" fill="#F4E9D8"/><text x="400" y="250" font-size="40" text-anchor="middle" fill="#FFFFFF">WAREHOUSE</text></svg>';
  return { name: "new-warehouse.png", bytes: await rasteriseSvg(svg, 800), mediaType: "image/png" };
}

function exportCsv(): { name: string; bytes: Uint8Array; mediaType: string } {
  const regions = ["North", "South", "East", "West"];
  const lines = ["Order,Date,Region,Units,Amount"];
  for (let i = 0; i < 50_000; i++) {
    const month = 1 + (i % 12);
    lines.push(`ORD-${100000 + i},2026-${String(month).padStart(2, "0")}-${String(1 + (i % 28)).padStart(2, "0")},${regions[i % 4]},${((i * 37) % 50) + 1},${(((i * 7919) % 100000) / 100).toFixed(2)}`);
  }
  return { name: "orders-2026.csv", bytes: new TextEncoder().encode(`${lines.join("\n")}\n`), mediaType: "text/csv" };
}

const BRIEFS: Brief[] = [
  {
    id: "kpi-deck",
    tool: "office__create_deck",
    prompt:
      "Make a 6-slide PowerPoint deck for our Q3 business review. KPIs: revenue 4.2M EUR (+12% on Q3 last year), gross margin 38% (+2 points), 412 customers (down 3), 27 days to get paid. Monthly revenue Jul-Sep: 1.30M, 1.38M, 1.52M EUR, with margin 36%, 38%, 40%: show both in one chart, margin as a line on its own axis. Use the attached photo of the new warehouse on a slide about it (opened in August, twice the floor space). End by asking for approval of a second shift.",
    attach: photo,
    features: (calls) => {
      const last = calls.filter((c) => c.name === "office__create_deck" && ok(c)).at(-1);
      const slides = ((last?.input as { spec?: { slides?: { kind: string; image?: { alt?: string }; chart?: { series?: { secondaryAxis?: boolean }[] } }[] } })?.spec?.slides ?? []);
      return {
        kinds: [...new Set(slides.map((s) => s.kind))].join("+"),
        kpis: slides.some((s) => s.kind === "kpis"),
        image: slides.some((s) => s.image),
        alt: slides.some((s) => Boolean(s.image?.alt)),
        combo: slides.some((s) => s.chart?.series?.some((x) => x.secondaryAxis)),
      };
    },
  },
  {
    id: "sales-workbook",
    tool: "office__create_workbook",
    prompt:
      "Make an Excel sales tracker for Jan to Jun 2027. Columns: month, region (one of North, South, West: make it a drop-down), revenue, margin %. Data: Jan North 42,000 31%; Feb South 45,500 33%; Mar West 39,800 29%; Apr North 51,200 34%; May South 55,900 36%; Jun West 58,300 35%. Monthly target 48,000 EUR in an input cell; show each month vs target and highlight months below target in red. Add data bars on revenue and a chart with revenue as columns and margin as a line on a second axis.",
    features: (calls) => {
      const last = calls.filter((c) => c.name === "office__create_workbook" && ok(c)).at(-1);
      const sheets = sheetsOf(last?.input);
      return {
        conditionalFormats: sheets.reduce((n, s) => n + (s.conditionalFormats?.length ?? 0), 0),
        validations: sheets.reduce((n, s) => n + (s.validations?.length ?? 0), 0),
        combo: chartsOf(last?.input).some((c) => c.series?.some((x) => x.secondaryAxis)),
      };
    },
  },
  {
    id: "export-summary",
    tool: "office__create_workbook",
    prompt:
      "The attached CSV is our 2026 order export (50,000 rows: Order, Date, Region, Units, Amount in EUR). Make an Excel workbook with all orders on a data sheet as a table, and a summary sheet with revenue and order count per region as formulas over that table, plus a chart of revenue per region.",
    attach: async () => exportCsv(),
    features: (calls) => {
      const last = calls.filter((c) => c.name === "office__create_workbook" && ok(c)).at(-1);
      const tables = sheetsOf(last?.input).flatMap((s) => (s.tables ?? []) as { rowsFrom?: string; rows?: unknown[] }[]);
      return { rowsFrom: tables.some((t) => Boolean(t.rowsFrom)), inlineRows: tables.reduce((n, t) => n + (t.rows?.length ?? 0), 0), charts: chartsOf(last?.input).length };
    },
  },
  {
    id: "deck-pdf",
    tool: "office__export_pdf",
    prompt:
      "Make a 4-slide deck introducing our new travel policy (economy class for flights under 6 hours, hotels up to 150 EUR a night, receipts within 14 days, approvals by the team lead), then give me a PDF of it as well.",
    features: (calls) => {
      const pdf = calls.filter((c) => c.name === "office__export_pdf" && ok(c)).at(-1)?.output as { pages?: number; engine?: string } | undefined;
      return { pdfPages: pdf?.pages ?? 0, engine: pdf?.engine ?? "-" };
    },
  },
];

export default BRIEFS.map((brief) =>
  defineEval({
    description: `Live depth: ${brief.id}.`,
    tags: ["live", "depth"],
    timeoutMs: 600_000,
    async test(t) {
      const t0 = Date.now();
      let dir: string | undefined;
      try {
        let turn;
        if (brief.attach) {
          const file = await brief.attach();
          dir = await mkdtemp(join(tmpdir(), "office-depth-"));
          const path = join(dir, file.name);
          await writeFile(path, file.bytes);
          turn = await (await t.session()).sendFile(brief.prompt, path, file.mediaType);
        } else turn = await t.send(brief.prompt);
        t.succeeded();
        const calls = turn.toolCalls as unknown as Call[];
        const made = calls.filter((c) => c.name === brief.tool && ok(c));
        const failed = calls.filter((c) => c.name.startsWith("office__") && !ok(c)).length;
        const features = brief.features(calls);
        t.log(`brief=${brief.id} ms=${Date.now() - t0} calls=${calls.length} failed=${failed} ${Object.entries(features).map(([k, v]) => `${k}=${v}`).join(" ")}`);
        t.score(made.length ? 1 : 0).label("file").gate();
        const out = process.env.DEPTH_OUT;
        const last = calls.filter((c) => c.name === "office__create_workbook" && ok(c)).at(-1);
        if (out && last && brief.id !== "export-summary") {
          const { buildWorkbook } = (await import(COMPILER)) as typeof import("@vatsonai/office-compile");
          const r = await buildWorkbook((last.input as { spec: unknown }).spec, { recalc: "never", evaluate: "never" });
          if (r.ok) {
            await mkdir(out, { recursive: true });
            await writeFile(join(out, `${brief.id}-${(process.env.FIXTURE_MODEL ?? "model").replace(/\W+/g, "_")}.xlsx`), r.bytes);
          }
        }
      } finally {
        if (dir) await rm(dir, { recursive: true, force: true });
      }
    },
  }),
);
