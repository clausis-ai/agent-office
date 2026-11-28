import { writeFile } from "node:fs/promises";
import { buildWorkbook } from "@vatsonai/office-compile";
import type { WorkbookSpecInput } from "@vatsonai/office-spec";

const spec: WorkbookSpecInput = {
  locale: "en-US",
  sheets: [
    {
      name: "Plan",
      cells: [
        { ref: "A1", value: "Unit price" }, { ref: "B1", value: 120, role: "input" },
        { ref: "A2", value: "Units" }, { ref: "B2", value: 40, role: "input" },
        { ref: "A3", value: "Revenue" }, { ref: "B3", formula: "=B1*B2" },
      ],
    },
  ],
};

const result = await buildWorkbook(spec);
if (result.ok) await writeFile("plan.xlsx", result.bytes);
else console.error(result.feedback); // what to fix, one line per issue
