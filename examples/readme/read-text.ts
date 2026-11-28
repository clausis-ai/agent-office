import { readFile } from "node:fs/promises";
import { readText } from "@vatsonai/office-read";

const { kind, text, truncated, hiddenFlags } = await readText(await readFile("plan.xlsx"), { maxChars: 50_000 });
console.log(kind, truncated, hiddenFlags);
console.log(text); // [Sheet: Plan] then one line per row, cells joined by " | "
