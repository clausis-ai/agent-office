import { readFile, writeFile } from "node:fs/promises";
import { editDocument } from "@vatsonai/office-edit";

// The other side's contract, edited as tracked changes they can accept or reject.
const result = await editDocument(await readFile("agreement.docx"), {
  track: { author: "Legal" },
  ops: [
    { op: "replace_text", find: "within 30 days", replace: "within 14 days" },
    { op: "replace_text", find: "60 days' written notice", replace: "90 days' written notice" },
  ],
});
if (result.ok) await writeFile("agreement-redline.docx", result.bytes!);
else console.error(result.error, result.candidates); // what did not match, and the closest text
