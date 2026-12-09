import { officeSystemPrompt, officeTools } from "@vatsonai/ai-sdk-office";
import { generateText, stepCountIs } from "ai";

import { model } from "./lib/model"; // the language model your app uses
import { saveFile } from "./lib/storage"; // your storage; returns a URL

const { text } = await generateText({
  model,
  system: `You help finance teams.\n\n${officeSystemPrompt}`,
  prompt: "Build a 12-month cash-flow plan for a bakery: opening cash $40,000, sales $52,000 a month growing 4%.",
  tools: officeTools({
    locale: "en-US",
    onFile: async (file) => ({ location: await saveFile(file.filename, file.bytes, file.mediaType) }),
  }),
  stopWhen: stepCountIs(8),
});
console.log(text); // the model's answer, with the link your onFile returned
