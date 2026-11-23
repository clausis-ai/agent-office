import { officeSystemPrompt, officeTools } from "@vatsonai/ai-sdk-office";
import { convertToModelMessages, stepCountIs, streamText, type UIMessage } from "ai";

import { model } from "@/lib/model"; // the language model your app uses
import { saveFile } from "@/lib/storage"; // your upload code; returns a URL

export async function POST(req: Request) {
  const { messages }: { messages: UIMessage[] } = await req.json();
  const result = streamText({
    model,
    system: `You help with office work.\n\n${officeSystemPrompt}`,
    messages: await convertToModelMessages(messages),
    tools: officeTools({
      locale: "en-US",
      onFile: async (file) => ({ location: await saveFile(file.filename, file.bytes, file.mediaType) }),
    }),
    stopWhen: stepCountIs(8),
  });
  return result.toUIMessageStreamResponse();
}
