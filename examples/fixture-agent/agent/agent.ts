import { createOpenAICompatible } from "@ai-sdk/openai-compatible";
import { defineAgent } from "eve";
import { mockModel } from "eve/evals";

import { respond } from "./lib/script";

// Offline by default: a scripted model drives the office tools, so the mount
// test needs no provider. Local live checks only (never CI):
// - FIXTURE_MODEL=<gateway model id>, e.g. "openai/gpt-5.4-mini" (AI_GATEWAY_API_KEY);
// - plus FIXTURE_OPENAI_COMPATIBLE_URL=<base URL> to call that model id through
//   the OpenAI-compatible provider instead, the provider path that rejects file
//   parts it cannot read. The key comes from the env var named by
//   FIXTURE_OPENAI_COMPATIBLE_KEY_VAR (default OPENAI_API_KEY).
const live = process.env.FIXTURE_MODEL;
const compatibleUrl = process.env.FIXTURE_OPENAI_COMPATIBLE_URL;

function model() {
  if (live && compatibleUrl) {
    return createOpenAICompatible({ name: "compatible", baseURL: compatibleUrl, apiKey: process.env[process.env.FIXTURE_OPENAI_COMPATIBLE_KEY_VAR ?? "OPENAI_API_KEY"] })(live);
  }
  if (live) return live;
  return mockModel({ modelId: "office-script", provider: "fixtures", respond });
}

export default defineAgent({
  model: model(),
  // A provider model has no gateway catalog entry, so eve needs its window for compaction.
  ...(live && compatibleUrl ? { modelContextWindowTokens: 128_000 } : {}),
});
