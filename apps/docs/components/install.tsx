"use client";

import { useState } from "react";

import { CopyButton } from "./copy-button";

const CURSOR_LINK =
  "https://cursor.com/en/install-mcp?name=office&config=eyJjb21tYW5kIjoibnB4IiwiYXJncyI6WyIteSIsIkB2YXRzb25haS9vZmZpY2UtbWNwIl19";

const DESKTOP_JSON = `"office": { "command": "npx", "args": ["-y", "@vatsonai/office-mcp"] }`;

export const AGENTS = [
  { id: "claude-code", label: "Claude Code", command: "claude mcp add office -- npx -y @vatsonai/office-mcp" },
  { id: "codex", label: "Codex", command: "codex mcp add office -- npx -y @vatsonai/office-mcp" },
  {
    id: "vscode",
    label: "VS Code",
    command: `code --add-mcp '{"name":"office","command":"npx","args":["-y","@vatsonai/office-mcp"]}'`,
  },
  { id: "cursor", label: "Cursor", command: DESKTOP_JSON, note: "Under mcpServers in ~/.cursor/mcp.json, or", link: { href: CURSOR_LINK, text: "add it in one click" } },
  { id: "desktop", label: "Claude Desktop", command: DESKTOP_JSON, note: "Under mcpServers in claude_desktop_config.json" },
] as const;

/** The one-line MCP install, one tab per agent. */
export function InstallSwitcher() {
  const [active, setActive] = useState<(typeof AGENTS)[number]["id"]>("claude-code");
  const agent = AGENTS.find((a) => a.id === active) ?? AGENTS[0];
  return (
    <div className="vo-install">
      <div role="tablist" aria-label="Agent" className="vo-install-tabs">
        {AGENTS.map((a) => (
          <button
            key={a.id}
            type="button"
            role="tab"
            id={`tab-${a.id}`}
            aria-selected={a.id === active}
            aria-controls="install-panel"
            tabIndex={a.id === active ? 0 : -1}
            onClick={() => setActive(a.id)}
            onKeyDown={(e) => {
              if (e.key !== "ArrowRight" && e.key !== "ArrowLeft") return;
              const i = AGENTS.findIndex((x) => x.id === active);
              const next = AGENTS[(i + (e.key === "ArrowRight" ? 1 : AGENTS.length - 1)) % AGENTS.length];
              setActive(next.id);
              document.getElementById(`tab-${next.id}`)?.focus();
            }}
          >
            {a.label}
          </button>
        ))}
      </div>
      <div role="tabpanel" id="install-panel" aria-labelledby={`tab-${agent.id}`} className="vo-install-panel">
        <div className="vo-command">
          <span aria-hidden className="vo-prompt">
            {"note" in agent ? "{}" : "$"}
          </span>
          <code>{agent.command}</code>
          <CopyButton text={agent.command} label={`Copy the ${agent.label} command`} />
        </div>
        <p className="vo-install-note">
          {"note" in agent ? agent.note : "Runs on your machine. Files go to ./office-output."}
          {"link" in agent ? (
            <>
              {" "}
              <a href={agent.link.href}>{agent.link.text}</a>.
            </>
          ) : null}
        </p>
      </div>
    </div>
  );
}
