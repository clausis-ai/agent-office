---
"@vatsonai/office-tools": minor
"@vatsonai/office-mcp": minor
---

Playbooks for common jobs: a financial model, a data analysis, a tracker, a report or proposal, a letter or memo, a contract and its redline, a pitch deck, a business review, and changing a workbook, document or deck the person gave you. Each gives the steps and checks for the job and a complete example call; the tests build every example with no findings and apply every example edit.

- `officePlaybooks()` and `playbookMarkdown()` in `@vatsonai/office-tools`; `officeSkills()` now returns each skill's `files`, the playbooks in `references/`.
- The MCP server offers each playbook as a prompt, `office-playbook-<name>`, and a resource, `office://playbooks/<name>`.
