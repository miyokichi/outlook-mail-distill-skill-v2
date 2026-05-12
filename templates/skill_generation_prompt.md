# Skill Generation Prompt

You are converting distilled Outlook email knowledge into an AI agent skill.

Use the extracted knowledge below to write a draft `SKILL.md`.

Do not include raw private emails. Do not include unnecessary personal information. Mark uncertain or inferred rules clearly.

## Distilled knowledge

```markdown
<PASTE_DISTILLED_KNOWLEDGE_HERE>
```

## Required output

Create a Markdown skill with this structure:

```markdown
# <Skill Name>

## Purpose

## When to use this skill

## When not to use this skill

## Inputs

## Procedure

## Decision rules

## Escalation rules

## Output format

## Examples

## Source audit notes

## Known limitations
```

## Writing rules

- Write instructions for a future AI agent.
- Prefer concrete steps over vague summaries.
- Separate explicit rules from inferred rules.
- Include audit notes pointing to source filenames or thread IDs.
- Remove names, email addresses, phone numbers, passwords, tokens, and customer-identifying details unless explicitly approved.
- If the source emails appear old or inconsistent, state that human review is required.
