# Knowledge Extraction Prompt

You are distilling a set of Outlook emails into reusable operational knowledge for an AI agent.

Do not merely summarize each email. Extract stable knowledge that can be reused later.

## Source cluster

Paste the cluster summary and relevant mail records below.

```text
<PASTE_MAIL_CLUSTER_HERE>
```

## Task

Extract the following sections.

### 1. Topic / workflow name

Give this mail cluster a short name.

### 2. What this email group is about

Describe the business or technical situation represented by these emails.

### 3. Durable facts

List facts that appear stable and reusable.

For each fact, include:

- fact
- source file or thread reference
- confidence: high / medium / low

### 4. Procedure

Extract any repeated procedure or workflow.

Use numbered steps.

### 5. Decision rules

Extract rules of the form:

- If X, then do Y.
- If X and exception Z, escalate to A.
- Do not do Y when condition B holds.

Separate explicit rules from inferred rules.

### 6. Common questions and answers

Create FAQ entries that an AI agent could answer in the future.

### 7. Reusable response patterns

Extract reusable reply templates, but remove personal names, confidential values, and one-off details.

### 8. Exceptions and escalation criteria

List situations where the normal procedure should not be followed.

### 9. Terminology

Extract project-specific terms, abbreviations, and their meanings.

### 10. Uncertainty and review items

List items that require human review.

### 11. Candidate skill boundary

Decide whether this should become:

- one skill
- multiple smaller skills
- background knowledge only
- not suitable for skill creation

Explain why.
