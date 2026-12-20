---
description: Review code changes for correctness and reliability
agent: agent
---

Review the code changes in the current repository.

Use the repository's current working tree and the requested review scope.
If no scope is specified, review the unstaged and staged changes.

Focus on high-confidence issues that can materially affect correctness,
reliability, security, or data integrity. Inspect the surrounding code and
call sites as needed to verify each finding.

Do not report:
- style-only preferences
- speculative concerns without a concrete failure scenario
- issues already addressed by the current code
- unrelated pre-existing problems

For each finding, provide:

1. Severity: H (High), M (Medium), or L (Low)
2. File and line number
3. The concrete failure scenario
4. Why the current code causes that failure
5. A concise suggested fix

Order findings by severity (H, M, L). If no high-confidence findings exist, state that
clearly and mention any relevant validation performed.

Do not modify files, commit changes, push commits, or create a pull request.
