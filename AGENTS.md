# AGENTS.md

## Terminal Execution & Background Task Anti-Hang Rule

To prevent Windows/PowerShell sessions from stalling on background tasks:

1. **No Chained Test Commands:** Do NOT chain multiple test suites or slow scripts into a single `;`-separated PowerShell command. Run each test file in its own short, standalone foreground command so it finishes synchronously without triggering background-task timeouts.
2. **No Unrequested Baseline Runs:** Do NOT run full baseline test suites before making edits unless explicitly requested in the task prompt.
3. **Active Polling (Never Stall on "Waiting..."):** If a terminal command still transitions into a Background Task, actively poll/check its output until completion. NEVER end a turn with `"Waiting for ... to finish"` while a task is still running or after tests have already printed `OK`.
