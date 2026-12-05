# Security Policy

## Supported versions

Security fixes target the latest 0.3.x release.

## Reporting a vulnerability

Please report suspected vulnerabilities privately through the repository's
**Security → Advisories → Report a vulnerability** flow, or by opening a minimal
issue that asks for a private channel (do not include exploit details or
document contents in a public issue).

Include the DSH version, the plugin version, reproduction steps and the impact
you observed. Acknowledgement is attempted within a few days.

## Scope and design notes

- The plugin does not implement its own authentication. Host actions are admitted
  by DSH's Connection service (Host/Origin fence plus the browser session
  cookie), so an unauthenticated caller receives `401`.
- Relative paths must resolve inside the current Session workspace; escapes are
  rejected with `403`. Absolute paths are edited as given, which is how the
  Sidebar opens a document outside the workspace; the action still requires an
  authenticated browser session and accepts only an existing regular `.docx`.
  The editor never creates, moves or deletes any other file; **Save as**
  writes the copy the user chooses and leaves the original untouched.
- An unknown `sessionId` is rejected with `400` instead of silently resolving
  relative paths against the default workspace.
- Request bodies are capped at 4 MiB, documents at 128 MiB, one save at 5000
  edits, and one document read at 5000 blocks.
- `lib/docx_blocks.py` runs with the privileges of the DSH Host user. It only
  rewrites run text of paragraphs that pass the read rules and writes through a
  same-directory temporary file followed by an atomic replace.
- The plugin ships no telemetry and makes no outbound network requests.
