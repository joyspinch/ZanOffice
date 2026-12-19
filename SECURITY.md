# Security Policy

## Document & Parser Hardening
- **OOXML Packaging (`OoxmlPackage`)**: Enforces entry count (`10,000`), per-part decompressed size (`64 MiB`), total archive decompressed budget (`256 MiB`), compression-ratio bounds, and strict path segment normalization to prevent Zip Bombs and Zip Slip path traversal.
- **XML Parsing (`System.Xml.XmlParser`)**: Enforces maximum nesting depth (`MaxDepth = 512`), total element node count ceiling (`MaxNodes = 2,000,000`), and optional `RejectDoctype` policy.
- **Document Encryption**: Supports OOXML Agile Encryption (`OoxmlAgileCrypto`) for password-protected documents.
- **Concurrent Save Integrity**: Uses staged temp writes with `FlushToDisk`, cross-process sidecar locks (`.zanlock`), SHA-256 baseline verification, and atomic replacing moves (`MoveFileExW` with `MOVEFILE_WRITE_THROUGH` on Windows).
- **Signed Auto-Updates (`Zan.AppUpdate`)**: Fail-closed RSA signature verification of update manifests and SHA-256 package hashes before installation; installation-local trust anchors take precedence over environment variables.
- **Sandboxed Scripting (`OfficeScriptEngine`)**: Strictly headless, no OS/shell/file access, bounded execution step limit (`MaxSteps = 10,000`).

## Reporting a Vulnerability
Please report suspected security vulnerabilities privately to the repository maintainers with reproduction steps and minimal sample files. Do not disclose active exploits publicly before a fix is released.
