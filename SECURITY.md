# Security Policy

## Supported versions

Only the latest `main` branch and the latest tagged release receive fixes.

## Reporting a vulnerability

Please do **not** open a public issue for security problems.

Use GitHub's private vulnerability reporting / Security Advisory for this repository, or contact the maintainer through GitHub. Do not include real invoice PDFs, invoice numbers, buyer/seller names, addresses, amounts, account credentials, tokens, or API keys in any report.

## Scope

This is a local Windows desktop application. It does not upload invoices, does not call a remote API, and does not require credentials. A useful security report would cover, for example:

- unsafe file handling or path traversal;
- unintended network access;
- arbitrary code execution through a malicious PDF;
- a release artifact or repository file that accidentally contains personal data or secrets.

## Handling personal data

The repository intentionally contains no real invoices or user configuration. If you believe personal data has been committed, report it privately and do not copy it into an issue. The data will be removed from the working tree and, where appropriate, from Git history.
