# Security policy

## Scope and support

This repository contains Word VBA source, RibbonX XML, Python utilities, DOCX fixtures, and documentation. It is an authoring and conversion aid, not a security boundary or a production document sanitization service.

Security fixes are considered for the current development branch and the latest maintained release, if one is declared. At this stage, there is no formal stable release channel.

## Reporting a vulnerability

**Do not report an exploitable vulnerability in a public issue.**

Use GitHub's private vulnerability reporting feature for this repository if it is enabled. If private reporting is unavailable, contact the repository owner through a private channel listed on their GitHub profile. Include:
- affected branch, commit, and file;
- a concise description of the impact;
- steps to reproduce using a non-sensitive test document;
- any proposed mitigation.

Do not attach confidential DOCX files, personal data, credentials, or unpublished publication content. A maintainer may request a minimal synthetic reproduction.

## Security expectations

- Treat DOCX files from untrusted sources as untrusted input.
- Run Python utilities on copies of documents and retain the originals.
- Do not enable macros from an unreviewed template or source archive.
- Do not weaken Word's global macro security configuration.
- Use trusted locations or organization-approved signing and deployment practices where available.
- Review changes to VBA, Ribbon XML, Python ZIP/XML handling, and GitHub Actions workflows with particular care.
- Pin or review third-party actions and dependencies before using this project in a sensitive environment.
- Never commit passwords, access tokens, signing keys, private documents, or personal information.

## Response process

The maintainer should acknowledge a private report, reproduce the issue, assess impact, prepare a fix, and coordinate disclosure with the reporter. No response-time SLA is promised. Do not publish exploit details before a fix or mitigation is available.
