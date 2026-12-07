# Security Policy

## Supported versions

| Version | Security fixes |
| :-- | :-- |
| 4.x | ✅ Yes |
| 3.0.x | ✅ Until the first 4.x release is on NuGet. v4 keeps the v3 public API, so upgrading is the fix path after that. |
| < 3.0 | ❌ No. Upgrade to the latest version. |

Fixes go into the latest minor release of a supported major version. We do not patch older minor releases.

## Reporting a vulnerability

**Do not open a public issue, discussion or pull request for a security problem.**

Report it privately with GitHub's private vulnerability reporting:

1. Open the [Security tab](https://github.com/doxa-labs/ExcelLabs/security) of this repository.
2. Click **Report a vulnerability**.
3. Fill in the form. The report is visible only to you and the maintainers.

Direct link: <https://github.com/doxa-labs/ExcelLabs/security/advisories/new>

Please include:

- the Excel.Labs version and the .NET runtime you use,
- the smallest code sample or input that shows the problem,
- what an attacker can do with it (for example: write outside the target folder, produce a file that harms the reader).

## What happens next

1. We confirm that we received the report in the advisory thread.
2. We reproduce the problem and agree on the severity with you.
3. We fix it in a private fork, release a new package on NuGet and publish the advisory. If you want, the advisory credits you.

Please keep the details private until the advisory is published.

## Scope

Excel.Labs writes `.xlsx` files and has no package dependencies. These are in scope:

- writing outside the target folder (path traversal through `title` or `path`),
- XML or formula injection that the library should escape,
- generated files that Excel or other readers treat as harmful,
- crashes or unbounded memory use caused by input data.

Problems in your own application code, or in Excel itself, are out of scope. Problems in the demo apps are bugs, not vulnerabilities: report them as normal issues.
