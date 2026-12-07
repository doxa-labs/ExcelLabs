# Security Policy

## Supported versions

Only the latest release on [NuGet](https://www.nuget.org/packages/Excel.Labs) gets security fixes. A fix ships as a new patch or minor release.

| Version | Security fixes |
| :-- | :-- |
| Latest release | ✅ Yes |
| Older releases | ❌ No. Upgrade to the latest release. |

Users of v3 can move to v4 without code changes: v4 keeps the v3 public API.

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
- XML injection, or a string that ends up as a formula (a string becomes text or a plain number, never a formula, also when it starts with `=`, `+`, `-` or `@`; only `ExcelFormula` writes a formula),
- generated files that Excel or other readers treat as harmful,
- crashes or unbounded memory use caused by input data.

Problems in your own application code, or in Excel itself, are out of scope. Problems in the demo apps are bugs, not vulnerabilities: report them as normal issues.
