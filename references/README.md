# Internal References — ITR CA Report

This folder contains notes used during the development of the skill.

For user-facing documentation see:
- [../README.md](../README.md)
- [../docs/USAGE.md](../docs/USAGE.md)
- [../SKILL.md](../SKILL.md)

## Core Principles

- Numbers come **only** from the filed ITR JSON.
- All footnotes, disclaimers, and CA wording are mandatory.
- The skill must work generically for any 44AD proprietorship using ITR-3 + ITR-4.

## Output Contract

The generator must always produce:

- Two .docx files named `ITR_Report_AY_XXXX-XX.docx`
- (Best effort) matching PDFs
- All the standard sections with exact wording as defined in SKILL.md

## Version History

- v2.0 — Full generic parser, CLI flags for customization, portable paths, public GitHub release
- v1.x — Initial implementation (hard-coded for specific assessee)
