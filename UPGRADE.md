# Veritly v0.14

Base: upstream `0917fd540c77a4f1dada5820fa9a6136db5ecbf2` (`v0.14.96`).
The host build belongs to `packages/veritly-office/bridge` in Veritly.

## Licence audit

- Removed `ee/LICENSE` and `ee/README.md` (GenOffice Enterprise License).
- Removed `packages/pptx-engine/src/vendor/mtx/{LICENSE,README.md,index.ts,lzcomp.ts,ctf.ts}`
  and its decoder test. That existing decoder was MPL-2.0, outside the
  permissive-only gate. MTX-compressed embedded EOT fonts are unsupported;
  uncompressed EOT and bare sfnt remain supported.
- Reviewed every upstream package manifest: all 32 declare Apache-2.0,
  including the six newly added packages.
- The new WordNet notice is permissive. The changed OFL notice adds Monaspace
  and IBM Plex attribution. Unicode v3, Apache-2.0, OFL-1.1 and the MIT fixture
  notices remain. `LICENSE`, `NOTICE` and `ATTRIBUTION` remain.

## Fork changes

The 25 existing commits were reviewed and their required behavior reapplied.
Licence removal, attribution and host-agent registration retain separate
commits; the remaining changes are consolidated against the new APIs.
Readonly mode still disables formula execution and write authority while
allowing navigation. Host AI and Veritly branding remain; save cache refresh
still uses a complete bounded inventory, rather than viewport values.

The old IronCalc pin (`7134aed`, `bd36a10`) is superseded by exact 0.9.1
and fork `7389b766d2b93675e080eac964de245bd4ea5018` on
`veritly-v0.9.1-20261204`. Upstream's new XML pull parser supersedes our old
element-only iteration changes. The stdout protocol fix, optional cellStyles,
required-collection errors and xfId validation still needed porting.
No other carried behavior was dropped as redundant.
