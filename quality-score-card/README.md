# Boldr — Quality Score Card

Browser-based tool that turns a QA review spreadsheet into a per-agent and
per-team pass/fail score card. Everything runs client-side — no upload to a
server, no backend.

## Run it

```
npm install
npm run dev
```

Then open the printed local URL and upload a `.xlsx`/`.xls`/`.csv` export
containing `QA Quality %` and `QA Compliance` columns. Team rollups use the
built-in Boldr roster (grouped by manager/team captain).

## Build a static bundle

```
npm run build
```

Output goes to `dist/`, servable from any static host.

## Known dependency issue

The `xlsx` (SheetJS) package on npm has open high-severity advisories
(prototype pollution, ReDoS) with no patched release on the npm registry.
SheetJS ships fixes only via their own CDN. If that matters for your
deployment, swap the `xlsx` dependency for the pinned CDN tarball per
SheetJS's install instructions before shipping this beyond local/internal use.
