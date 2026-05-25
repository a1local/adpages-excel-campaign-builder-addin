# AdPages Campaign Builder for Excel

Microsoft Excel task pane add-in scaffold for building campaign URLs and checking Google Ads text lengths without sending workbook data anywhere.

## Scope

- Build a UTM-tagged URL from a base URL and campaign fields.
- Check headline rows against a 30 character limit.
- Check description rows against a 90 character limit.
- Copy generated URLs from the task pane.
- Keep all logic in the browser task pane. There are no app-level API calls, credentials, or remote data stores.

## Files

- `manifest.xml` is the Office add-in-only XML manifest for Excel.
- `src/taskpane.html` is the task pane UI.
- `src/taskpane.js` contains the local UTM and copy-length logic.
- `assets/icon-32.png` and `assets/icon-64.png` are development icon assets referenced by the manifest.
- `scripts/check-addin.mjs` runs dependency-free scaffold checks.

## Local Checks

```bash
npm --prefix integrations/microsoft-office/excel-adpages-campaign-builder run check
```

For a full Microsoft manifest validation pass, install or run the official validator:

```bash
npm --prefix integrations/microsoft-office/excel-adpages-campaign-builder run validate:manifest
```

## Local Sideloading Notes

The manifest points to:

```text
https://localhost:3000/src/taskpane.html
```

Before sideloading, serve this folder over trusted HTTPS on port `3000`, then upload or sideload `manifest.xml` into Excel. Office add-ins must load task pane pages from HTTPS for Office on the web and Microsoft Marketplace distribution.

## AppSource Readiness Notes

Before submission:

- Replace the placeholder `SupportUrl` with a real support page.
- Replace `SourceLocation` with the production HTTPS task pane URL.
- Replace icon URLs with the final production HTTPS icon URLs if the asset host path changes.
- Add final icons, screenshots, privacy policy, support URL, and marketplace listing copy.
- Run the official manifest validator in production mode.
- Test in Excel desktop, Excel on the web, and supported Mac/Windows clients.

Microsoft references used for this scaffold:

- Office add-in-only XML manifest overview: https://learn.microsoft.com/en-us/office/dev/add-ins/develop/xml-manifest-overview
- Manifest validation: https://learn.microsoft.com/en-us/office/dev/add-ins/testing/troubleshoot-manifest
- Office add-in running requirements: https://learn.microsoft.com/en-us/office/dev/add-ins/concepts/requirements-for-running-office-add-ins
- Manifest element ordering: https://learn.microsoft.com/en-us/office/dev/add-ins/develop/manifest-element-ordering

## Publisher

Built by [AdPages from A1 Local](https://a1local.com.au/extensions/) as a free, dependency-light resource for local-service marketers, web designers, and small business site owners.
