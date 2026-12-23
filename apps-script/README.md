# F-22 / F-30 GitHub Pages bridge

The report form is hosted by the GitHub Pages app in `index.html` and `f22f30.js`. Google Apps Script remains the backend for customer search, the `Maintenance_Reports` sheet, sequential Sl. No. assignment, template population, and Drive PDF export.

To enable the in-page form, update the existing Apps Script project with this folder's `Code.gs` and add `Bridge.html` as an HTML file named `Bridge`. Keep the existing `Index.html` in that Apps Script project for its current standalone route. Then update the existing web app deployment to a new version; the current `/exec` URL remains the endpoint embedded by GitHub Pages.

The bridge accepts messages only from `https://sathishccp.github.io` and local previews at `http://localhost:8000` / `http://127.0.0.1:8000`.
