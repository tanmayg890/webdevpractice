/**
 * PA Blog Intelligence — Competitive Intelligence Web App
 * ------------------------------------------------------------------
 * A single-page executive briefing built on Google Apps Script HTML
 * Service. All analytical data is embedded at serve time (Data.html),
 * so the client makes zero round-trips after the initial load — every
 * section switch, search and filter is instant.
 *
 * Source of truth: PA_Blog_Analysis.xlsx
 * Data is regenerated verbatim from the workbook by build_data.py.
 */

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('PA Blog Intelligence')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Inlines a project file (CSS / JS / data) into the served page. */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
