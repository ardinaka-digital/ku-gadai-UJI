/**
 * ============================================================================
 * FILE          : Code.gs
 * MODULE        : Master Router SPA & Global Helpers (KU-GADAI Pro)
 * DEVELOPER     : ardinakadigital@gmail.com
 * ============================================================================
 */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('KU-GADAI Pro - Sistem Informasi Gadai')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createTemplateFromFile(filename).evaluate().getContent();
}