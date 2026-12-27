/**
 * Pragati Portals Central Hub - Backend GS
 * Serves the central navigation hub linking all Pragati and Uptoskills portals.
 */

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Pragati All Portals Hub')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
