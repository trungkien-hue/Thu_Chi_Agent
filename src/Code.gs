/**
 * Code.gs
 * Chỉ chứa entry cho Web App:
 *  - doGet: trả về trang đăng nhập auth.html (hoặc health check)
 *  - renderApp: sau đăng nhập, trả về giao diện chính index.html
 *
 * Lưu ý:
 *  - KHÔNG khai báo lại CONFIG, SHEETS, smartHandle, callGeminiExtract...
 *    vì đã nằm trong DataModel.gs và Gemini.gs.
 */

/**
 * doGet:
 *  - ?health=1  → trả về text 'ok' để check tình trạng script
 *  - mặc định   → trả về giao diện đăng nhập (auth.html)
 */
function doGet(e) {
  if (e && String(e.parameter.health || '') === '1') {
    return ContentService.createTextOutput('ok');
  }

  return HtmlService
    .createHtmlOutputFromFile('auth')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Sau khi đăng nhập thành công, file auth.html sẽ gọi:
 *
 *   google.script.run
 *     .withSuccessHandler(function(html) {
 *        document.open();
 *        document.write(html);
 *        document.close();
 *     })
 *     .renderApp();
 *
 * Hàm này trả về HTML của giao diện chính (index.html).
 */
function renderApp() {
  return HtmlService
    .createHtmlOutputFromFile('index')
    .getContent();
}
