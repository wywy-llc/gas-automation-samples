function doGet(e) {
  const template = HtmlService.createTemplateFromFile('hello');
  template.userName = e.parameter.name || 'ゲスト';
  template.now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  return template
    .evaluate()
    .setTitle('はじめての web アプリ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
