function onOpen() {
  DocumentApp.getUi()
    .createMenu('Mock Trial Toolkit')
    .addItem('Open Sidebar', 'showSidebar')
    .addToUi();
}

function saveWitnessComment(commentData) {
  const props = PropertiesService.getDocumentProperties();
  const key = 'witnessComments';
  const existing = JSON.parse(props.getProperty(key) || '[]');

  commentData.annotationId = 'a_' + new Date().getTime();
  commentData.createdAt = new Date().toISOString();

  existing.push(commentData);
  props.setProperty(key, JSON.stringify(existing));

  return {
    success: true,
    message: 'Comment saved successfully.'
  };
}

function getWitnessComments(witnessId) {
  const props = PropertiesService.getDocumentProperties();
  const key = 'witnessComments';
  const existing = JSON.parse(props.getProperty(key) || '[]');

  return existing.filter(function(comment) {
    return comment.witnessId === witnessId;
  });
}

function showSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Mock Trial Toolkit');
  DocumentApp.getUi().showSidebar(html);
}

function openWitnessStatementDialog(witnessId) {
  const template = HtmlService.createTemplateFromFile('WitnessDialog');
  template.witness = getWitnessById(witnessId);

  const html = template
    .evaluate()
    .setWidth(760)
    .setHeight(650);

  DocumentApp.getUi().showModelessDialog(html, 'Witness Statement');
}

function insertStyledCitationAtCursor(linkData) {
  const doc = DocumentApp.getActiveDocument();
  const cursor = doc.getCursor();

  if (!cursor) {
    return {
      success: false,
      message: 'Place your cursor in the Google Doc where you want the citation inserted.'
    };
  }

  const element = cursor.getElement();

  if (element.getType() !== DocumentApp.ElementType.TEXT) {
    return {
      success: false,
      message: 'Cursor is not inside a text element. Try clicking into a paragraph first.'
    };
  }

  const text = element.asText();
  const offset = cursor.getOffset();

  const marker = '[Source: ' + linkData.witnessName + ' line ' + linkData.lineNumber + ']';

  text.insertText(offset, marker);

  const start = offset;
  const end = offset + marker.length - 1;

  text.setForegroundColor(start, end, '#1155cc');
  text.setUnderline(start, end, true);
  text.setBold(start, end, true);
  text.setBackgroundColor(start, end, '#eef4ff');

  Logger.log('Inserted citation: ' + JSON.stringify(linkData));

  return {
    success: true,
    message: 'Citation inserted at cursor for ' + linkData.witnessName + ', line ' + linkData.lineNumber + '.'
  };
}