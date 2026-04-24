function doGet() {
  return HtmlService.createHtmlOutputFromFile('home');
}

// Função de apoio para incluir arquivos (navbar, footer)
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}