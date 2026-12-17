// Configuração da Quinta (nada aqui é segredo: são endereços e um identificador público da aplicação).
export const CONFIG = {
  // Identificador da aplicação "Monfalim Outlook" registada no Entra (portal Microsoft) da Quinta.
  clientId: "a7079af5-6392-4ef7-ac49-6d5a9c479709",
  // Inquilino (diretório) da Quinta: a aplicação só aceita contas da Quinta.
  autoridade: "https://login.microsoftonline.com/8bac0dec-1487-499e-b5a6-9f7b546bf19b",
  // Autorizações pedidas (delegadas: só o que a pessoa já consegue ver/fazer):
  // ler o SharePoint; gravar a ficha e os comprovativos na pasta do evento; ler o correio para encontrar os comprovativos.
  ambitos: ["https://graph.microsoft.com/Sites.Read.All", "https://graph.microsoft.com/Files.ReadWrite.All", "https://graph.microsoft.com/Mail.Read"],
  // Biblioteca "Documentos Partilhados" do site Gestão (é a pasta "Quinta de Monfalim Gestão - Documentos").
  site: "quintademonfalim.sharepoint.com:/sites/Gestao",
};
