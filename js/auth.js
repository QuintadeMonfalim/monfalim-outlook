// Início de sessão "dentro do Outlook" (Nested App Authentication, biblioteca MSAL da Microsoft).
// Usa a conta com que o Outlook já está aberto. Pede só a autorização indicada em config.js (ler o SharePoint).
// O token fica guardado pela MSAL na memória do Outlook; nunca é enviado para outro sítio que não a Microsoft.

import { CONFIG } from "./config.js";

let pca = null;

export async function obterToken() {
  if (!pca) {
    if (!window.Office || !Office.context.requirements.isSetSupported("NestedAppAuth", "1.1"))
      throw new Error("Este Outlook não permite o início de sessão do suplemento. Atualize o Outlook ou use o Outlook na web.");
    if (CONFIG.clientId.startsWith("PREENCHER")) throw new Error("Falta o identificador da aplicação (config.js).");
    pca = await msal.createNestablePublicClientApplication({ auth: { clientId: CONFIG.clientId, authority: CONFIG.autoridade } });
  }
  const pedido = { scopes: CONFIG.ambitos };
  try {
    return (await pca.acquireTokenSilent(pedido)).accessToken;
  } catch (e) {
    // Primeira vez (ou autorização retirada): a Microsoft mostra a janela para aceitar.
    return (await pca.acquireTokenPopup(pedido)).accessToken;
  }
}
