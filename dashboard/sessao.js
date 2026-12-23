// Início de sessão com a conta Microsoft da Quinta (biblioteca MSAL da Microsoft).
// Para mostrar as listas pede só "ler o SharePoint" e "ler o correio". A autorização para criar rascunhos e guardar ficheiros
// só se pede quando alguém carrega em "Gerar rascunho". Nenhuma delas permite enviar emails. O token fica no browser desta pessoa e só é enviado à Microsoft.

import { CONFIG } from "../js/config.js";

const AMBITOS = ["https://graph.microsoft.com/Sites.Read.All", "https://graph.microsoft.com/Mail.Read"];
const AMBITOS_RASCUNHO = ["https://graph.microsoft.com/Sites.Read.All", "https://graph.microsoft.com/Files.ReadWrite.All", "https://graph.microsoft.com/Mail.ReadWrite"];
let pca = null;
let doOutlook = null;   // dentro do Outlook: a conta com que ele está aberto

/** Prepara a sessão. Devolve true se já houver uma conta com sessão iniciada neste browser. */
export async function iniciar() {
  if (window.dashboardOutlook) {
    if (!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")) throw new Error("Este Outlook não permite entrar com a conta que já está aberta. Atualize o Outlook ou abra o dashboard no browser.");
    pca = await msal.createNestablePublicClientApplication({ auth: { clientId: CONFIG.clientId, authority: CONFIG.autoridade } });
    await token(AMBITOS);
    return true;
  }
  pca = new msal.PublicClientApplication({
    auth: { clientId: CONFIG.clientId, authority: CONFIG.autoridade, redirectUri: location.origin + location.pathname.replace(/index\.html$/, "") },
    cache: { cacheLocation: "localStorage" },   // para não pedir a sessão sempre que se abre o dashboard
  });
  await pca.initialize();
  const r = await pca.handleRedirectPromise();
  const conta = (r && r.account) || pca.getActiveAccount() || pca.getAllAccounts()[0] || null;
  if (conta) pca.setActiveAccount(conta);
  return !!conta;
}

export const entrar = () => pca.loginRedirect({ scopes: AMBITOS, prompt: pca.getActiveAccount() ? undefined : "select_account" });

/** Endereço da conta com que se entrou. */
export const conta = () => (doOutlook || (pca && pca.getActiveAccount()) || {}).username || "";

/** Esquece a conta neste browser, sem terminar a sessão do Outlook. */
export async function sair() { await pca.clearCache(); location.reload(); }

/** Token para o Graph. Se a Microsoft pedir para entrar outra vez, o erro traz precisaEntrar = true. */
export const obterToken = () => token(AMBITOS);
/** Token para criar rascunhos no correio e guardar documentos na pasta do evento. */
export async function obterTokenRascunho() {
  try { return await token(AMBITOS_RASCUNHO); }
  catch (e) { if (e.precisaEntrar) e.message = "A Microsoft não autorizou a criação de rascunhos. Carregue em Sair, entre outra vez e, se continuar, confirme se a permissão Mail.ReadWrite foi aprovada."; throw e; }
}
async function token(scopes) {
  if (window.dashboardOutlook) {
    // Da primeira vez, a Microsoft pode mostrar uma janela para aceitar.
    const r = await pca.acquireTokenSilent({ scopes }).catch(() => pca.acquireTokenPopup({ scopes }));
    doOutlook = r.account; return r.accessToken;
  }
  try { return (await pca.acquireTokenSilent({ scopes, account: pca.getActiveAccount() })).accessToken; }
  catch (e) { if (e instanceof msal.InteractionRequiredAuthError) e.precisaEntrar = true; throw e; }
}
