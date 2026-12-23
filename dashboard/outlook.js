// O dashboard aberto pelo botão do Outlook. Muda só o que o Outlook faz melhor do que um site:
// usa a conta que já está aberta (sem novo início de sessão) e abre os emails e os rascunhos na própria aplicação.

const noOutlook = window.Office ? await Promise.race([Office.onReady().then((i) => i.host === "Outlook"), new Promise((f) => setTimeout(() => f(false), 8000))]) : false;

if (noOutlook) window.dashboardOutlook = {
  /** Abre um email numa janela do Outlook. id: o do Graph. Devolve uma promessa: true se o Outlook aceitou. */
  abrir: (id) => new Promise((ok) => {
    try {
      const m = Office.context.mailbox;
      m.displayMessageFormAsync(m.convertToEwsId(id, Office.MailboxEnums.RestVersion.v2_0), (r) => ok(r.status === Office.AsyncResultStatus.Succeeded));
    } catch { ok(false); }
  }),
};

const p = new DOMParser().parseFromString(await (await fetch("index.html")).text(), "text/html");
document.body.replaceChildren(...p.body.children);
if (noOutlook) {
  document.body.classList.add("no-outlook");
  for (const s of document.querySelectorAll(".sair")) {
    const a = document.createElement("a");
    a.className = "lig"; a.href = "./"; a.target = "_blank"; a.rel = "noopener"; a.textContent = "Abrir em grande";
    s.replaceWith(a);
  }
}
await import("./dashboard.js");
