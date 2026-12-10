// Office Script — gera o dados_afaz_analise.json a partir da aba "qAfaz_Analise"
// (planilha Analise_Afaz.xlsx, enviada como analise_afaz.xlsx). NOVO (10/12/2026).
// Cada linha vira um item compacto; o painel (aba "AFAZ Análise") faz as contas:
//   AFAZ em esteira (Execução = Em Esteira), AFAZ analisados (fora Resolvido,
//   Finalizado, Pendência Claro e Devolvido), Material + Mão de Obra x Mão de Obra
//   (coluna Demanda), Backlog x Entrante (coluna Carteira), status e componentes.

function main(workbook: ExcelScript.Workbook): string {
  let ws = workbook.getWorksheet("qAfaz_Analise");
  if (!ws) {
    const todas = workbook.getWorksheets();
    for (let i = 0; i < todas.length; i++) {
      if (todas[i].getName().trim().toLowerCase().replace(/\s+/g, "_") === "qafaz_analise") { ws = todas[i]; break; }
    }
  }
  if (!ws) return JSON.stringify({ erro: 'Aba "qAfaz_Analise" não encontrada' });
  const rg = ws.getUsedRange();
  if (!rg) return JSON.stringify({ erro: "Aba qAfaz_Analise vazia" });
  const v = rg.getValues();
  return JSON.stringify(montarAnalise(v));
}

function normAn(x: string | number | boolean): string {
  return (x === null || x === undefined) ? "" :
    String(x).normalize("NFD").replace(/[̀-ͯ]/g, "").trim().toLowerCase().replace(/\s+/g, " ");
}

function txtAn(x: string | number | boolean): string {
  return (x === null || x === undefined) ? "" : String(x).trim();
}

function dataAn(x: string | number | boolean): string {
  if (x === null || x === undefined || x === "") return "";
  if (typeof x === "number") return new Date(Math.round((x - 25569) * 86400000)).toISOString().slice(0, 10);
  const m = String(x).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return m[3] + "-" + m[2].padStart(2, "0") + "-" + m[1].padStart(2, "0");
  return String(x).slice(0, 10);
}

function montarAnalise(v: (string | number | boolean)[][]): { geradoEm: string, fonte: string, total: number, itens: { [k: string]: string | number }[] } {
  const cab = v[0] || [];
  const col = (nome: string): number => {
    for (let j = 0; j < cab.length; j++) if (normAn(cab[j]) === normAn(nome)) return j;
    return -1;
  };
  const C = {
    id: col("id"), pr: col("Prioridade"), s: col("Site"), st: col("Status"), ts: col("Tipo Site"),
    ar: col("Área Padronizada"), ar2: col("Área/Sistema"), ca: col("Carteira"), ex: col("Execução"),
    dm: col("Demanda"), co: col("Componentes"), sv: col("Serviço"), ti: col("Titulo Corrigido"), ti2: col("Titulo"),
    resp: col("Responsável"), ab: col("Abertura"), mo: col("Modelo")
  };
  const pega = (l: (string | number | boolean)[], j: number): string => j >= 0 ? txtAn(l[j]) : "";
  const itens: { [k: string]: string | number }[] = [];
  for (let i = 1; i < v.length; i++) {
    const l = v[i];
    const id = pega(l, C.id);
    if (!id && !pega(l, C.s)) continue;
    itens.push({
      id: id, pr: pega(l, C.pr), s: pega(l, C.s), st: pega(l, C.st), ts: pega(l, C.ts),
      ar: pega(l, C.ar) || pega(l, C.ar2), ca: pega(l, C.ca), ex: pega(l, C.ex), dm: pega(l, C.dm),
      co: pega(l, C.co), sv: pega(l, C.sv), mo: pega(l, C.mo), ti: pega(l, C.ti) || pega(l, C.ti2),
      resp: pega(l, C.resp), ab: C.ab >= 0 ? dataAn(l[C.ab]) : ""
    });
  }
  return { geradoEm: new Date().toISOString(), fonte: "Analise_Afaz.xlsx (aba qAfaz_Analise)", total: itens.length, itens: itens };
}
