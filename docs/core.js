/* Núcleo de cálculo do Rateio por GP — domínio puro + leitura/escrita de .xlsx.
 *
 * Arquitetura: este módulo NÃO conhece o DOM. Toda a lógica testável vive aqui.
 * A interface (app.js) e os testes (tests/) consomem a API exportada abaixo.
 *
 * UMD: no navegador expõe `window.RateioCore` (usando o XLSX global já carregado);
 * no Node é importável via `require('./core.js')` (carrega o SheetJS vendorizado).
 */
(function (root, factory) {
  "use strict";
  if (typeof module === "object" && module.exports) {
    module.exports = factory(require("./vendor/xlsx.full.min.js"));
  } else {
    root.RateioCore = factory(root.XLSX);
  }
})(typeof self !== "undefined" ? self : this, function (XLSX) {
  "use strict";

  // ---- Configuração de colunas da planilha TS ----
  const COLUNAS = {
    id: ["id colaborador", "id do colaborador", "id colab", "matricula"],
    nome: ["nome colaborador", "nome do colaborador", "colaborador", "nome"],
    mes: ["mes", "mes referencia", "competencia", "mes/ano"],
    gp: ["gp", "centro de custo", "cc", "numero gp"],
    horas: ["horas trabalhadas", "horas trab", "horas"],
    proporcao: ["proporcao de hora", "proporcao da hora", "proporcao das horas", "proporcao"],
  };
  const OBRIGATORIAS = ["nome", "mes", "gp", "horas", "proporcao"];
  const COLUNAS_PESSOAS = {
    id: ["id colaborador", "id do colaborador", "id colab", "matricula", "id"],
    nome: ["nome colaborador", "nome do colaborador", "colaborador", "funcionario", "segurado", "nome"],
    valor: ["valor", "valor segurado", "valor funcionario", "valor ferias", "valor plano", "mensalidade"],
  };

  // ---- Utilitários puros ----
  function norm(t) {
    if (t === null || t === undefined) return "";
    let s = String(t).trim().toLowerCase();
    s = s.normalize("NFKD").replace(/[̀-ͯ]/g, "");
    return s.replace(/\s+/g, " ");
  }

  function mesKey(v) {
    if (v === null || v === undefined || v === "") return null;
    if (v instanceof Date && !isNaN(v)) {
      return `${v.getFullYear().toString().padStart(4, "0")}-${(v.getMonth() + 1).toString().padStart(2, "0")}`;
    }
    const s = String(v).trim();
    let m = s.match(/^(\d{4})[-/](\d{1,2})/);
    if (m) return `${(+m[1]).toString().padStart(4, "0")}-${(+m[2]).toString().padStart(2, "0")}`;
    m = s.match(/^(\d{1,2})[-/](\d{4})/);
    if (m) return `${(+m[2]).toString().padStart(4, "0")}-${(+m[1]).toString().padStart(2, "0")}`;
    return null;
  }

  function toFloat(v) {
    if (v === null || v === undefined || v === "") return 0;
    if (typeof v === "number") return isFinite(v) ? v : 0;
    let s = String(v).trim().replace(/R\$/g, "").replace(/\s/g, "");
    if (s.includes(",") && s.includes(".")) s = s.replace(/\./g, "").replace(",", ".");
    else if (s.includes(",")) s = s.replace(",", ".");
    const n = parseFloat(s);
    return isNaN(n) ? 0 : n;
  }

  function round(n, d) {
    const f = 10 ** d;
    return Math.round((n + Number.EPSILON) * f) / f;
  }

  function sanitizar(s) {
    return String(s).replace(/[\\/:*?"<>|]+/g, "_").trim();
  }

  function nomeArquivoSaida(mk, seguradora, codigo) {
    const [ano, mes] = mk.split("-");
    return `${ano.slice(2)}-${mes}-${sanitizar(seguradora)}-${sanitizar(codigo)}.xlsx`;
  }

  // ---- Leitura da planilha TS ----
  function carregarTS(workbook) {
    if (!workbook || !Array.isArray(workbook.SheetNames)) {
      throw new Error("Arquivo inválido ou não é uma planilha.");
    }
    for (const nomeAba of workbook.SheetNames) {
      const ws = workbook.Sheets[nomeAba];
      const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false });
      let linhaCab = -1, mapa = null;
      for (let i = 0; i < Math.min(15, aoa.length); i++) {
        const normalizados = {};
        aoa[i].forEach((c, idx) => { if (c !== null && c !== undefined) normalizados[norm(c)] = idx; });
        const m = {};
        for (const [logico, sin] of Object.entries(COLUNAS)) {
          for (const s of sin) if (s in normalizados) { m[logico] = normalizados[s]; break; }
        }
        if (OBRIGATORIAS.every((c) => c in m)) { linhaCab = i; mapa = m; break; }
      }
      if (linhaCab < 0) continue;

      const linhas = [];
      for (let r = linhaCab + 1; r < aoa.length; r++) {
        const row = aoa[r];
        const get = (col) => { const i = mapa[col]; return (i !== undefined && i < row.length) ? row[i] : null; };
        const nome = get("nome"), gp = get("gp"), mk = mesKey(get("mes"));
        if (nome === null && gp === null && mk === null) continue;
        if (mk === null || gp === null) continue;
        const id = get("id");
        linhas.push({
          id: id !== null && id !== undefined ? String(id).trim() : "",
          nome: nome !== null && nome !== undefined ? String(nome).trim() : "",
          mes_key: mk,
          gp: gp,
          horas: toFloat(get("horas")),
          proporcao: toFloat(get("proporcao")),
        });
      }
      if (linhas.length) {
        const meses = [...new Set(linhas.map((l) => l.mes_key))].sort();
        return { linhas, aba: nomeAba, meses };
      }
    }
    throw new Error(
      "Não encontrei uma aba com as colunas da planilha TS " +
      "(Nome Colaborador, Mês, GP, Horas Trabalhadas e Proporção de Hora)."
    );
  }

  function colaboradores(ts, mk) {
    const vistos = new Map();
    for (const l of ts.linhas) {
      if (l.mes_key !== mk) continue;
      const chave = l.id || l.nome;
      if (!vistos.has(chave)) vistos.set(chave, { id: l.id, nome: l.nome });
    }
    return [...vistos.values()].sort((a, b) => (a.nome || "").localeCompare(b.nome || "", "pt-BR"));
  }

  function encontrarColaborador(lista, pessoa) {
    const colaboradores = Array.isArray(lista) ? lista : [];
    const id = String(pessoa?.id || "").trim().replace(/^0+(?=\d)/, "");
    const nome = norm(pessoa?.nome || "");

    const porId = colaboradores.find((colaborador) => {
      const idColaborador = String(colaborador.id || "").trim().replace(/^0+(?=\d)/, "");
      return id && idColaborador === id;
    });
    if (porId) return porId;

    const porNome = colaboradores.find((colaborador) => norm(colaborador.nome || "") === nome);
    if (porNome) return porNome;

    const particulas = new Set(["da", "das", "de", "do", "dos", "e"]);
    const tokens = (valor) => norm(valor)
      .split(" ")
      .filter((token) => token && !particulas.has(token));
    const tokensPessoa = tokens(pessoa?.nome || "");
    if (tokensPessoa.length < 2) return null;

    const compativeis = colaboradores.filter((colaborador) => {
      const tokensColaborador = tokens(colaborador.nome || "");
      if (tokensColaborador.length < 2) return false;
      const menor = tokensPessoa.length <= tokensColaborador.length
        ? tokensPessoa
        : tokensColaborador;
      const maior = new Set(
        tokensPessoa.length <= tokensColaborador.length
          ? tokensColaborador
          : tokensPessoa
      );
      return menor.every((token) => maior.has(token));
    });
    return compativeis.length === 1 ? compativeis[0] : null;
  }

  // ---- Leitura de uma lista simples de pessoas/valores para preencher a UI ----
  function carregarPessoas(workbook) {
    if (!workbook || !Array.isArray(workbook.SheetNames)) {
      throw new Error("Arquivo inválido ou não é uma planilha/lista.");
    }
    for (const nomeAba of workbook.SheetNames) {
      const ws = workbook.Sheets[nomeAba];
      const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: false });
      let linhaCab = -1, mapa = null;
      for (let i = 0; i < Math.min(10, aoa.length); i++) {
        const normalizados = {};
        aoa[i].forEach((c, idx) => { if (c !== null && c !== undefined) normalizados[norm(c)] = idx; });
        const m = {};
        for (const [logico, sin] of Object.entries(COLUNAS_PESSOAS)) {
          for (const s of sin) if (s in normalizados) { m[logico] = normalizados[s]; break; }
        }
        if ("nome" in m && "valor" in m) { linhaCab = i; mapa = m; break; }
      }
      if (linhaCab < 0) continue;

      const pessoas = [];
      for (let r = linhaCab + 1; r < aoa.length; r++) {
        const row = aoa[r];
        const get = (col) => { const i = mapa[col]; return (i !== undefined && i < row.length) ? row[i] : null; };
        const nome = get("nome");
        const valor = toFloat(get("valor"));
        if ((nome === null || nome === undefined || String(nome).trim() === "") && valor === 0) continue;
        if (nome === null || nome === undefined || String(nome).trim() === "") continue;
        const id = get("id");
        pessoas.push({
          id: id !== null && id !== undefined ? String(id).trim() : "",
          nome: String(nome).trim(),
          valor,
        });
      }
      if (pessoas.length) return { pessoas, aba: nomeAba };
    }
    throw new Error("Não encontrei colunas de Nome e Valor na lista importada.");
  }

  // Lê duas colunas copiadas de uma planilha: identificador/nome e valor.
  function parsePessoasColadas(texto) {
    if (typeof texto !== "string" || !texto.trim()) return [];
    const itens = [];
    for (const linha of texto.split(/\r?\n/)) {
      if (!linha.trim()) continue;
      const colunas = linha.includes("\t") ? linha.split("\t") : linha.split(";");
      if (colunas.length < 2) continue;
      const chave = String(colunas[0] || "").trim();
      const valorBruto = String(colunas[colunas.length - 1] || "").trim();
      if (!chave || !/\d/.test(valorBruto)) continue;
      itens.push({ chave, valor: toFloat(valorBruto) });
    }
    return itens;
  }

  function parseBoletoSulAmerica(texto) {
    if (typeof texto !== "string" || !/SUL\s*AMERICA/i.test(texto)) {
      throw new Error("O PDF não foi reconhecido como uma fatura da SulAmérica.");
    }
    const limpo = texto
      .replace(/\u00a0/g, " ")
      .replace(/\r/g, "")
      .replace(/[ \t]+/g, " ");

    const competencia = limpo.match(
      /Compet[eê]ncia:\s*(\d{2}\/\d{2}\/\d{4})\s+(?:A|a)\s+(\d{2}\/\d{2}\/\d{4})/i
    );
    const fimCompetencia = competencia?.[2] || "";
    const partesFim = fimCompetencia.split("/");
    const mes = partesFim.length === 3 ? `${partesFim[2]}-${partesFim[1]}` : "";

    const valor = limpo.match(/VALOR TOTAL:\s*(?:R\$\s*)?([\d.]+,\d{2})/i)
      || limpo.match(/\(=\)\s*Valor Cobrado\s*\n\s*(?:R\$\s*)?([\d.]+,\d{2})/i)
      || limpo.match(/\bValor do Documento\s*\n\s*(?:[A-Z]{2,4}\s+)?R\$\s*([\d.]+,\d{2})/i);
    const vencimento = limpo.match(/Vencimento[^\d\n]*(?:\n[^\n]*)?(\d{2}\/\d{2}\/\d{4})/i);
    const documento = limpo.match(
      /N[úu]mero do Documento[^\n]*\n[^\n]*?\b(\d{10,})\b/i
    ) || limpo.match(/\b(75777\d{9})\b/);
    const contrato = limpo.match(/Empresa:\s*([0-9]+-[A-Z0-9-]+)/i)
      || limpo.match(/Pagador:\s*\n?\s*([A-Z0-9]+)\s*-/i);
    const empresa = limpo.match(/Raz[aã]o Social:\s*([^\n]+)/i)
      || limpo.match(/Pagador:\s*\n?\s*[A-Z0-9]+\s*-\s*([^\n]+)/i);

    const pessoas = [];
    const totalFamilia = /Total da Fam[ií]lia:\s*R\$\s*([\d.]+,\d{2})/gi;
    let inicioSegmento = 0;
    let totalMatch;
    while ((totalMatch = totalFamilia.exec(limpo)) !== null) {
      const segmento = limpo.slice(inicioSegmento, totalMatch.index);
      const titular = /(\d{17})\s+(.+?)\s+(\d{3}\.\d{3}\.\d{3}-\d{2})\s+(\d{6,})\s+\d{2}\/\d{2}\/\d{4}\s+\d{1,3}\s+TITULAR\b/gi;
      let titularMatch;
      let ultimoTitular = null;
      while ((titularMatch = titular.exec(segmento)) !== null) ultimoTitular = titularMatch;

      if (ultimoTitular) {
        const nome = ultimoTitular[2]
          .replace(/^\d{5}-[A-ZÀ-Ý]+(?:\s+\d+)?\s+/i, "")
          .replace(/\s+/g, " ")
          .trim();
        pessoas.push({
          id: ultimoTitular[4],
          nome,
          cpf: ultimoTitular[3],
          valor: toFloat(totalMatch[1]),
        });
      }
      inicioSegmento = totalFamilia.lastIndex;
    }

    const totalGeral = limpo.match(/Total Geral:\s*R\$\s*([\d.]+,\d{2})/i);
    const qtdSegurados = limpo.match(/Total de Segurados:\s*(\d+)/i);
    const totalFamilias = round(pessoas.reduce((soma, pessoa) => soma + pessoa.valor, 0), 2);

    if (!valor || !mes || !pessoas.length) {
      throw new Error(
        "A fatura SulAmérica foi reconhecida, mas não encontrei competência, valor total e famílias de segurados."
      );
    }

    return {
      seguradora: "SulAmérica",
      codigo_boleto: documento?.[1] || contrato?.[1] || "",
      contrato: contrato?.[1] || "",
      empresa: empresa?.[1]?.trim() || "",
      competencia_inicio: competencia?.[1] || "",
      competencia_fim: fimCompetencia,
      mes,
      vencimento: vencimento?.[1] || "",
      valor_boleto: toFloat(valor[1]),
      pessoas,
      total_familias: totalFamilias,
      total_geral_relatorio: totalGeral ? toFloat(totalGeral[1]) : totalFamilias,
      qtd_segurados: qtdSegurados ? Number(qtdSegurados[1]) : null,
    };
  }

  function parseBoletoBradesco(texto) {
    if (
      typeof texto !== "string"
      || !/BRADESCO\s+SA[UÚ]DE\s*-\s*FATURA\s+T[EÉ]CNICA/i.test(texto)
    ) {
      throw new Error("O PDF não foi reconhecido como uma fatura técnica da Bradesco Saúde.");
    }

    const limpo = texto
      .replace(/\u00a0/g, " ")
      .replace(/\r/g, "")
      .replace(/[ \t]+/g, " ");

    const competencia = limpo.match(
      /\bM[EÉ]DICA\s+(\d{2}\/\d{4})\s+\d+\s+Subfatura\b/i
    ) || limpo.match(
      /Fatura\s+M\/A[\s\S]{0,250}?\b(\d{2}\/\d{4})\b/i
    );
    const mes = competencia ? mesKey(competencia[1]) : null;

    const premio = limpo.match(
      /Pr[eê]mio\s+Total[\s\S]{0,180}?\bR\$\s*\**\s*([\d.]+,\d{2})/i
    ) || limpo.match(
      /Valor\s+do\s+Documento[\s\S]{0,180}?\*+\s*([\d.]+,\d{2})/i
    );
    const apoliceFatura = limpo.match(/\b(\d{10})\s+(\d{9})\s+SF\d+\b/i);
    const empresa = limpo.match(/Estipulante\s+([^\n]+?)\s+Ramo\b/i);
    const vencimento = limpo.match(
      /Vencimento[^\n]*\n[^\n]*?(\d{2}\/\d{2}\/\d{4})/i
    );
    const vigencia = limpo.match(
      /In[ií]cio\s+de\s+Vig[eê]ncia[^\n]*\nDE\s+(\d{2}[./]\d{2}[./]\d{4})\s+A\s+(\d{2}[./]\d{2}[./]\d{4})/i
    );

    const familias = new Map();
    let qtdSegurados = 0;
    for (const linha of limpo.split("\n")) {
      const registro = linha.trim().replace(/\s+/g, " ");
      const item = registro.match(
        /^(\d{6,10})\/(\d{2})\s+(.+?)\s+\d{2}\/\d{2}\/\d{4}\s+(?:MAS|FEM)\b.*?\b(\d{2}\/\d{4})\s+([\d.]+,\d{2})\s+([\d.]+,\d{2})$/i
      );
      if (!item) continue;
      if (mes && mesKey(item[4]) !== mes) continue;

      const idFamilia = item[1];
      const sufixo = item[2];
      const nome = item[3].trim();
      const valor = toFloat(item[5]);
      const familia = familias.get(idFamilia) || {
        id: idFamilia,
        nome: "",
        cpf: "",
        valor: 0,
      };
      familia.valor += valor;
      if (sufixo === "00") familia.nome = nome;
      familias.set(idFamilia, familia);
      qtdSegurados += 1;
    }

    const pessoas = [...familias.values()]
      .filter((familia) => familia.nome)
      .map((familia) => ({
        id: `CERT-${familia.id}`,
        nome: familia.nome,
        cpf: "",
        valor: round(familia.valor, 2),
      }));
    const totalFamilias = round(
      pessoas.reduce((soma, pessoa) => soma + pessoa.valor, 0),
      2
    );

    if (!premio || !mes || !pessoas.length) {
      throw new Error(
        "A fatura Bradesco Saúde foi reconhecida, mas não encontrei competência, valor total e famílias de segurados."
      );
    }

    return {
      seguradora: "Bradesco Saúde",
      codigo_boleto: apoliceFatura?.[2] || "",
      contrato: apoliceFatura?.[1] || "",
      empresa: empresa?.[1]?.trim() || "",
      competencia_inicio: vigencia?.[1]?.replace(/\./g, "/") || competencia[1],
      competencia_fim: vigencia?.[2]?.replace(/\./g, "/") || "",
      mes,
      vencimento: vencimento?.[1] || "",
      valor_boleto: toFloat(premio[1]),
      pessoas,
      total_familias: totalFamilias,
      total_geral_relatorio: totalFamilias,
      qtd_segurados: qtdSegurados,
    };
  }

  function parseBoletoAmil(texto) {
    const limpo = String(texto || "").replace(/\u00a0/g, " ").replace(/\r/g, "").replace(/[ \t]+/g, " ");
    if (!/Operadora:\s*AMIL\b/i.test(limpo) || !/Demonstrativo Anal[ií]tico de Faturamento/i.test(limpo)) {
      throw new Error("O PDF não foi reconhecido como um demonstrativo de beneficiários da Amil.");
    }
    const competencia = limpo.match(/Mensalidade\s*-\s*(\d{2}\/\d{4})/i);
    const contrato = limpo.match(/Contrato\s+(\d+)\s*-\s*([^\n]+)/i);
    const fiscal = limpo.match(/N\.\s*Fiscal\s+(\d+)/i);
    const vencimento = limpo.match(/Vencimento\s+(\d{2}\/\d{2}\/\d{4})/i);
    const total = limpo.match(/Total Geral\s*(?:R\$\s*)?([\d.]+,\d{2})/i);
    const quantidade = limpo.match(/Total Contrato(?:\s+Valor:\s*[\d.]+,\d{2})?\s+(\d+)\s+Titulares:\s*(\d+)/i);
    const totalContrato = limpo.match(/Total Contrato\s+Valor:\s*([\d.]+,\d{2})/i);
    const valorAmil = (valor) => toFloat(valor.replace(/^(.+)-$/, "-$1"));
    const familias = new Map();
    const beneficiarios = new Set();
    for (const linha of limpo.split("\n")) {
      // Matrícula funcional liga titular e dependentes; pode ter zeros iniciais omitidos.
      const r = linha.trim().match(/^(\d{9})\s+(.+?)\s*(\d{1,11})\s+(\d{11})\s+AMIL\s+.+?\s+([TDA])\s+\d{1,3}\s+.*?\s+(-?[\d.]+,\d{2}-?)(?:\s+(-?[\d.]+,\d{2}-?))?$/i);
      if (!r) continue;
      const chave = r[3].padStart(11, "0");
      const familia = familias.get(chave) || { titular: "", nome: "", cpf: "", soma: 0, total: null };
      familia.soma += valorAmil(r[6]);
      if (r[5].toUpperCase() === "T") {
        if (familia.titular && (familia.titular !== r[1] || familia.cpf !== r[4])) {
          throw new Error("A Amil contém titulares duplicados na mesma matrícula. Confira o relatório.");
        }
        familia.titular = r[1];
        familia.nome = r[2].trim();
        familia.cpf = r[4];
        if (r[7]) {
          const totalFamilia = valorAmil(r[7]);
          if (familia.total !== null && familia.total !== totalFamilia) {
            throw new Error("A Amil contém totais diferentes para a mesma família. Confira o relatório.");
          }
          familia.total = totalFamilia;
        }
      }
      familias.set(chave, familia);
      beneficiarios.add(r[1]);
    }
    const pessoas = [...familias.values()].map((f) => {
      if (!f.nome) throw new Error("Há dependentes Amil sem titular identificado. Importe o relatório completo.");
      if (f.total !== null && Math.abs(round(f.soma, 2) - f.total) > 0.01) {
        throw new Error("O total de uma família Amil difere dos beneficiários lidos. Confira se o relatório está completo.");
      }
      return { id: `AMIL-${f.cpf}`, nome: f.nome, cpf: f.cpf, valor: f.total === null ? round(f.soma, 2) : f.total };
    });
    if (!competencia || !total || !fiscal || !pessoas.length) {
      throw new Error("O relatório Amil foi reconhecido, mas faltam competência, nota fiscal, total ou titulares.");
    }
    if (quantidade && (beneficiarios.size !== +quantidade[1] || pessoas.length !== +quantidade[2])) {
      throw new Error("A quantidade de beneficiários Amil lidos difere do relatório. Importe todas as páginas.");
    }
    const totalFamilias = round(pessoas.reduce((s, p) => s + p.valor, 0), 2);
    if (totalContrato && totalFamilias !== toFloat(totalContrato[1])) {
      throw new Error("A soma das famílias Amil difere do total do contrato. Confira se o relatório está completo.");
    }
    return {
      seguradora: "Amil", codigo_boleto: fiscal[1], contrato: contrato?.[1] || "",
      empresa: contrato?.[2]?.trim() || "", competencia_inicio: competencia[1], competencia_fim: "",
      mes: mesKey(competencia[1]), vencimento: vencimento?.[1] || "",
      valor_boleto: toFloat(total[1]), pessoas, total_familias: totalFamilias,
      total_geral_relatorio: toFloat(total[1]), qtd_segurados: beneficiarios.size,
    };
  }

  function parseBoletoPdfText(texto) {
    if (/Operadora:\s*AMIL\b/i.test(String(texto || ""))) return parseBoletoAmil(texto);
    if (/SUL\s*AMERICA/i.test(String(texto || ""))) return parseBoletoSulAmerica(texto);
    if (/BRADESCO\s+SA[UÚ]DE\s*-\s*FATURA\s+T[EÉ]CNICA/i.test(String(texto || ""))) {
      return parseBoletoBradesco(texto);
    }
    throw new Error("Ainda não reconheço o layout deste boleto.");
  }

  function combinarBoletos(lista) {
    const boletos = Array.isArray(lista) ? lista.filter(Boolean) : [];
    if (!boletos.length) throw new Error("Selecione ao menos um boleto em PDF.");

    const meses = [...new Set(boletos.map((boleto) => boleto.mes).filter(Boolean))];
    if (meses.length !== 1 || boletos.some((boleto) => !boleto.mes)) {
      throw new Error("Todos os boletos precisam ter a mesma competência.");
    }

    const valoresUnicos = (campo) => [...new Set(
      boletos.map((boleto) => String(boleto[campo] || "").trim()).filter(Boolean)
    )];
    const pessoasPorChave = new Map();

    boletos.forEach((boleto) => {
      (boleto.pessoas || []).forEach((pessoa) => {
        const id = String(pessoa.id || "").trim();
        const idNormalizado = id.replace(/^0+(?=\d)/, "");
        const cpf = String(pessoa.cpf || "").replace(/\D/g, "");
        const chave = idNormalizado
          ? `id:${idNormalizado}`
          : cpf
            ? `cpf:${cpf}`
            : `nome:${norm(pessoa.nome || "")}`;
        if (!chave || chave === "nome:") return;

        const existente = pessoasPorChave.get(chave);
        if (existente) {
          existente.valor = round(existente.valor + toFloat(pessoa.valor), 2);
          return;
        }
        pessoasPorChave.set(chave, {
          id,
          nome: String(pessoa.nome || "").trim(),
          cpf: String(pessoa.cpf || "").trim(),
          valor: round(toFloat(pessoa.valor), 2),
        });
      });
    });

    const pessoas = [...pessoasPorChave.values()];
    return {
      seguradora: valoresUnicos("seguradora").join(" + "),
      codigo_boleto: valoresUnicos("codigo_boleto").join(" + "),
      contrato: valoresUnicos("contrato").join(" + "),
      empresa: valoresUnicos("empresa").join(" + "),
      competencia_inicio: valoresUnicos("competencia_inicio").join(", "),
      competencia_fim: valoresUnicos("competencia_fim").join(", "),
      mes: meses[0],
      vencimento: valoresUnicos("vencimento").join(", "),
      valor_boleto: round(boletos.reduce((soma, boleto) => soma + toFloat(boleto.valor_boleto), 0), 2),
      pessoas,
      total_familias: round(pessoas.reduce((soma, pessoa) => soma + pessoa.valor, 0), 2),
      total_geral_relatorio: round(
        boletos.reduce((soma, boleto) => soma + toFloat(boleto.total_geral_relatorio), 0),
        2
      ),
      qtd_segurados: boletos.reduce((soma, boleto) => soma + (Number(boleto.qtd_segurados) || 0), 0),
      quantidade_boletos: boletos.length,
    };
  }

  // ---- Validação de entrada (independente da UI) ----
  // Checagem comum a qualquer lista de pessoas com valor (segurados/funcionários).
  function _checarLista(lista, rotulo, permiteCredito = false) {
    const erros = [];
    const itens = Array.isArray(lista) ? lista : [];
    if (!itens.length) erros.push(`Adicione ao menos um ${rotulo}.`);

    const chaves = new Set(), dups = new Set();
    let soma = 0;
    for (const s of itens) {
      const v = toFloat(s.valor);
      soma += v;
      if (v < 0 && !permiteCredito) erros.push(`Valor negativo informado para "${s.nome || rotulo}".`);
      const chave = String(s.id || "").trim() || norm(s.nome || "");
      if (chave) {
        if (chaves.has(chave)) dups.add(s.nome || chave);
        else chaves.add(chave);
      }
    }
    if (dups.size) erros.push(`${rotulo[0].toUpperCase() + rotulo.slice(1)}(s) repetido(s): ${[...dups].join(", ")}.`);
    if (itens.length && soma <= 0) erros.push(`Informe o valor de pelo menos um ${rotulo}.`);
    return erros;
  }

  function permiteCreditoPlanoSaude(seguradora) {
    return norm(seguradora) === "amil";
  }

  function validarEntrada(d) {
    if (!d || typeof d !== "object") return { ok: false, erros: ["Dados de entrada ausentes."] };
    const erros = [];
    if (!d.mes) erros.push("Selecione o mês de referência.");
    if (!d.seguradora || !String(d.seguradora).trim()) erros.push("Informe a seguradora.");
    if (!d.codigo_boleto || !String(d.codigo_boleto).trim()) erros.push("Informe o código do boleto.");
    const vb = Number(d.valor_boleto);
    if (!isFinite(vb) || vb <= 0) erros.push("O valor do boleto deve ser maior que zero.");
    erros.push(..._checarLista(d.segurados, "segurado", permiteCreditoPlanoSaude(d.seguradora)));
    return { ok: erros.length === 0, erros };
  }

  function validarFerias(d) {
    if (!d || typeof d !== "object") return { ok: false, erros: ["Dados de entrada ausentes."] };
    const erros = [];
    if (!d.mes) erros.push("Selecione o mês de referência.");
    erros.push(..._checarLista(d.funcionarios, "funcionário"));
    return { ok: erros.length === 0, erros };
  }

  // ---- Motor comum de rateio ----
  // Distribui o valor de cada pessoa pelos GPs do mês conforme a Proporção de Hora.
  // `itens`: [{id, nome, valor}]. Retorna a agregação por GP + auditoria + diagnósticos.
  function _ratear(ts, mk, itens) {
    const porId = new Map(), porNome = new Map();
    let totalItens = 0;
    for (const s of itens) {
      totalItens += toFloat(s.valor);
      if (s.id) porId.set(String(s.id).trim(), s);
      if (s.nome) porNome.set(norm(s.nome), s);
    }
    const itemDe = (l) => {
      if (l.id && porId.has(l.id)) return porId.get(l.id);
      const n = norm(l.nome);
      if (porNome.has(n)) return porNome.get(n);
      return null;
    };

    const temp2 = [];
    const comHoras = new Set();
    for (const l of ts.linhas) {
      if (l.mes_key !== mk) continue;
      const item = itemDe(l);
      if (item === null) continue;
      const v = toFloat(item.valor);
      comHoras.add(l.id || norm(l.nome));
      temp2.push({
        id: l.id, nome: l.nome, gp: l.gp, horas: l.horas, proporcao: l.proporcao,
        valor_pessoa: v, valor_linha: v * l.proporcao, item,
      });
    }

    const valorPorGp = new Map(), horasPorGp = new Map();
    for (const r of temp2) {
      valorPorGp.set(r.gp, (valorPorGp.get(r.gp) || 0) + r.valor_linha);
      horasPorGp.set(r.gp, (horasPorGp.get(r.gp) || 0) + r.horas);
    }
    const totalValor = [...valorPorGp.values()].reduce((a, b) => a + b, 0);
    const gps = [...valorPorGp.keys()].sort((a, b) =>
      (typeof a === typeof b) ? (a > b ? 1 : a < b ? -1 : 0) : String(a).localeCompare(String(b)));

    const itensSemHoras = itens
      .filter((s) => !comHoras.has(String(s.id || "").trim() || norm(s.nome || "")))
      .map((s) => ({
        id: String(s.id || "").trim(),
        nome: String(s.nome || "").trim(),
        valor: round(toFloat(s.valor), 2),
      }));
    const semHoras = itensSemHoras.map((s) => s.nome);

    // Integridade da TS: as proporções de cada pessoa no mês devem somar ~1.
    const propPorPessoa = new Map();
    for (const r of temp2) {
      const k = r.id || norm(r.nome);
      const cur = propPorPessoa.get(k) || { nome: r.nome, soma: 0 };
      cur.soma += r.proporcao;
      propPorPessoa.set(k, cur);
    }
    const proporcaoSuspeita = [...propPorPessoa.values()]
      .filter((x) => Math.abs(x.soma - 1) > 0.01)
      .map((x) => ({ nome: x.nome, soma: round(x.soma, 4) }));

    return {
      temp2, valorPorGp, horasPorGp, totalItens, totalValor, gps,
      semHoras, itensSemHoras, proporcaoSuspeita,
    };
  }

  // Joga a diferença de arredondamento (alvo - soma) no GP de maior valor_final.
  function _ajustarCentavos(tabelaFinal, alvo) {
    const soma = tabelaFinal.reduce((a, r) => a + r.valor_final, 0);
    const dif = round(alvo - soma, 2);
    if (tabelaFinal.length && dif !== 0) {
      let maior = tabelaFinal[0];
      for (const r of tabelaFinal) if (r.valor_final > maior.valor_final) maior = r;
      maior.valor_final = round(maior.valor_final + dif, 2);
    }
  }

  // ---- Rateio de Plano de Saúde (valor do boleto rateado pela proporção) ----
  function calcularPlanoSaude(ts, mk, segurados, valorBoleto) {
    valorBoleto = Number(valorBoleto);
    const a = _ratear(ts, mk, segurados);
    const tabelaFinal = a.gps.map((gp) => {
      const valor = a.valorPorGp.get(gp);
      const prop = a.totalValor ? valor / a.totalValor : 0;
      return {
        gp, horas: round(a.horasPorGp.get(gp) || 0, 4),
        valor: round(valor, 2), proporcao: prop, valor_final: round(valorBoleto * prop, 2),
      };
    });
    _ajustarCentavos(tabelaFinal, valorBoleto);

    return {
      tipo: "plano_saude",
      mes_key: mk,
      valor_boleto: round(valorBoleto, 2),
      total_segurados: round(a.totalItens, 2),
      total_valor_rateado: round(a.totalValor, 2),
      diferenca_boleto_segurados: round(valorBoleto - a.totalItens, 2),
      qtd_gps: tabelaFinal.length,
      qtd_segurados: segurados.length,
      // chaves específicas (compatibilidade) + genéricas (UI)
      segurados_sem_horas: a.semHoras,
      segurados_proporcao_suspeita: a.proporcaoSuspeita,
      sem_horas: a.semHoras,
      itens_sem_horas: a.itensSemHoras,
      proporcao_suspeita: a.proporcaoSuspeita,
      temp2: a.temp2, tabela_final: tabelaFinal,
    };
  }

  // ---- Rateio de Férias (valor por funcionário; VALOR FINAL = VALOR, sem boleto) ----
  function calcularFerias(ts, mk, funcionarios) {
    const a = _ratear(ts, mk, funcionarios);
    const tabelaFinal = a.gps.map((gp) => {
      const valor = a.valorPorGp.get(gp);
      const prop = a.totalValor ? valor / a.totalValor : 0;
      return {
        gp, horas: round(a.horasPorGp.get(gp) || 0, 4),
        valor: round(valor, 2), proporcao: prop, valor_final: round(valor, 2),
      };
    });
    // fecha a soma no que foi de fato rateado (totalValor)
    _ajustarCentavos(tabelaFinal, round(a.totalValor, 2));

    return {
      tipo: "ferias",
      mes_key: mk,
      total_ferias: round(a.totalItens, 2),
      total_valor_rateado: round(a.totalValor, 2),
      qtd_gps: tabelaFinal.length,
      qtd_funcionarios: funcionarios.length,
      funcionarios: funcionarios.map((f) => f.nome),
      funcionarios_sem_horas: a.semHoras,
      funcionarios_proporcao_suspeita: a.proporcaoSuspeita,
      sem_horas: a.semHoras,
      itens_sem_horas: a.itensSemHoras,
      proporcao_suspeita: a.proporcaoSuspeita,
      temp2: a.temp2, tabela_final: tabelaFinal,
    };
  }

  function nomeArquivoFerias(mk, nomes) {
    const [ano, mes] = mk.split("-");
    const distintos = [...new Set((nomes || []).filter(Boolean))];
    const ident = distintos.length === 1 ? sanitizar(distintos[0]) : `${distintos.length}-funcionarios`;
    return `${ano.slice(2)}-${mes}-Ferias-${ident}.xlsx`;
  }

  // ---- Alimentação: leitura da planilha do pedido de recarga (VR/VA) ----
  // Cada aba do pedido pode ter um ou mais blocos: um título (ex.: "AGOSTO (16 a 31-08) 11 DIAS"),
  // o cabeçalho FUNCIONÁRIO | VALOR | DIAS | VALE REFEIÇÃO | VALE ALIMENTAÇÃO | SALDO LIVRE | OBSERVAÇÕES
  // e as linhas até "TOTAL". Células com "x" valem zero. SALDO LIVRE é somado ao VA (como no CONTROLE).
  const COLUNAS_PEDIDO = {
    nome: ["funcionario", "funcionaria", "colaborador", "nome"],
    valor_dia: ["valor", "valor dia", "valor/dia"],
    dias: ["dias", "qtd dias"],
    vr: ["vale refeicao", "refeicao", "vr"],
    va: ["vale alimentacao", "alimentacao", "va"],
    livre: ["saldo livre", "livre"],
    obs: ["observacoes", "observacao", "obs"],
  };

  const _num = (v) => (typeof v === "number" && isFinite(v) ? v : 0);

  function lerPedidoAlimentacao(workbook) {
    if (!workbook || !Array.isArray(workbook.SheetNames)) {
      throw new Error("Arquivo inválido ou não é uma planilha.");
    }
    const blocos = [];
    const tabelasPorAba = new Map();
    for (const nomeAba of workbook.SheetNames) {
      const aoa = XLSX.utils.sheet_to_json(workbook.Sheets[nomeAba],
        { header: 1, raw: true, defval: null, blankrows: true });
      let bloco = null, titulo = "";
      const fechar = () => {
        if (bloco && bloco.itens.length) {
          bloco.total_vr = round(bloco.itens.reduce((a, i) => a + i.vr, 0), 2);
          bloco.total_va = round(bloco.itens.reduce((a, i) => a + i.va, 0), 2);
          bloco.total = round(bloco.total_vr + bloco.total_va, 2);
          bloco.split = true;                            // o pedido cobre VR e VA no mesmo documento
          if (bloco.total > 0) blocos.push(bloco);
        }
        bloco = null;
      };
      for (const row of aoa) {
        const cells = (row || []).map((c) => (typeof c === "string" ? c.trim() : c));
        const textos = cells.filter((c) => c !== null && c !== "");
        if (!textos.length) continue;

        // cabeçalho?
        const idx = {};
        cells.forEach((c, i) => {
          if (typeof c !== "string") return;
          const n = norm(c);
          for (const [k, sin] of Object.entries(COLUNAS_PEDIDO)) if (!(k in idx) && sin.includes(n)) idx[k] = i;
        });
        if ("nome" in idx && ("vr" in idx || "va" in idx)) {
          fechar();
          tabelasPorAba.set(nomeAba, (tabelasPorAba.get(nomeAba) || 0) + 1);
          bloco = { aba: nomeAba, titulo, mapa: idx, itens: [] };
          titulo = "";
          continue;
        }

        const nome = bloco ? cells[bloco.mapa.nome] : null;
        const primeiro = norm(textos[0]);
        if (bloco && (primeiro.startsWith("total") || (typeof nome === "string" && norm(nome).startsWith("total")))) {
          fechar();
          continue;
        }
        if (!bloco || typeof nome !== "string" || !nome) {
          // texto solto (fora da coluna de observações) é candidato a título do próximo bloco
          const soObs = bloco && "obs" in bloco.mapa && cells[bloco.mapa.obs] === textos[0];
          if (textos.length === 1 && typeof textos[0] === "string" && !soObs) { fechar(); titulo = textos[0]; }
          continue;
        }
        const m = bloco.mapa;
        const get = (k) => (k in m ? cells[m[k]] : null);
        const vr = _num(get("vr"));
        const va = _num(get("va")) + _num(get("livre"));
        bloco.itens.push({
          nome,
          valor_dia: _num(get("valor_dia")),
          dias: _num(get("dias")),
          vr: round(vr, 2),
          va: round(va, 2),
          obs: get("obs") !== null && get("obs") !== undefined ? String(get("obs")) : "",
        });
      }
      fechar();
    }
    // abas com várias tabelas (ex.: "Planilha2") guardam pedidos avulsos/históricos
    blocos.forEach((b) => { delete b.mapa; b.avulso = tabelasPorAba.get(b.aba) > 1; });
    if (!blocos.length) {
      throw new Error(
        "Não encontrei no arquivo uma tabela de pedido " +
        "(colunas FUNCIONÁRIO e VALE REFEIÇÃO / VALE ALIMENTAÇÃO)."
      );
    }
    return blocos;
  }

  // Junta os itens de um ou mais blocos/lançamentos, somando quem aparece em mais de um.
  function juntarPedido(blocos) {
    const porPessoa = new Map();
    for (const b of blocos || []) {
      for (const i of b.itens) {
        const k = String(i.id || "").trim() || norm(i.nome);
        const cur = porPessoa.get(k) || { id: i.id || "", nome: i.nome, valor: 0, vr: 0, va: 0 };
        cur.valor = round(cur.valor + (i.valor !== undefined ? i.valor : i.vr + i.va), 2);
        cur.vr = round(cur.vr + i.vr, 2);
        cur.va = round(cur.va + i.va, 2);
        if (!cur.id && i.id) cur.id = i.id;
        porPessoa.set(k, cur);
      }
    }
    return [...porPessoa.values()].filter((i) => i.valor > 0);
  }

  // ---- Alimentação: leitura da planilha de CONTROLE (um rateio por lançamento/boleto) ----
  // Abas de pessoas (IFOOD/ALELO): ID_COLABORADOR | COLABORADOR | MÊS | QUINZENA | VALE REFEIÇÃO |
  // VALE ALIMENTAÇÃO | (TOTAL) | N_LANCAMENTO  — no ALELO o VR e o VA são boletos separados
  // (LANÇAMENGO_REF e LANÇAMENTO_ALI). Aba CONTROLE: metadados de cada lançamento.
  const COLUNAS_PESSOAS_CONTROLE = {
    id: ["id_colaborador", "id colaborador", "id", "matricula"],
    nome: ["colaborador", "funcionario", "nome colaborador", "nome"],
    mes: ["mes", "mes_competencia", "mes competencia", "competencia"],
    quinzena: ["quinzena"],
    vr: ["vale refeicao", "refeicao", "vr"],
    va: ["vale alimentacao", "alimentacao", "va"],
    total: ["total", "valor total", "valor"],
    lanc: ["n_lancamento", "n lancamento", "numero do lancamento", "lancamento"],
    lanc_vr: ["lancamengo_ref", "lancamento_ref", "lancamento ref", "lancamengo ref"],
    lanc_va: ["lancamento_ali", "lancamento ali", "lancamengo_ali"],
  };
  const COLUNAS_LANCAMENTOS = {
    numero: ["n_lancamento", "n lancamento", "numero do lancamento", "lancamento"],
    vencimento: ["vencimento"],
    competencia: ["mes_competencia", "mes competencia", "competencia"],
    valor: ["valor"],
    periodo: ["periodo"],
    meio: ["meio", "fornecedor"],
    tipo: ["tipo"],
    obs: ["obs", "observacoes", "observacao"],
  };
  const FORNECEDORES = { ifood: "iFood", alelo: "Alelo", sodexo: "Sodexo", ticket: "Ticket", vr: "VR" };

  function _mapaColunas(cells, colunas) {
    const idx = {};
    cells.forEach((c, i) => {
      if (typeof c !== "string") return;
      const n = norm(c);
      for (const [k, sin] of Object.entries(colunas)) if (!(k in idx) && sin.includes(n)) idx[k] = i;
    });
    return idx;
  }

  const _chaveLanc = (v) => {
    if (v === null || v === undefined || v === "") return "";
    return (typeof v === "number" ? String(Math.round(v)) : String(v)).trim();
  };
  const _texto = (v) => (v === null || v === undefined ? "" : String(v).trim());
  const _dataBR = (v) => {
    if (v instanceof Date && !isNaN(v)) {
      return `${String(v.getDate()).padStart(2, "0")}/${String(v.getMonth() + 1).padStart(2, "0")}/${v.getFullYear()}`;
    }
    return _texto(v);
  };
  const fornecedorBonito = (s) => FORNECEDORES[norm(s)] || _texto(s);

  function lerControleAlimentacao(workbook) {
    if (!workbook || !Array.isArray(workbook.SheetNames)) {
      throw new Error("Arquivo inválido ou não é uma planilha.");
    }
    const metas = new Map();        // número do lançamento -> metadados da aba CONTROLE
    const lancs = new Map();        // número do lançamento -> { itens, meses, quinzenas, abas }

    for (const nomeAba of workbook.SheetNames) {
      const aoa = XLSX.utils.sheet_to_json(workbook.Sheets[nomeAba],
        { header: 1, raw: true, defval: null, blankrows: false });
      let cab = -1, mapa = null, tipoAba = null;
      for (let i = 0; i < Math.min(10, aoa.length); i++) {
        const cells = aoa[i] || [];
        const pessoas = _mapaColunas(cells, COLUNAS_PESSOAS_CONTROLE);
        if (("id" in pessoas || "nome" in pessoas) && ("vr" in pessoas || "va" in pessoas)
          && ("lanc" in pessoas || "lanc_vr" in pessoas || "lanc_va" in pessoas)) {
          cab = i; mapa = pessoas; tipoAba = "pessoas"; break;
        }
        const meta = _mapaColunas(cells, COLUNAS_LANCAMENTOS);
        if ("numero" in meta && ("valor" in meta || "meio" in meta || "tipo" in meta)) {
          cab = i; mapa = meta; tipoAba = "lancamentos"; break;
        }
      }
      if (cab < 0) continue;

      for (let r = cab + 1; r < aoa.length; r++) {
        const row = aoa[r] || [];
        const get = (k) => (k in mapa && mapa[k] < row.length ? row[mapa[k]] : null);

        if (tipoAba === "lancamentos") {
          const numero = _chaveLanc(get("numero"));
          if (!numero) continue;
          metas.set(numero, {
            numero,
            vencimento: _dataBR(get("vencimento")),
            mes_key: mesKey(get("competencia")),
            valor_boleto: toFloat(get("valor")),
            periodo: _texto(get("periodo")),
            fornecedor: fornecedorBonito(get("meio")),
            tipo: _texto(get("tipo")),
            obs: _texto(get("obs")),
          });
          continue;
        }

        const nome = _texto(get("nome"));
        const id = _texto(get("id"));
        if (!nome && !id) continue;
        const vr = toFloat(get("vr"));
        const va = toFloat(get("va"));
        // a coluna TOTAL manda: é o que a pessoa recebeu naquele boleto (VR/VA ficam como detalhe)
        const totalLinha = "total" in mapa ? toFloat(get("total")) : 0;
        const mk = mesKey(get("mes"));
        const quinzena = get("quinzena");
        // uma linha pode alimentar dois boletos: o do VR e o do VA (caso ALELO)
        const destinos = [];
        const unico = _chaveLanc(get("lanc"));
        if (unico) destinos.push([unico, totalLinha || round(vr + va, 2), vr, va]);
        const soVr = _chaveLanc(get("lanc_vr"));
        if (soVr) destinos.push([soVr, vr, vr, 0]);
        const soVa = _chaveLanc(get("lanc_va"));
        if (soVa) destinos.push([soVa, va, 0, va]);

        for (const [numero, pvalor, pvr, pva] of destinos) {
          if (!pvalor) continue;
          // a chave inclui a aba: o mesmo número pode aparecer em fornecedores diferentes
          const chaveLanc = `${nomeAba}#${numero}`;
          if (!lancs.has(chaveLanc)) {
            lancs.set(chaveLanc, { numero, aba: nomeAba, itens: new Map(), meses: new Set(), quinzenas: new Set() });
          }
          const l = lancs.get(chaveLanc);
          if (mk) l.meses.add(mk);
          if (quinzena !== null && quinzena !== "") l.quinzenas.add(_texto(quinzena));
          const chave = id || norm(nome);
          const cur = l.itens.get(chave) || { id, nome, valor: 0, vr: 0, va: 0 };
          cur.valor = round(cur.valor + pvalor, 2);
          cur.vr = round(cur.vr + pvr, 2);
          cur.va = round(cur.va + pva, 2);
          if (!cur.nome && nome) cur.nome = nome;
          l.itens.set(chave, cur);
        }
      }
    }

    const lista = [...lancs.values()].map((l) => {
      // o metadado do CONTROLE só vale se for do mesmo fornecedor da aba (número repetido entre fornecedores)
      const bruto = metas.get(l.numero);
      const daAba = fornecedorBonito(l.aba);
      const meta = bruto && (!bruto.fornecedor || !daAba || norm(bruto.fornecedor) === norm(daAba)) ? bruto : {};
      const itens = [...l.itens.values()].filter((i) => i.valor > 0);
      const total_vr = round(itens.reduce((a, i) => a + i.vr, 0), 2);
      const total_va = round(itens.reduce((a, i) => a + i.va, 0), 2);
      const soma = round(itens.reduce((a, i) => a + i.valor, 0), 2);
      const meses = [...l.meses].sort();
      return {
        numero: l.numero,
        fornecedor: meta.fornecedor || daAba,
        tipo: meta.tipo || "",
        periodo: meta.periodo || "",
        vencimento: meta.vencimento || "",
        obs: meta.obs || "",
        mes_key: meta.mes_key || meses[meses.length - 1] || null,
        meses,
        quinzenas: [...l.quinzenas],
        valor_boleto: meta.valor_boleto || 0,
        aba: l.aba,
        sem_controle: !meta.numero,
        // cada lançamento é um boleto: um valor por pessoa (VR/VA ficam só como detalhe)
        split: false,
        itens,
        total_vr,
        total_va,
        total: soma,
        diferenca: round((meta.valor_boleto || 0) - soma, 2),
      };
    }).filter((l) => l.itens.length);

    // mais recentes primeiro (competência, depois número)
    lista.sort((a, b) => (b.mes_key || "").localeCompare(a.mes_key || "")
      || String(b.numero).localeCompare(String(a.numero), undefined, { numeric: true }));
    if (!lista.length) {
      throw new Error(
        "Não encontrei lançamentos na planilha de controle " +
        "(esperado: colaborador, VALE REFEIÇÃO/VALE ALIMENTAÇÃO e o número do lançamento)."
      );
    }
    return lista;
  }

  // Reconhece o arquivo importado: planilha de CONTROLE (por lançamento) ou pedido de recarga (por quinzena).
  function lerArquivoAlimentacao(workbook) {
    const erros = [];
    try {
      return { tipo: "controle", lancamentos: lerControleAlimentacao(workbook) };
    } catch (e) { erros.push(e.message); }
    try {
      return { tipo: "pedido", blocos: lerPedidoAlimentacao(workbook) };
    } catch (e) { erros.push(e.message); }
    throw new Error(
      "Não reconheci a planilha. Use a planilha de CONTROLE (com o número do lançamento) " +
      "ou o pedido de recarga da quinzena. Detalhes: " + erros.join(" | ")
    );
  }

  // ---- Casamento de nomes do pedido com os colaboradores da TS ----
  const STOP = new Set(["da", "de", "do", "das", "dos", "e"]);
  const tokens = (s) => norm(s).replace(/[^a-z0-9 ]/g, " ").split(" ").filter((t) => t && !STOP.has(t));

  function _dist1(a, b) {
    // true se a e b diferem por no máximo 1 edição (inserção, remoção ou troca)
    if (a === b) return true;
    if (Math.abs(a.length - b.length) > 1) return false;
    let i = 0, j = 0, dif = 0;
    while (i < a.length && j < b.length) {
      if (a[i] === b[j]) { i++; j++; continue; }
      if (++dif > 1) return false;
      if (a.length > b.length) i++;
      else if (b.length > a.length) j++;
      else { i++; j++; }
    }
    return dif + (a.length - i) + (b.length - j) <= 1;
  }

  const _tokIgual = (a, b) => a === b || (a.length >= 4 && b.length >= 4 && _dist1(a, b));

  // Retorna { colab, exato, candidatos }: colab é o colaborador casado (null se não houver ou
  // se for ambíguo); exato indica nome idêntico (senão o casamento é só provável).
  function casarNome(nome, colabs) {
    const lista = colabs || [];
    const alvo = norm(nome);
    const iguais = lista.filter((c) => norm(c.nome) === alvo);
    if (iguais.length === 1) return { colab: iguais[0], exato: true, candidatos: iguais };

    const tk = tokens(nome);
    if (!tk.length) return { colab: null, exato: false, candidatos: [] };
    const comTokens = lista.map((c) => ({ c, t: tokens(c.nome) })).filter((x) => x.t.length);
    // primeiro nome idêntico; só aceita grafia aproximada se nenhum for idêntico
    let mesmos = comTokens.filter((x) => x.t[0] === tk[0]);
    if (!mesmos.length) mesmos = comTokens.filter((x) => _tokIgual(x.t[0], tk[0]));
    const cands = mesmos.map((x) => ({ c: x.c, score: tk.filter((a) => x.t.some((b) => _tokIgual(a, b))).length }));
    if (!cands.length) return { colab: null, exato: false, candidatos: [] };
    if (cands.length === 1) return { colab: cands[0].c, exato: false, candidatos: [cands[0].c] };

    const max = Math.max(...cands.map((x) => x.score));
    const melhores = cands.filter((x) => x.score === max);
    if (melhores.length === 1 && max >= 2) return { colab: melhores[0].c, exato: false, candidatos: [melhores[0].c] };
    return { colab: null, exato: false, candidatos: melhores.map((x) => x.c) };
  }

  // ---- Rateio de Alimentação (valor do lançamento por funcionário) ----
  // VALOR FINAL = valor do boleto × proporção do GP. Sem boleto informado, fecha no valor rateado.
  // Proporção furada na TS muda a distribuição entre GPs, mas não o total.
  function validarAlimentacao(d) {
    if (!d || typeof d !== "object") return { ok: false, erros: ["Dados de entrada ausentes."] };
    const erros = [];
    if (!d.mes) erros.push("Selecione o mês de competência.");
    if (!d.fornecedor || !String(d.fornecedor).trim()) erros.push("Informe o fornecedor (ex.: iFood, Alelo).");
    const funcs = (Array.isArray(d.funcionarios) ? d.funcionarios : []).map((f) => ({
      ...f, valor: _valorAlimentacao(f),
    }));
    for (const f of d.funcionarios || []) {
      if (toFloat(f.vr) < 0 || toFloat(f.va) < 0 || _valorAlimentacao(f) < 0) {
        erros.push(`Valor negativo informado para "${f.nome || "funcionário"}".`);
      }
    }
    erros.push(..._checarLista(funcs, "funcionário"));
    if (d.valor_boleto !== undefined && d.valor_boleto !== null && d.valor_boleto !== "") {
      const vb = Number(d.valor_boleto);
      if (!isFinite(vb) || vb < 0) erros.push("O valor do boleto é inválido.");
    }
    return { ok: erros.length === 0, erros: [...new Set(erros)] };
  }

  // Valor da pessoa no documento: o `valor` informado (coluna TOTAL do CONTROLE) ou VR + VA.
  function _valorAlimentacao(f) {
    if (f && f.valor !== undefined && f.valor !== null && f.valor !== "") return toFloat(f.valor);
    return round(toFloat(f && f.vr) + toFloat(f && f.va), 2);
  }

  function calcularAlimentacao(ts, mk, funcionarios, valorBoleto, opcoes) {
    const itens = funcionarios.map((f) => ({
      id: f.id, nome: f.nome, vr: toFloat(f.vr), va: toFloat(f.va), valor: _valorAlimentacao(f),
    }));
    // a divisão VR/VA só aparece quando o documento a traz (pedido de recarga)
    const split = (opcoes && opcoes.split !== undefined)
      ? !!opcoes.split
      : itens.some((i) => i.vr || i.va) && itens.every((i) => round(i.vr + i.va, 2) === i.valor);
    const a = _ratear(ts, mk, itens);

    const vrPorGp = new Map();
    for (const r of a.temp2) {
      r.vr_linha = split ? r.item.vr * r.proporcao : 0;
      r.va_linha = split ? r.item.va * r.proporcao : 0;
      vrPorGp.set(r.gp, (vrPorGp.get(r.gp) || 0) + r.vr_linha);
    }

    const temBoleto = valorBoleto !== undefined && valorBoleto !== null && valorBoleto !== "" && Number(valorBoleto) > 0;
    const alvo = temBoleto ? round(Number(valorBoleto), 2) : round(a.totalValor, 2);
    const fator = a.totalValor ? alvo / a.totalValor : 0;

    const tabelaFinal = a.gps.map((gp) => {
      const valor = a.valorPorGp.get(gp);
      const prop = a.totalValor ? valor / a.totalValor : 0;
      return {
        gp, horas: round(a.horasPorGp.get(gp) || 0, 4),
        vr: (vrPorGp.get(gp) || 0) * fator,
        valor: round(valor, 2), proporcao: prop, valor_final: round(valor * fator, 2),
      };
    });
    _ajustarCentavos(tabelaFinal, alvo);
    // VR arredondado por GP (centavos no maior VR); VA fecha a linha: VR + VA = VALOR FINAL
    const vrRateado = round(a.temp2.reduce((s, r) => s + r.vr_linha, 0) * fator, 2);
    tabelaFinal.forEach((r) => { r.vr = round(r.vr, 2); });
    const difVr = round(vrRateado - tabelaFinal.reduce((s, r) => s + r.vr, 0), 2);
    if (tabelaFinal.length && difVr !== 0) {
      const maior = tabelaFinal.reduce((m, r) => (r.vr > m.vr ? r : m), tabelaFinal[0]);
      maior.vr = round(maior.vr + difVr, 2);
    }
    for (const r of tabelaFinal) r.va = round(r.valor_final - r.vr, 2);
    if (!split) for (const r of tabelaFinal) { delete r.vr; delete r.va; }

    const totalItens = round(a.totalItens, 2);
    return {
      tipo: "alimentacao",
      mes_key: mk,
      split,
      total_vr: split ? round(itens.reduce((s, i) => s + i.vr, 0), 2) : 0,
      total_va: split ? round(itens.reduce((s, i) => s + i.va, 0), 2) : 0,
      total_alimentacao: totalItens,
      total_valor_rateado: round(a.totalValor, 2),
      valor_boleto: temBoleto ? round(Number(valorBoleto), 2) : null,
      diferenca_boleto: temBoleto ? round(Number(valorBoleto) - totalItens, 2) : 0,
      qtd_gps: tabelaFinal.length,
      qtd_funcionarios: itens.length,
      sem_horas: a.semHoras,
      itens_sem_horas: a.itensSemHoras,
      proporcao_suspeita: a.proporcaoSuspeita,
      temp2: a.temp2, tabela_final: tabelaFinal,
    };
  }

  function nomeArquivoAlimentacao(mk, fornecedor, ident) {
    const [ano, mes] = mk.split("-");
    const partes = [`${ano.slice(2)}-${mes}`, "Alimentacao", sanitizar(fornecedor || "")];
    if (ident && String(ident).trim()) partes.push(sanitizar(ident));
    return partes.filter(Boolean).join("-") + ".xlsx";
  }

  // ---- Preparação da exportação (metadados + nome do arquivo, por tipo) ----
  function prepararExport(res, extra) {
    extra = extra || {};
    if (res.tipo === "alimentacao") {
      const info = [
        ["Fornecedor", extra.fornecedor],
        ["Nº do lançamento", extra.lancamento || ""],
        ["Período", extra.periodo || ""],
        ["Mês de competência", res.mes_key],
      ];
      if (res.split) info.push(["Total VR", res.total_vr], ["Total VA", res.total_va]);
      info.push(["Total do lançamento", res.total_alimentacao]);
      if (res.valor_boleto !== null) info.push(["Valor do boleto", res.valor_boleto]);
      return {
        titulo: res.split ? "Rateio de Alimentação (VR/VA) por GP" : "Rateio de Alimentação por GP",
        info,
        extraCols: res.split ? [{ titulo: "VR", key: "vr" }, { titulo: "VA", key: "va" }] : [],
        detalheAba: "Detalhe_Funcionarios",
        colValor: res.split ? "Valor VR+VA" : "Valor do lançamento",
        detalheExtra: res.split
          ? [{ titulo: "VR Rateado", key: "vr_linha" }, { titulo: "VA Rateado", key: "va_linha" }]
          : [],
        nomeArquivo: nomeArquivoAlimentacao(res.mes_key, extra.fornecedor, extra.lancamento || extra.periodo),
      };
    }
    if (res.tipo === "ferias") {
      return {
        titulo: "Rateio de Férias por GP",
        info: [["Mês", res.mes_key], ["Soma das férias", res.total_ferias]],
        detalheAba: "Detalhe_Funcionarios",
        colValor: "Valor Férias",
        nomeArquivo: nomeArquivoFerias(res.mes_key, res.funcionarios),
      };
    }
    return {
      titulo: "Rateio de Plano de Saúde por GP",
      info: [
        ["Seguradora", extra.seguradora],
        ["Código do boleto", extra.codigo_boleto],
        ["Mês", res.mes_key],
        ["Valor do boleto", res.valor_boleto],
        ["Soma dos segurados", res.total_segurados],
      ],
      detalheAba: "Detalhe_Segurados",
      colValor: "Valor Segurado",
      nomeArquivo: nomeArquivoSaida(res.mes_key, extra.seguradora, extra.codigo_boleto),
    };
  }

  // ---- Montagem do workbook de saída (genérica; download fica na UI) ----
  function montarWorkbook(res, meta) {
    const wb = XLSX.utils.book_new();
    const tf = res.tabela_final;
    const info = meta.info || [];
    const extra = meta.extraCols || [];
    const soma = (k, d) => round(tf.reduce((a, r) => a + (r[k] || 0), 0), d);

    const aoa = [[meta.titulo]];
    info.forEach((r) => aoa.push(r));
    aoa.push([]);
    const cab = aoa.length;                 // índice da linha de cabeçalho da tabela
    aoa.push(["GP", "HORAS", ...extra.map((c) => c.titulo), "VALOR", "PROPORÇÃO", "VALOR FINAL"]);
    tf.forEach((r) => aoa.push([r.gp, r.horas, ...extra.map((c) => r[c.key]), r.valor, r.proporcao, r.valor_final]));
    aoa.push([
      "TOTAL", soma("horas", 4), ...extra.map((c) => soma(c.key, 2)),
      soma("valor", 2), soma("proporcao", 6), soma("valor_final", 2),
    ]);

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws["!cols"] = [{ wch: 20 }, { wch: 12 }, ...extra.map(() => ({ wch: 14 })), { wch: 16 }, { wch: 14 }, { wch: 16 }];
    const fmt = (r, c, z) => { const ref = XLSX.utils.encode_cell({ r, c }); if (ws[ref]) ws[ref].z = z; };
    info.forEach((r, i) => { if (typeof r[1] === "number") fmt(1 + i, 1, "#,##0.00"); });
    const fim = cab + tf.length + 1;
    const cValor = 2 + extra.length;
    for (let r = cab + 1; r <= fim; r++) {
      extra.forEach((_, i) => fmt(r, 2 + i, "#,##0.00"));
      fmt(r, cValor, "#,##0.00"); fmt(r, cValor + 1, "0.0000%"); fmt(r, cValor + 2, "#,##0.00");
    }
    XLSX.utils.book_append_sheet(wb, ws, "Rateio");

    const dExtra = meta.detalheExtra || [];
    const aoa2 = [[
      "Id Colaborador", "Nome Colaborador", "GP", "Horas Trabalhadas",
      "Proporção de Hora", meta.colValor || "Valor", "Valor Rateado (Valor×Prop.)",
      ...dExtra.map((c) => c.titulo), "Status",
    ]];
    res.temp2.forEach((r) =>
      aoa2.push([
        r.id, r.nome, r.gp, r.horas, r.proporcao,
        round(r.valor_pessoa, 2), round(r.valor_linha, 2),
        ...dExtra.map((c) => round(r[c.key] || 0, 2)), "Rateado",
      ]));
    (res.itens_sem_horas || []).forEach((item) =>
      aoa2.push([
        item.id, item.nome, "", 0, 0,
        round(item.valor, 2), 0, ...dExtra.map(() => 0), "Sem horas na TS",
      ]));
    const ws2 = XLSX.utils.aoa_to_sheet(aoa2);
    ws2["!cols"] = [
      { wch: 16 }, { wch: 28 }, { wch: 10 }, { wch: 16 },
      { wch: 16 }, { wch: 14 }, { wch: 22 }, ...dExtra.map(() => ({ wch: 14 })), { wch: 18 },
    ];
    XLSX.utils.book_append_sheet(wb, ws2, meta.detalheAba || "Detalhe");

    return wb;
  }

  return {
    XLSX, COLUNAS, OBRIGATORIAS, COLUNAS_PESSOAS,
    norm, mesKey, toFloat, round, sanitizar, nomeArquivoSaida, nomeArquivoFerias, nomeArquivoAlimentacao,
    carregarTS, colaboradores, encontrarColaborador, carregarPessoas, parsePessoasColadas,
    parseBoletoSulAmerica, parseBoletoBradesco, parseBoletoAmil, parseBoletoPdfText, combinarBoletos,
    lerPedidoAlimentacao, lerControleAlimentacao, lerArquivoAlimentacao, juntarPedido, casarNome,
    fornecedorBonito,
    permiteCreditoPlanoSaude, validarEntrada, validarFerias, validarAlimentacao,
    calcularPlanoSaude, calcularFerias, calcularAlimentacao,
    prepararExport, montarWorkbook,
  };
});
