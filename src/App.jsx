import React, { useState, useEffect, useMemo, useRef } from "react";
import {
  Plus as LuPlus, Trash2 as LuTrash2, X as LuX, Wallet as LuWallet, TrendingUp as LuTrendingUp, TrendingDown as LuTrendingDown, ClipboardList as LuClipboardList,
  Calendar as LuCalendar, Check as LuCheck, AlertCircle as LuAlertCircle, Clock as LuClock, Filter as LuFilter, ChevronDown as LuChevronDown, PiggyBank as LuPiggyBank,
  Home as LuHome, ArrowRight as LuArrowRight, Download as LuDownload, Pencil as LuPencil, Eye as LuEye, EyeOff as LuEyeOff, Sun as LuSun, Moon as LuMoon, Bell as LuBell, Cloud as LuCloud, CloudSun as LuCloudSun, CloudRain as LuCloudRain, CloudLightning as LuCloudLightning, CloudFog as LuCloudFog, Snowflake as LuSnowflake, MapPin as LuMapPin
} from "lucide-react";
// Ícones: um traço só (1.75) em todo o app, os da biblioteca e os próprios. Para mudar a espessura do app inteiro, basta este número.
const ICO_TRACO = 1.75;
const luIcone = (I) => ({ strokeWidth = ICO_TRACO, ...p }) => <I strokeWidth={strokeWidth} {...p} />;
const Plus = luIcone(LuPlus), Trash2 = luIcone(LuTrash2), X = luIcone(LuX), Wallet = luIcone(LuWallet), TrendingUp = luIcone(LuTrendingUp), TrendingDown = luIcone(LuTrendingDown);
const ClipboardList = luIcone(LuClipboardList), Calendar = luIcone(LuCalendar), Check = luIcone(LuCheck), AlertCircle = luIcone(LuAlertCircle), Clock = luIcone(LuClock), Filter = luIcone(LuFilter);
const ChevronDown = luIcone(LuChevronDown), PiggyBank = luIcone(LuPiggyBank), HomeIcon = luIcone(LuHome), ArrowRight = luIcone(LuArrowRight), Download = luIcone(LuDownload), Pencil = luIcone(LuPencil);
const Eye = luIcone(LuEye), EyeOff = luIcone(LuEyeOff), Sun = luIcone(LuSun), Moon = luIcone(LuMoon), Bell = luIcone(LuBell), Cloud = luIcone(LuCloud), CloudSun = luIcone(LuCloudSun), CloudRain = luIcone(LuCloudRain), CloudLightning = luIcone(LuCloudLightning), CloudFog = luIcone(LuCloudFog), Snowflake = luIcone(LuSnowflake), MapPin = luIcone(LuMapPin);
import * as XLSX from "xlsx";
import { auth, db } from "./firebase.js";
import { onAuthStateChanged, signInWithEmailAndPassword, signOut } from "firebase/auth";
import { collection, doc, addDoc, updateDoc, deleteDoc, onSnapshot, writeBatch } from "firebase/firestore";
import { PieChart, Pie, Cell, Tooltip, ResponsiveContainer, BarChart, Bar, XAxis, YAxis, ReferenceLine, AreaChart, Area, LabelList, CartesianGrid } from "recharts";

/* ------------------------------------------------------------------ */
/*  Firestore collections — one document per record. Never write an   */
/*  auto-generated "empty" document; only explicit user actions       */
/*  (add / edit / delete / import) touch the database.                */
/* ------------------------------------------------------------------ */
const custosCol = collection(db, "custos");
const receitasCol = collection(db, "receitas");
const demandasCol = collection(db, "demandas");
const recRecCol = collection(db, "recorrentesReceitas");   // lista de receitas habituais (aluguéis, salário...): só muda por ação explícita
const fixosCol = collection(db, "recorrentes");   // list of monthly fixed costs (only changed by explicit action)

// Deploy em etapas (08 a 12/12/2026): cada fase liga os blocos grandes do dia; 6 = tudo ligado (consolidado de 13/12).
// 1 = base · 2 = gestos e alertas · 3 = análises e fechamento · 4 = compromissos e novas telas · 5 = dados e regras
const FASE = 6;
const fase = (n) => FASE >= n;

const MESES = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho","Julho","Agosto","Setembro","Outubro","Novembro","Dezembro"];
const FONTES = ["Conta Salário","Conta Corrente","Dinheiro","PIX","Transferência","Débito Automático","BB","Transferência (Corrente)","Transferência (Salário)"];
// PIX and Débito Automático always leave the Conta Corrente, so they count as it in totals
// and charts (the record keeps its own fonte). "BB" is just the bank's abbreviation, not an
// account, so it is no longer offered for new entries.
const FONTES_FORM = FONTES.filter(f => f !== "BB" && f !== "Transferência");
// Transferência leaves either sub-account of the same bank account, so it is split in two options.
const contaDaFonte = (f) => (f === "PIX" || f === "Débito Automático" || f === "Transferência (Corrente)") ? "Conta Corrente" : f === "Transferência (Salário)" ? "Conta Salário" : f;
// "Depósito …" (cash put into the bank): not income, money just moves from Dinheiro to the receita's conta.
const ehDeposito = (r) => /^\s*dep[óo]sito\b/i.test(r.descricao || "");
// Where a receita normally lands: salário goes to Conta Salário; aluguéis (and deposits) go to Conta Corrente.
const destinoPadraoReceita = (descricao) => /sal[áa]rio/i.test(descricao || "") ? "Conta Salário" : /aluguel|dep[óo]sito/i.test(descricao || "") ? "Conta Corrente" : null;
const fonteCombina = (c, filtro) => filtro === "Todas" || c.fonte === filtro || contaDaFonte(c.fonte) === filtro;
// PIX is a payment method, not an account: this only counts how many were registered and their sum.
const resumoPix = (lista, mes) => {
  const itens = lista.filter(c => c.mes === mes && c.fonte === "PIX");
  const pagos = itens.filter(c => c.status === "Pago");
  return {
    n: pagos.length, total: pagos.reduce((t, c) => t + Number(c.valorPago || 0), 0),
    nPend: itens.length - pagos.length, totalPend: itens.filter(c => c.status !== "Pago").reduce((t, c) => t + Number(c.valorPrevisto || 0), 0),
    itens: [...pagos].sort((a, b) => String(b.dataPagamento || "").localeCompare(String(a.dataPagamento || "")))
  };
};
const notasMeios = (lista) => {
  const g = {};
  lista.filter(c => c.fonte !== contaDaFonte(c.fonte)).forEach(c => { const k = contaDaFonte(c.fonte); g[k] = g[k] || []; if (!g[k].includes(c.fonte)) g[k].push(c.fonte); });
  return Object.entries(g).map(([k, m]) => `${k} inclui ${m.join(" e ")}`);
};
const opcoesFonte = (atual) => (atual && !FONTES_FORM.includes(atual)) ? [...FONTES_FORM, atual] : FONTES_FORM;
// Só na apresentação: custo não pago cujo vencimento já passou conta como "Atrasado" (o dado salvo não muda).
const statusEfetivo = (c) => (c.status !== "Pago" && c.vencimento && c.vencimento < localISO() ? "Atrasado" : c.status);
const STATUS_CUSTO = ["Pago","Pendente","Atrasado"];
const STATUS_RECEITA = ["Recebido","Parcial","Pendente"];
const PRIORIDADES = ["Alta","Média","Baixa"];
const STATUS_DEMANDA = ["Pendente","Em Andamento","Concluída"];

const fmtBRL = (v) => {
  const n = Number(v || 0);
  return n.toLocaleString("pt-BR", { style: "currency", currency: "BRL" }).replace("-", "\u2212");
};
// Percentual com sinal tipográfico (+12% / −59%).
const fmtPct = (n) => { const r = Math.round(n); return `${r > 0 ? "+" : r < 0 ? "\u2212" : ""}${Math.abs(r)}%`; };
const fmtDate = (s) => {
  if (!s) return "—";
  const [y,m,d] = s.split("-");
  if (!y || !m || !d) return s;
  return `${d}/${m}/${y}`;
};
const monthLabel = (mes) => {
  if (!mes) return "—";
  const [y,m] = mes.split("-");
  return `${MESES[parseInt(m,10)-1]}/${y}`;
};
const parseMonthLabel = (label) => {
  if (!label) return null;
  const [nome, y] = String(label).split("/");
  const idx = MESES.findIndex(m => m.toLowerCase() === (nome||"").trim().toLowerCase());
  if (idx === -1 || !y) return null;
  return `${y.trim()}-${String(idx+1).padStart(2,"0")}`;
};
const parseDateBR = (s) => {
  if (!s || s === "—") return null;
  const str = String(s).trim();
  const m = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return `${m[3]}-${m[2].padStart(2,"0")}-${m[1].padStart(2,"0")}`;
  // Handle Excel serial date numbers or Date objects passed through by SheetJS
  if (str.match(/^\d{4}-\d{2}-\d{2}/)) return str.slice(0,10);
  return null;
};
// Horário escrito à mão nos Detalhes ("16:00", "16h", "16hs", "16 hs", "16h30"): devolve "HH:MM" ou "".
const horaDeTexto = (t) => {
  const m = String(t || "").match(/(?<!\d)(\d{1,2})\s*(?::|h(?:rs?|s)?)\s*(\d{2})?(?![\d\p{L}])/iu);
  if (!m) return "";
  const h = Number(m[1]), mi = m[2] ? Number(m[2]) : 0;
  if (h > 23 || mi > 59) return "";
  return `${String(h).padStart(2, "0")}:${String(mi).padStart(2, "0")}`;
};
const uid = (p) => `${p}${Date.now().toString(36)}${Math.random().toString(36).slice(2,7)}`;

// Turns free text like "aluguel 2675 dia 10" or "recebi 800 freelance dia 15"
// into a draft entry. Deliberately forgiving — it only has to get close;
// the person confirms/edits everything before it's saved.
// Fonte keywords the quick-entry text is scanned for — longer/more specific
// phrases first, so "conta corrente" matches before a bare "conta" would.
const FONTE_KEYWORDS = [
  { re: /\bconta\s+corrente\b/i, fonte: "Conta Corrente" },
  { re: /\bconta\s+sal[áa]rio\b/i, fonte: "Conta Salário" },
  { re: /\bd[ée]bito\s+autom[áa]tico\b/i, fonte: "Débito Automático" },
  { re: /\btransfer[êe]ncia\b/i, fonte: "Transferência" },
  { re: /\bdinheiro\b/i, fonte: "Dinheiro" },
  { re: /\bpix\b/i, fonte: "PIX" },
];
const fonteEmTexto = (segment) => {
  for (const { re, fonte } of FONTE_KEYWORDS) if (re.test(segment)) return fonte;
  return null;
};

// Parses free text from the "+" quick-entry FAB. Normally returns a single
// draft entry, but when the sentence names two or more amounts each tied to
// their OWN fonte ("1500 em dinheiro e 299 em pix") — a split payment across
// sources, same as launching separate custo records by hand — it returns one
// draft per amount+fonte instead of silently keeping only the largest number.
// Data digitada sem ano: usa o ano que deixa a data mais perto de hoje (virada de ano).
const anoMaisProximo = (mesIdx, dia) => {
  const hoje = new Date();
  const y = hoje.getFullYear();
  const dist = (a) => Math.abs(new Date(a, mesIdx, dia) - hoje);
  return [y - 1, y, y + 1].reduce((m, a) => (dist(a) < dist(m) ? a : m), y);
};
function parseQuickEntry(rawText) {
  let text = rawText.trim();
  const lower = text.toLowerCase();
  let dataStr = null;

  const fullDate = text.match(/(\d{1,2})\/(\d{1,2})(?:\/(\d{2,4}))?/);
  if (fullDate) {
    const d = fullDate[1].padStart(2, "0");
    const m = fullDate[2].padStart(2, "0");
    let y = fullDate[3] || String(anoMaisProximo(Number(m) - 1, Number(d)));
    if (y.length === 2) y = "20" + y;
    dataStr = `${y}-${m}-${d}`;
    text = text.replace(fullDate[0], " ");
  } else {
    const diaMatch = lower.match(/\bdia\s+(\d{1,2})\b/);
    if (diaMatch) {
      const now = new Date();
      const dia = String(parseInt(diaMatch[1], 10)).padStart(2, "0");
      const mes = String(now.getMonth() + 1).padStart(2, "0");
      dataStr = `${now.getFullYear()}-${mes}-${dia}`;
      text = text.replace(new RegExp(diaMatch[0].replace(/\s+/g, "\\s+"), "i"), " ");
    }
  }
  // Horário ("10:00", "10h", "10h30", "às 10") — nunca é valor em R$. Sai do texto
  // antes de procurar valores e, em demanda, vai para os Detalhes.
  let hora = "";
  const horaMatch = text.match(/\b(\d{1,2})\s*(?::|h(?:rs?|s)?)\s*(\d{2})?\b(?!\s*(?:reais|r\$))/i) || text.match(/\bàs\s+(\d{1,2})\b()/i);
  if (horaMatch && +horaMatch[1] <= 23 && (!horaMatch[2] || +horaMatch[2] <= 59)) {
    hora = `${horaMatch[1].padStart(2, "0")}:${horaMatch[2] || "00"}`;
    text = text.replace(horaMatch[0], " ");
  }
  // Mês por extenso: "19 de novembro", "dia 19 ... novembro", "em novembro" (sem dia).
  const MESES_ABREV = ["janeiro","fevereiro","marco","abril","maio","junho","julho","agosto","setembro","outubro","novembro","dezembro"];
  let semDiaNoMes = false;
  if (!fullDate) {
    const mm = lower.normalize("NFD").replace(/[\u0300-\u036f]/g, "").match(/\b(janeiro|fevereiro|marco|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro)\b/);
    if (mm) {
      const mi = MESES_ABREV.indexOf(mm[1]);
      const dm = lower.match(/\b(?:dia\s+)?(\d{1,2})\s+de\b/) || lower.match(/\bdia\s+(\d{1,2})\b/);
      const ano = anoMaisProximo(mi, dm ? +dm[1] : 1);
      if (dm) {
        dataStr = `${ano}-${String(mi + 1).padStart(2, "0")}-${String(+dm[1]).padStart(2, "0")}`;
        text = text.replace(new RegExp("\\b(?:dia\\s+)?" + dm[1] + "(?:\\s+de)?(?![\\d])", "i"), " ");
      } else { semDiaNoMes = true; }
      text = text.replace(new RegExp("\\b" + mm[1].replace("marco", "mar[çc]o") + "\\b", "i"), " ");
    }
  }
  if (!dataStr) dataStr = localISO();
  const textoSemHora = text;

  // "salário" alone suggests income ("recebi meu salário"), but "conta
  // salário" is just the fonte name — strip recognized fonte phrases first so
  // mentioning that account doesn't misclassify a custo as a receita.
  let lowerSemFonte = lower;
  for (const { re } of FONTE_KEYWORDS) lowerSemFonte = lowerSemFonte.replace(re, " ");
  const isReceita = /receb|sal[áa]rio|entrada|venda|renda|dep[óo]sito/i.test(lowerSemFonte);
  const jaRecebido = /\breceb/i.test(lowerSemFonte);
  const jaPago = /\bpagu?ei\b|\bpago\b|\bfeito\b|\bfeita\b|\bquitei\b|\bquitado\b|\bliquidei\b|\bliquidado\b|\bfiz\b/i.test(lowerSemFonte);
  const status = isReceita ? (jaRecebido ? "Recebido" : "Pendente") : (jaPago ? "Pago" : "Pendente");
  // Demanda = compromisso/tarefa: palavra de agenda e NENHUM sinal de dinheiro
  // (R$, "reais", fonte de pagamento, "paguei/recebi"). Ex.: "consulta médica 19/11 10:00".
  const temDinheiro = /r\$|\breais\b|\bvalor\b/i.test(lower) || FONTE_KEYWORDS.some(({ re }) => re.test(lower)) || jaPago || jaRecebido;
  const palavraAgenda = /\b(consulta|exame|retorno|agendar|agende|agendamento|marcar|marque|reuni[ãa]o|entrevista|lembrar|lembrete|ligar|providenciar|renovar|dentista|m[ée]dic[oa]|vistoria|ensaio|show|compromisso|demanda|tarefa)\b/i.test(lower);
  const valoresSoltos = [...text.matchAll(/\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?|\d+(?:,\d{1,2})?/g)];
  const isDemanda = palavraAgenda && !temDinheiro && !isReceita && valoresSoltos.length === 0;
  const tipo = isDemanda ? "demanda" : isReceita ? "receita" : "custo";
  if (isDemanda) {
    const nome = text.replace(/(?<![\p{L}\d])(no|na|em|para|dia|de|do|da|às|as|à)(?![\p{L}\d])/giu, " ").replace(/[,.]/g, " ").replace(/\s+/g, " ").trim();
    return [{ tipo, descricao: (nome || text.trim()).toUpperCase(), valor: 0, data: semDiaNoMes ? "" : dataStr, status: "Pendente", fonte: "", hora }];
  }

  // The dot-grouped form only applies when a ".XXX" group actually follows
  // (the "+" below, not "*") — otherwise a plain 4+ digit run like "2675" or
  // "1500" was being cut to its first 3 digits ("267"/"150") by the grouped
  // alternative matching before the plain one got a chance to run.
  const valorMatches = [...text.matchAll(/\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?|\d+(?:,\d{1,2})?/g)]
    .map(m => ({ raw: m[0], value: parseValorBR(m[0]), index: m.index }));

  // The fonte "for" a given amount is whatever fonte keyword sits between it
  // and the next amount (or the end of the text) — e.g. in "1500 em dinheiro
  // e 299 em pix", "dinheiro" belongs to 1500 and "pix" belongs to 299.
  const comFonte = valorMatches.map((v, i) => {
    const fim = i + 1 < valorMatches.length ? valorMatches[i + 1].index : text.length;
    return { ...v, fonte: fonteEmTexto(text.slice(v.index, fim)) };
  }).filter(v => v.fonte);
  const fontesDistintas = new Set(comFonte.map(v => v.fonte));

  const buildDescricao = () => {
    let t = text;
    for (const v of valorMatches) t = t.replace(v.raw, " ");
    for (const { re } of FONTE_KEYWORDS) t = t.replace(re, " ");
    // Drop connector/filler words so only the subject remains — "Recebi aluguel do
    // VIA IPIRANGA, no dia 10, no valor de 3500" -> "ALUGUEL VIA IPIRANGA".
    t = t
      .replace(/\br\$/gi, " ").replace(/\breais?\b/gi, " ")
      .replace(/\bno valor de\b/gi, " ").replace(/\bvalor de\b/gi, " ")
      .replace(/\bno dia\b/gi, " ").replace(/\bpagamento( de)?\b/gi, " ")
      .replace(/\brecebi\b/gi, " ").replace(/\bpaguei\b/gi, " ").replace(/\bem\b/gi, " ")
      .replace(/[,.]/g, " ");
    // JS's \b treats accented letters (ã, ç, é…) as non-word characters, so
    // "Colchão" would lose its final "o" to a plain \bo\b. Short filler words
    // are matched with Unicode-aware lookarounds instead.
    const palavra = (alts) => new RegExp(`(?<![\\p{L}\\d])(?:${alts})(?![\\p{L}\\d])`, "giu");
    t = t
      .replace(palavra("hoje|no|na|nos|nas"), " ")
      // A trailing "a"/"o" is part of the name ("Plano A"), not an article.
      .replace(palavra("o|a|os|as"), (m, off, whole) => (whole.slice(off + m.length).trim() === "" ? m : " "))
      .replace(palavra("feito|feita|quitei|quitado|liquidei|liquidado|fiz"), " ")
      .replace(palavra("de|da|do|e"), " ")
      .replace(/\s+/g, " ").trim();
    return t.toUpperCase() || "NOVO LANÇAMENTO";
  };
  const descricao = buildDescricao();

  // Split into several drafts only when at least two amounts each resolved to
  // a DIFFERENT fonte — a confident "part here, part there" signal. A lone
  // second number with no fonte word (an installment count, a day already
  // consumed above, etc.) stays a single entry, same as before.
  if (comFonte.length >= 2 && fontesDistintas.size >= 2) {
    return comFonte.map(v => ({ tipo, descricao, valor: v.value, data: dataStr, status, fonte: v.fonte }));
  }

  const valor = valorMatches.length ? valorMatches.reduce((a, b) => (b.value > a.value ? b : a)).value : 0;
  const fonte = fonteEmTexto(text);
  return [{ tipo, descricao, valor, data: dataStr, status, fonte }];
}

// Words too common to mean anything when comparing a custo's descrição
// against a demanda's nome — filtered out of both sides before comparing.
const STOPWORDS_PT = new Set(["DE","DA","DO","DOS","DAS","E","A","O","OS","AS","EM","NO","NA","NOS","NAS","PARA","COM","UM","UMA"]);
const normTokens = (s) => (s || "")
  .normalize("NFD").replace(/[̀-ͯ]/g, "")
  .toUpperCase().replace(/[^A-Z0-9\s]/g, " ")
  .split(/\s+/).filter(w => w.length > 2 && !STOPWORDS_PT.has(w));

// Suggests an open demanda (Pendente/Em Andamento) that a quick-entry custo
// likely resolves — e.g. a "Colchão Rubem" custo matching the "Colchão
// Rubem" demanda. Conservative on purpose: only suggests when EVERY
// significant word of the demanda's nome shows up in the custo's descrição,
// so a partial/loose overlap never triggers a wrong suggestion. The person
// still confirms it with a checkbox before anything closes.
const matchDemanda = (descricao, demandas) => {
  const tokensDesc = new Set(normTokens(descricao));
  if (tokensDesc.size === 0) return null;
  for (const d of demandas) {
    if (d.status === "Concluída") continue;
    const tokensNome = normTokens(d.nome);
    if (tokensNome.length === 0) continue;
    if (tokensNome.every(t => tokensDesc.has(t))) return d;
  }
  return null;
};
// Local calendar date (not UTC): in UTC-4 the UTC date flips to "tomorrow" at 20:00,
// which would stamp new records with the wrong day and the wrong month on the last evening of a month.
const localISO = (d = new Date()) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const todayISO = () => localISO();
const currentMonth = () => localISO().slice(0, 7);
const parseValorBR = (raw) => {
  if (raw === null || raw === undefined || raw === "") return 0;
  let s = String(raw).trim().replace(/\u2212/g, "-").replace(/[^\d.,-]/g, "");
  if (!s) return 0;
  if (s.includes(",")) {
    // Vírgula presente: pontos são milhar, vírgula é decimal — "5.806,00" -> 5806.00
    s = s.replace(/\./g, "").replace(",", ".");
  } else if ((s.match(/\./g) || []).length > 1 || /\.\d{3}$/.test(s)) {
    // Só pontos, em grupos de 3 (ou mais de um ponto) -> são todos separadores de milhar — "5.806" -> 5806
    s = s.replace(/\./g, "");
  }
  // Caso contrário (um único ponto com 1-2 dígitos depois, ex. "5.8") já é o decimal certo.
  return parseFloat(s) || 0;
};
// Value shown inside editable inputs, in Brazilian format ("2.675,00"). Round-
// trips safely through parseValorBR (comma present → dots are thousands).
const fmtValorInput = (n) => {
  if (n === null || n === undefined || n === "") return "";
  const num = Number(n);
  if (!isFinite(num)) return "";
  return num.toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
};
// "Contar a partir de": month ("YYYY-MM") the yearly balance starts counting
// from — lets months with incomplete history stay out of the Saldo do Ano /
// Saldo acumulado. Kept on this device; storage can be blocked, so every
// access is wrapped.
const INICIO_KEY = "cf_inicio_contagem";
// Real receitas only started being logged in September 2026, so earlier months
// would distort the yearly balance — that's the default until changed.
const INICIO_PADRAO = "2026-09";
const TEMA_KEY = "cf_tema";   // "escuro" (default) | "claro" | "auto"
const lerTemaPref = () => { try { const v = localStorage.getItem(TEMA_KEY); return v === "claro" || v === "auto" ? v : "escuro"; } catch (e) { return "escuro"; } };
const salvarTemaPref = (v) => { try { localStorage.setItem(TEMA_KEY, v); } catch (e) { /* storage unavailable — choice just won't persist */ } };
const temaEfetivo = (pref) => pref === "auto"
  ? ((typeof window !== "undefined" && window.matchMedia && window.matchMedia("(prefers-color-scheme: light)").matches) ? "claro" : "escuro")
  : pref;
const lerInicioContagem = () => { try { return localStorage.getItem(INICIO_KEY) || INICIO_PADRAO; } catch (e) { return INICIO_PADRAO; } };
const salvarInicioContagem = (v) => { try { localStorage.setItem(INICIO_KEY, v); } catch (e) { /* storage unavailable — setting just won't persist */ } };
// Index (0–11) of the first counted month for the given year; 0 when nothing
// is set or the saved start belongs to a different year.
const inicioIdxDoAno = (inicio, ano) => {
  if (!inicio) return 0;
  const [y, m] = inicio.split("-").map(Number);
  return y === Number(ano) && m >= 1 && m <= 12 ? m - 1 : 0;
};
const shiftMonth = (mes, delta) => {
  const [y, m] = mes.split("-").map(Number);
  const d = new Date(y, (m - 1) + delta, 1);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
};
const daysInMonthOf = (mes) => {
  const [y, m] = mes.split("-").map(Number);
  return new Date(y, m, 0).getDate();
};
// Sum of valorPago/valorRecebido up to a given day-of-month — used to compare
// "this month so far" against "last month, same point in the month" instead of
// against a full previous month (which always makes the current partial month
// look artificially better early on, and worse near the end).
const pagoAteDia = (custos, mes, dia) => custos
  .filter(c => c.mes === mes && c.dataPagamento && Number(c.dataPagamento.split("-")[2]) <= dia)
  .reduce((s, c) => s + Number(c.valorPago || 0), 0);
const recebidoAteDia = (receitas, mes, dia) => receitas
  .filter(r => r.mes === mes && r.dataRecebimento && Number(r.dataRecebimento.split("-")[2]) <= dia)
  .reduce((s, r) => s + Number(r.valorRecebido || 0), 0);

/* ------------------------------------------------------------------ */
/*  Validação de dados                                                 */
/* ------------------------------------------------------------------ */
// Item 1: valor precisa ser > 0 — bloqueia o salvamento.
const isValorValido = (n) => Number.isFinite(n) && n > 0;

// Item 2: data muito distante do presente — apenas avisa, não bloqueia.
const isDateImplausible = (dateStr) => {
  if (!dateStr) return false;
  const d = new Date(`${dateStr}T00:00:00`);
  if (isNaN(d.getTime())) return false;
  const diffYears = Math.abs(d.getFullYear() - new Date().getFullYear());
  return diffYears >= 5;
};
const confirmDateSanity = async (dateStr, label = "data") => {
  if (!isDateImplausible(dateStr)) return true;
  return confirmar(
    `A ${label} informada (${fmtDate(dateStr)}) parece muito distante da data de hoje. Confirma que está correta?`,
    { titulo: "Data estranha", okLabel: "Está correta" }
  );
};

// Última escolha do olhinho "ocultar valores" (Início/Calendário): a busca e as abas voltam respeitando.
let valoresOcultos = false;

// Excel: célula vazia continua vazia na ida e na volta (zero só quando o zero está gravado).
const celNum = (v) => (v === undefined || v === null || v === "" ? "" : Number(v));
const lerNum = (v) => (v === undefined || v === null || v === "" ? null : Number(v));
const celData = (d) => (d ? fmtDate(d) : "");
const lerData = (v) => parseDateBR(v) || "";
// Arquivos antigos gravavam 0 no pago/recebido vazio: em item ainda não quitado, zero é lido como vazio.
const lerQuitado = (v, quitado) => { const n = lerNum(v); return !quitado && n === 0 ? null : n; };

function exportToExcel(data, prefixo = "Controle_Financeiro", extras = {}) {
  const wb = XLSX.utils.book_new();
  const N = fase(5);   // antes da fase 5: exportação como era (zero em vazio, sem as colunas novas)
  const cn = N ? celNum : (v) => Number(v || 0);
  const cd = N ? celData : fmtDate;

  const custosRows = data.custos.map(c => ({
    "Mês": monthLabel(c.mes), "Ano": c.ano, "Descrição / Categoria": c.descricao,
    "Vencimento": cd(c.vencimento), "Data Pagamento": cd(c.dataPagamento),
    "Valor Previsto (R$)": cn(c.valorPrevisto), "Valor Pago (R$)": cn(c.valorPago),
    "Diferença (R$)": Number(c.valorPago || 0) - Number(c.valorPrevisto || 0),
    "Fonte do Pagamento": c.fonte || "", "Status": c.status, "Observações": c.obs || "", ...(N ? { "Vínculo Fixo": c.fixoId || "" } : {})
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(custosRows), "Custos Mensais");

  const receitasRows = data.receitas.map(r => ({
    "Mês": monthLabel(r.mes), "Ano": r.ano, "Descrição / Origem": r.descricao,
    "Data Recebimento": cd(r.dataRecebimento),
    "Valor Previsto (R$)": cn(r.valorPrevisto), "Valor Recebido (R$)": cn(r.valorRecebido),
    "Diferença (R$)": Number(r.valorRecebido || 0) - Number(r.valorPrevisto || 0),
    "Categoria": r.categoria, "Conta de Destino": r.contaDestino, "Status": r.status, "Observações": r.obs || ""
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(receitasRows), "Receitas Mensais");

  const anos = Array.from(new Set([...data.custos, ...data.receitas].map(x => x.ano).filter(Boolean))).sort();
  const resumoRows = [];
  anos.forEach(ano => {
    MESES.forEach((nome, idx) => {
      const mesKey = `${ano}-${String(idx + 1).padStart(2, "0")}`;
      const cs = data.custos.filter(c => c.mes === mesKey);
      const rs = data.receitas.filter(r => r.mes === mesKey);
      if (cs.length === 0 && rs.length === 0) return;
      const totalPrevistoCusto = cs.reduce((s, c) => s + Number(c.valorPrevisto || 0), 0);
      const totalPagoCusto = cs.reduce((s, c) => s + Number(c.valorPago || 0), 0);
      const totalRecebido = rs.filter(r => !N || !ehDeposito(r)).reduce((s, r) => s + Number(r.valorRecebido || 0), 0);
      resumoRows.push({
        "Ano": ano, "Mês": nome,
        "Previsto (Custos)": totalPrevistoCusto, "Pago (Custos)": totalPagoCusto,
        "Diferença": totalPagoCusto - totalPrevistoCusto,
        "Recebido": totalRecebido, "Saldo do Mês": totalRecebido - totalPagoCusto,
        "Status": cs.some(c => c.status !== "Pago") ? "Pendências" : (cs.length ? "Em dia" : "—")
      });
    });
  });
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(resumoRows), "Resumo Anual");

  const demandasRows = data.demandas.map(d => ({
    "Nome da Demanda": d.nome, "Contato": d.contato || "", "Detalhes": d.detalhes || "",
    "Prazo": cd(d.prazo), "Prioridade": d.prioridade, "Status": d.status, "Observações": d.obs || "",
    ...(N ? { "Criada em": celData(d.criadoEm), "Concluída em": celData(d.concluidaEm) } : {})
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(demandasRows), "Demandas");

  // Listas que ficam fora das 4 abas acima. Na importação, só voltam com uma confirmação separada.
  const { fixos = [], recRec = [], compromissos = [] } = extras;
  const extra = (linhas, nome) => { if (linhas.length > 0) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(linhas), nome); };
  const ativo = (x) => (x.ativo === false ? "Não" : "Sim");
  extra(fixos.map(f => ({ "Descrição": f.descricao, "Valor (R$)": celNum(f.valor), "Dia": f.dia ?? "", "Fonte": f.fonte || "", "Ativo": ativo(f), ...(N ? { "Valor pago esperado (R$)": celNum(f.valorPago), "ID": f.id || "" } : {}) })), "Fixos");
  extra(recRec.map(r => ({ "Descrição": r.descricao, "Valor (R$)": celNum(r.valor), "Dia": r.dia ?? "", "Conta": r.conta || "", "Ativo": ativo(r), ...(N ? { "Categoria": r.categoria || "", "ID": r.id || "" } : {}) })), "Receitas Recorrentes");
  extra(compromissos.filter(x => x.tipo === "parcelamento").map(x => ({ "Descrição": x.descricao, "Valor da parcela (R$)": celNum(x.valor), "Total de parcelas": celNum(x.total), "Início": x.inicio ? monthLabel(x.inicio) : "", ...(N ? { "ID": x.id || "" } : {}) })), "Parcelas");
  extra(compromissos.filter(x => x.tipo === "limite").map(x => ({ "Descrição": x.descricao, "Limite do mês (R$)": celNum(x.valor), ...(N ? { "ID": x.id || "" } : {}) })), "Limites");
  extra(compromissos.filter(x => x.tipo === "meta").map(x => ({ "Descrição": x.descricao, "Alvo (R$)": celNum(x.alvo), "Já guardado (R$)": celNum(x.guardado), "Prazo": x.prazo ? monthLabel(x.prazo) : "", ...(N ? { "ID": x.id || "" } : {}) })), "Metas");

  XLSX.writeFile(wb, `${prefixo}_${todayISO()}.xlsx`);
}

function importFromExcel(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("Falha ao ler o arquivo"));
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const N = fase(5);   // antes da fase 5: importação como era
        const ld = N ? lerData : parseDateBR;
        const custos = [];
        const receitas = [];
        const demandas = [];

        const custosSheet = wb.Sheets["Custos Mensais"];
        if (custosSheet) {
          XLSX.utils.sheet_to_json(custosSheet).forEach((row, i) => {
            const mes = parseMonthLabel(row["Mês"]);
            if (!mes || !row["Descrição / Categoria"]) return;
            custos.push({
              id: uid("c"), mes, ano: parseInt(mes.split("-")[0], 10),
              descricao: row["Descrição / Categoria"], vencimento: ld(row["Vencimento"]),
              dataPagamento: ld(row["Data Pagamento"]),
              valorPrevisto: N ? lerNum(row["Valor Previsto (R$)"]) : (Number(row["Valor Previsto (R$)"]) || 0),
              valorPago: N ? lerQuitado(row["Valor Pago (R$)"], row["Status"] === "Pago") : (row["Valor Pago (R$)"] === undefined || row["Valor Pago (R$)"] === "" ? null : Number(row["Valor Pago (R$)"])),
              fonte: row["Fonte do Pagamento"] || (N ? "" : FONTES[0]), status: row["Status"] || "Pendente",
              obs: row["Observações"] || "", ...(N && row["Vínculo Fixo"] ? { fixoId: String(row["Vínculo Fixo"]) } : {})
            });
          });
        }

        const receitasSheet = wb.Sheets["Receitas Mensais"];
        if (receitasSheet) {
          XLSX.utils.sheet_to_json(receitasSheet).forEach((row) => {
            const mes = parseMonthLabel(row["Mês"]);
            if (!mes || !row["Descrição / Origem"]) return;
            receitas.push({
              id: uid("r"), mes, ano: parseInt(mes.split("-")[0], 10),
              descricao: row["Descrição / Origem"], dataRecebimento: ld(row["Data Recebimento"]),
              valorPrevisto: N ? lerNum(row["Valor Previsto (R$)"]) : (Number(row["Valor Previsto (R$)"]) || 0),
              valorRecebido: N ? lerQuitado(row["Valor Recebido (R$)"], row["Status"] === "Recebido") : (row["Valor Recebido (R$)"] === undefined || row["Valor Recebido (R$)"] === "" ? null : Number(row["Valor Recebido (R$)"])),
              categoria: row["Categoria"] || "", contaDestino: row["Conta de Destino"] || (N ? "" : FONTES[1]),
              status: row["Status"] || "Pendente", obs: row["Observações"] || ""
            });
          });
        }

        const demandasSheet = wb.Sheets["Demandas"];
        if (demandasSheet) {
          XLSX.utils.sheet_to_json(demandasSheet).forEach((row) => {
            if (!row["Nome da Demanda"]) return;
            demandas.push({
              id: uid("d"), nome: row["Nome da Demanda"], contato: row["Contato"] || "",
              detalhes: row["Detalhes"] || "", prazo: ld(row["Prazo"]),
              ...(N ? { criadoEm: lerData(row["Criada em"]), concluidaEm: lerData(row["Concluída em"]) } : {}),
              prioridade: row["Prioridade"] || "Alta", status: row["Status"] || "Pendente",
              obs: row["Observações"] || ""
            });
          });
        }

        // Listas (abas opcionais). Aba ausente = lista atual fica como está.
        const listas = {};
        const lerAba = (nome, chave, montar) => {
          const aba = wb.Sheets[nome];
          if (!N || !aba) return;
          const itens = XLSX.utils.sheet_to_json(aba).filter(r => r["Descrição"]).map(r => ({ id: r["ID"] ? String(r["ID"]) : "", dados: montar(r) }));
          if (itens.length) listas[chave] = itens;
        };
        const mesDe = (v) => parseMonthLabel(v) || "";
        lerAba("Fixos", "fixos", r => ({ descricao: r["Descrição"], valor: lerNum(r["Valor (R$)"]), dia: lerNum(r["Dia"]), fonte: r["Fonte"] || "", ativo: r["Ativo"] !== "Não", valorPago: lerNum(r["Valor pago esperado (R$)"]) }));
        lerAba("Receitas Recorrentes", "recRec", r => ({ descricao: r["Descrição"], valor: lerNum(r["Valor (R$)"]), dia: lerNum(r["Dia"]), conta: r["Conta"] || "", categoria: r["Categoria"] || "", ativo: r["Ativo"] !== "Não" }));
        lerAba("Parcelas", "parcelamento", r => ({ tipo: "parcelamento", descricao: r["Descrição"], valor: lerNum(r["Valor da parcela (R$)"]), total: lerNum(r["Total de parcelas"]), inicio: mesDe(r["Início"]) }));
        lerAba("Limites", "limite", r => ({ tipo: "limite", descricao: r["Descrição"], valor: lerNum(r["Limite do mês (R$)"]) }));
        lerAba("Metas", "meta", r => ({ tipo: "meta", descricao: r["Descrição"], alvo: lerNum(r["Alvo (R$)"]), guardado: lerNum(r["Já guardado (R$)"]), prazo: mesDe(r["Prazo"]) }));

        resolve({ custos, receitas, demandas, listas });
      } catch (err) {
        reject(err);
      }
    };
    reader.readAsArrayBuffer(file);
  });
}

/* ------------------------------------------------------------------ */
/*  Design tokens                                                      */
/* ------------------------------------------------------------------ */
const C = {
  ink: "#F3F5FA", inkSoft: "#B8BFDB", page: "#0A0E1C", card: "#141928",
  muted: "#8B93B5", faint: "#5C6485", border: "#252B45",
  emerald: "#00E0A8", emeraldSoft: "#00E0A82E", emeraldDeep: "#3FF0C0", emeraldLight: "#6EE7C3", emeraldGlow: "rgba(0,224,168,0.4)",
  coral: "#FF5A68", coralSoft: "#FF5A682E", coralDeep: "#FF8B94", coralLight: "#FF9AA3",
  amber: "#FFB929", amberSoft: "#FFB9292E", amberDeep: "#FFCB66", amberLight: "#FFCB66",
  lavender: "#9AA5D1",
  // Text and chips that sit directly on the page wallpaper (outside any card). Same as the card tokens in the dark theme.
  pageInk: "#F3F5FA", pageMuted: "#8B93B5", pageFaint: "#5C6485", pageChip: "#252B45",
};
let shadowSm = "0 1px 3px rgba(0,0,0,0.35), 0 0 0 1px rgba(255,255,255,0.04)";
// Contorno um pouco mais visível nos cards das Análises (só no tema escuro; no claro a sombra não tem esse tom).
const sombraAn = () => shadowSm.replace("rgba(255,255,255,0.04)", "rgba(255,255,255,0.07)");
let shadowMd = "0 10px 30px rgba(0,0,0,0.45), 0 0 0 1px rgba(255,255,255,0.05)";
let shadowNav = "0 -8px 24px rgba(0,0,0,0.35)"; // sombra acima do menu inferior (no claro fica bem mais leve, senão vira uma faixa cinza)
// Themes. "escuro" is the app's identity and the default. "claro": cards, text and accents all light
// (the Saldo card on Início keeps its dark gradient in both themes).
const C_ESCURO = { ...C, barCinza: "#5C6485", gradOut: ["#FF7A85", "#E8434F"], gradIn: ["#2CF0BD", "#00B98A"] };
const PAL_OUT_ESCURO = ["#FF5A68", "#FF8A3D", "#FFC53D", "#F472B6", "#A78BFA", "#38BDF8", "#2DD4BF", "#9AA5D1"];
const PAL_IN_ESCURO = ["#00E0A8", "#22D3EE", "#4FA3FF", "#B5E655", "#818CF8", "#FDE047", "#F0ABFC", "#86EFAC"];
// Claro: tons mais calmos e maduros (menos saturados), ainda bem distintos entre si.
const PAL_OUT_CLARO = ["#D9606A", "#DE8A55", "#D9AE4A", "#C879A0", "#8C82C9", "#5E9FC4", "#4FA99B", "#8E97B8"];
const PAL_IN_CLARO = ["#2EA98A", "#4A9DB5", "#5B7FD0", "#9DBB56", "#C98A4B", "#D2B94E", "#B98AC4", "#E07A8A"];
const SHADOWS_ESCURO = [shadowSm, shadowMd];
const TEMAS = {
  escuro: {},
  claro: {
    page: "#EEF1F8", card: "#FFFFFF", ink: "#141B34", inkSoft: "#3A4466", muted: "#5A6385", faint: "#7A83A3", border: "#DCE1EE",
    emerald: "#00A67E", emeraldSoft: "#00A67E24", emeraldDeep: "#008A69", emeraldLight: "#00A67E",
    coral: "#E0414F", coralSoft: "#E0414F22", coralDeep: "#C73341", coralLight: "#E0414F",
    amber: "#C98300", amberSoft: "#C9830022", amberDeep: "#A86C00", amberLight: "#C98300", lavender: "#6B76A8",
    pageInk: "#141B34", pageMuted: "#5A6385", pageFaint: "#7A83A3", pageChip: "#DCE1EE",
    barCinza: "#AEB6D0", gradOut: ["#E5808A", "#D9606A"], gradIn: ["#4DBFA2", "#2EA98A"],
  },
};
function aplicarTema(modo) {
  Object.assign(C, C_ESCURO, TEMAS[modo] || {});
  const claro = modo === "claro";
  PALETTE_OUT = claro ? PAL_OUT_CLARO : PAL_OUT_ESCURO;
  PALETTE_IN = claro ? PAL_IN_CLARO : PAL_IN_ESCURO;
  shadowSm = claro ? "0 1px 2px rgba(20,27,52,0.08), 0 0 0 1px rgba(20,27,52,0.05)" : SHADOWS_ESCURO[0];
  shadowMd = claro ? "0 10px 28px rgba(20,27,52,0.14), 0 0 0 1px rgba(20,27,52,0.06)" : SHADOWS_ESCURO[1];
  shadowNav = claro ? "0 -4px 14px rgba(20,27,52,0.06)" : "0 -8px 24px rgba(0,0,0,0.35)";
  // Style objects built once at load: refresh the parts that use the palette.
  Object.assign(inputStyle, { border: "1px solid " + C.border, background: C.card, color: C.ink });
  Object.assign(monthNavBtnStyle, { border: `1px solid ${C.border}`, background: C.card, color: C.ink });
  Object.assign(menuItemStyle, { color: C.ink });
}
// Closed tonal system: every chart color is a shade of emerald/amber/coral/ink —
// no unrelated hues, so multi-slice charts still read as "one app", not a mix.
// Saídas (custos): tons quentes primeiro; Entradas (receitas): tons frios/verdes primeiro.
// Cada paleta tem 8 cores bem distintas entre si, para nenhuma fatia se confundir com outra.
let PALETTE_OUT = ["#FF5A68", "#FF8A3D", "#FFC53D", "#F472B6", "#A78BFA", "#38BDF8", "#2DD4BF", "#9AA5D1"];
let PALETTE_IN = ["#00E0A8", "#22D3EE", "#4FA3FF", "#B5E655", "#818CF8", "#FDE047", "#F0ABFC", "#86EFAC"];
// Cor fixa por fonte: "Conta Salário" tem sempre a mesma cor em qualquer gráfico ou mês.
const fonteColor = (name) => PALETTE_OUT[Math.max(0, FONTES.indexOf(contaDaFonte(name))) % PALETTE_OUT.length];
const fonteColorIn = (name) => PALETTE_IN[Math.max(0, FONTES.indexOf(contaDaFonte(name))) % PALETTE_IN.length];
const STATUS_ACCENT = {
  "Pago": C.emerald, "Recebido": C.emerald, "Concluída": C.emerald,
  "Parcial": C.amber, "Em Andamento": C.amber, "Pendente": C.amber,
  "Atrasado": C.coral,
};

function StatusPill({ status }) {
  const dotMap = {
    "Pago": C.emerald, "Recebido": C.emerald, "Concluída": C.emerald,
    "Parcial": C.amber, "Em Andamento": C.amber, "Pendente": C.amber,
    "Atrasado": C.coral,
  };
  const dot = dotMap[status] || C.faint;
  return (
    <span style={{
      display: "inline-flex", alignItems: "center", gap: 6,
      background: "transparent", color: C.muted, fontSize: 11.5, fontWeight: 600,
      padding: "3px 2px", borderRadius: 20, whiteSpace: "nowrap"
    }}>
      <span style={{ width: 6, height: 6, borderRadius: "50%", background: dot, display: "inline-block" }} />
      {status}
    </span>
  );
}

function Avatar({ label, color, icon }) {
  return (
    <div style={{
      width: 40, height: 40, borderRadius: 12, background: `${color}17`,
      display: "flex", alignItems: "center", justifyContent: "center",
      flexShrink: 0, fontWeight: 800, fontSize: 15, color
    }}>
      {icon || (label ? label.charAt(0).toUpperCase() : "?")}
    </div>
  );
}

function ProgressBar({ pct, color = C.emerald, trackColor = C.border, height = 8, overColor = C.coral }) {
  const clamped = Math.max(0, Math.min(100, pct));
  const over = pct > 100;
  return (
    <div style={{ width: "100%", height, borderRadius: height, background: trackColor, overflow: "hidden" }}>
      <div style={{
        width: `${clamped}%`, height: "100%", borderRadius: height,
        background: over ? overColor : color, transition: "width .3s ease"
      }} />
    </div>
  );
}

// Compact chart/list tooltip that shows each series' value, its color dot,
// and its share of the total — a bit more context than a bare number.
// `modo` picks what the extra line says: default = each series' share of the total
// (right for donuts); "saldo" = recebido minus pago; "variacao" = change of Atual vs Anterior.
function RichTooltip({ active, payload, label, total, colorMap, modo }) {
  if (!active || !payload || !payload.length) return null;
  const sum = total ?? payload.reduce((s, p) => s + (Number(p.value) || 0), 0);
  const val = (k) => Number((payload.find(p => p.dataKey === k) || {}).value) || 0;
  const mostrarPct = !modo;
  let extra = null;
  if (modo === "saldo") {
    const s = val("Recebido") - val("Pago");
    extra = { rotulo: "Saldo do mês", texto: fmtBRL(s), cor: s < 0 ? C.coral : C.emerald };
  } else if (modo === "variacao") {
    const ant = val("Anterior"), atu = val("Atual");
    if (ant > 0) {
      const pct = ((atu - ant) / ant) * 100;
      // For costs, going up is the bad direction.
      extra = { rotulo: "Variação", texto: fmtPct(pct), cor: pct > 0 ? C.coral : C.emerald };
    }
  }
  return (
    <div style={{ background: C.card, boxShadow: shadowMd, borderRadius: 10, padding: "10px 12px", fontSize: 12.5, minWidth: 150 }}>
      {label != null && label !== "" && (
        <div style={{ color: C.muted, fontWeight: 700, marginBottom: 6, fontSize: 11.5, textTransform: "uppercase", letterSpacing: 0.3 }}>{label}</div>
      )}
      {payload.map((p, i) => (
        <div key={i} style={{ display: "flex", alignItems: "center", gap: 7, marginTop: i > 0 ? 5 : 0 }}>
          <span style={{ width: 8, height: 8, borderRadius: 3, background: (colorMap && colorMap[p.dataKey]) || p.color || p.fill, flexShrink: 0 }} />
          <span style={{ color: C.ink, flex: 1, whiteSpace: "nowrap" }}>{p.name}</span>
          <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.ink, fontWeight: 700 }}>{fmtBRL(Number(p.value) || 0)}</span>
          {mostrarPct && sum > 0 && <span style={{ color: C.faint, fontSize: 10.5, minWidth: 30, textAlign: "right" }}>{((Number(p.value) / sum) * 100).toFixed(0)}%</span>}
        </div>
      ))}
      {extra && (
        <div style={{ display: "flex", justifyContent: "space-between", gap: 12, marginTop: 8, paddingTop: 7, borderTop: `1px solid ${C.border}` }}>
          <span style={{ color: C.muted, fontWeight: 600 }}>{extra.rotulo}</span>
          <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontWeight: 700, color: extra.cor }}>{extra.texto}</span>
        </div>
      )}
    </div>
  );
}

function Field({ label, children, span }) {
  return (
    <label style={{ display: "flex", flexDirection: "column", gap: 5, fontSize: 13, ...(span ? { gridColumn: `span ${span}` } : {}) }}>
      <span style={{ color: C.muted, fontWeight: 600, letterSpacing: 0.2 }}>{label}</span>
      {children}
    </label>
  );
}

const inputStyle = {
  border: "1px solid " + C.border, borderRadius: 11, padding: "12px 13px",
  fontSize: 14.5, fontFamily: "'Inter', sans-serif", background: C.card,
  color: C.ink, outline: "none",
};

// Native date/month inputs render taller than text inputs on iPad Safari, which
// threw the form rows and the filter labels out of line; pin them to the same height.
const dateInputFix = { textAlign: "left", height: 46, boxSizing: "border-box", WebkitAppearance: "none", appearance: "none", minWidth: 0 };
function TextInput(props) {
  const ehData = props.type === "date" || props.type === "month";
  return <input {...props} style={{ ...inputStyle, ...(ehData ? dateInputFix : {}), ...(props.style||{}) }} />;
}
function TextArea({ rows = 3, ...props }) {
  return (
    <textarea
      rows={rows}
      {...props}
      style={{ ...inputStyle, resize: "vertical", fontFamily: "'Inter', sans-serif", lineHeight: 1.45, ...(props.style || {}) }}
    />
  );
}
function SelectInput({ options, placeholder, ...props }) {
  return (
    <select {...props} style={{ ...inputStyle, ...(props.style||{}) }}>
      {placeholder && !props.value && <option value="">{placeholder}</option>}
      {options.map(o => <option key={o} value={o}>{o}</option>)}
    </select>
  );
}

// Confirmação com o visual do app (no lugar do confirm nativo). Sem o ConfirmHost montado, cai no confirm nativo.
let _abrirConfirm = null;
const confirmar = (mensagem, opcoes = {}) => (_abrirConfirm ? _abrirConfirm({ mensagem, ...opcoes }) : Promise.resolve(window.confirm(mensagem)));
function ConfirmHost() {
  const [cfg, setCfg] = useState(null);
  const ref = useRef(null);
  useEffect(() => {
    _abrirConfirm = (c) => new Promise(res => {
      if (ref.current) ref.current.res(false);
      ref.current = { ...c, res };
      setCfg(ref.current);
    });
    return () => { _abrirConfirm = null; };
  }, []);
  const fechar = (v) => { const c = ref.current; ref.current = null; setCfg(null); if (c) c.res(v); };
  useEffect(() => {
    if (!cfg) return;
    const onKey = (e) => { if (e.key === "Escape") fechar(false); };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [cfg]);
  if (!cfg) return null;
  return (
    <div onClick={() => fechar(false)} style={{ position: "fixed", inset: 0, zIndex: 600, background: "#0A0E1Cb8", display: "flex", alignItems: "center", justifyContent: "center", padding: 20 }}>
      <div onClick={e => e.stopPropagation()} style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 20, maxWidth: 420, width: "100%", padding: "22px 22px 18px", boxShadow: "0 20px 50px #0008", animation: "slideUp .2s ease-out" }}>
        {cfg.titulo && <div style={{ fontFamily: "'Fraunces', serif", fontSize: 19, color: C.ink, marginBottom: 10 }}>{cfg.titulo}</div>}
        <div style={{ whiteSpace: "pre-line", fontSize: 14, lineHeight: 1.55, color: C.ink, marginBottom: 20 }}>{cfg.mensagem}</div>
        <div style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}>
          <button type="button" onClick={() => fechar(false)} style={{ border: `1px solid ${C.border}`, background: "transparent", color: C.muted, borderRadius: 12, padding: "10px 16px", fontSize: 14, fontWeight: 700, cursor: "pointer" }}>{cfg.cancelLabel || "Cancelar"}</button>
          <button type="button" autoFocus onClick={() => fechar(true)} style={{ border: "none", background: cfg.perigo ? C.coral : C.emerald, color: cfg.perigo ? "#fff" : "#0A0E1C", borderRadius: 12, padding: "10px 18px", fontSize: 14, fontWeight: 800, cursor: "pointer" }}>{cfg.okLabel || "Confirmar"}</button>
        </div>
      </div>
    </div>
  );
}

// Se o app ficar aberto na virada do mês e a pessoa estiver vendo o mês que acabou, passa sozinho para o novo mês corrente.
function useMesCorrenteAuto(setMes) {
  const ref = useRef(currentMonth());
  useEffect(() => {
    const checar = () => {
      const atual = currentMonth();
      if (atual === ref.current) return;
      const antigo = ref.current;
      ref.current = atual;
      setMes(m => (m === antigo ? atual : m));
    };
    const t = setInterval(checar, 60000);
    document.addEventListener("visibilitychange", checar);
    return () => { clearInterval(t); document.removeEventListener("visibilitychange", checar); };
  }, []);
}

function Modal({ title, onClose, children, footer, headerExtra, alto = false, bottomInset = 0, maxAltura = 0, fixa = false, compacto = false }) {
  // Enquanto há janela aberta, o "+" rápido some (a ponta dele aparecia na borda da janela).
  useEffect(() => {
    document.body.classList.add("modal-aberto");
    return () => document.body.classList.remove("modal-aberto");
  }, []);
  // Altura sempre pela área visível (dvh). Em tela larga sobram 140px no topo: título e X nunca ficam atrás da barra do navegador.
  const largo = typeof window !== "undefined" && window.innerWidth >= 700;
  const teto = maxAltura > 0 ? `${largo ? Math.max(320, maxAltura - 124) : maxAltura}px` : null;
  return (
    <div style={{
      position: "fixed", inset: 0, background: "#151A2E99", zIndex: 50,
      display: "flex", alignItems: "flex-end", justifyContent: "center",
      padding: bottomInset > 0 ? `0 0 ${bottomInset + 8}px` : (alto ? "0 0 10px" : "0 0 min(5vh, 36px)")
    }} onClick={onClose}>
      <style>{`
        .ptJanela { max-height: 90vh; max-height: 90dvh; }
        .ptJanela.ptFixa { height: 90vh; height: 90dvh; }
        @media (min-width: 700px) {
          .ptJanela { max-height: calc(100vh - 140px - min(5vh, 36px)); max-height: calc(100dvh - 140px - min(5vh, 36px)); }
          .ptJanela.ptAlta { min-height: calc(100dvh - 140px - min(5vh, 36px)); }
          .ptJanela.ptFixa { height: calc(100vh - 140px - min(5vh, 36px)); height: calc(100dvh - 140px - min(5vh, 36px)); }
        }
      `}</style>
      <div
        className={`ptJanela${alto ? " ptAlta" : ""}${fixa ? " ptFixa" : ""}`}
        onClick={e => e.stopPropagation()}
        style={{
          background: C.card, width: "100%", maxWidth: "min(96vw, 1040px)", ...(teto ? { maxHeight: teto, ...(fixa ? { height: teto } : {}), minHeight: 0 } : {}),
          borderRadius: 24, overflow: "hidden", display: "flex", flexDirection: "column",
          boxShadow: "0 -8px 30px #0004", animation: "slideUp .25s ease-out"
        }}
      >
        <div style={{ padding: compacto ? "14px 20px 0" : "28px 28px 0", flexShrink: 0 }}>
          {!compacto && <div style={{ width: 36, height: 4, borderRadius: 4, background: C.border, margin: "0 auto 16px" }} />}
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 4 }}>
            <h3 style={{ margin: 0, fontFamily: "'Fraunces', serif", fontWeight: 700, fontSize: compacto ? 20 : 28, letterSpacing: -0.6, lineHeight: 1.1, color: C.ink }}>{title}</h3>
            {headerExtra}
            <button onClick={onClose} style={{
              border: "none", background: C.border, borderRadius: "50%", width: 32, height: 32,
              display: "flex", alignItems: "center", justifyContent: "center", cursor: "pointer", color: C.ink
            }}><X size={16} /></button>
          </div>
        </div>
        <div style={{ padding: "14px 28px 0", overflowY: "auto", flex: 1, WebkitMaskImage: "linear-gradient(to bottom, transparent 0, #000 14px)", maskImage: "linear-gradient(to bottom, transparent 0, #000 14px)" }}>
          {children}
        </div>
        {footer && (
          <div style={{
            flexShrink: 0, padding: "16px 28px calc(16px + env(safe-area-inset-bottom))",
            borderTop: `1px solid ${C.border}`, boxShadow: "0 -6px 16px rgba(0,0,0,0.25)"
          }}>
            {footer}
          </div>
        )}
        {!footer && <div style={{ height: "calc(12px + env(safe-area-inset-bottom))", flexShrink: 0 }} />}
      </div>
    </div>
  );
}

// Data em linha de lista: inteira em tela larga; no celular dd/mm (com o ano só quando não é o atual).
function DataLinha({ d }) {
  const t = String(d || "");
  if (t.length < 10) return <>{fmtDate(d)}</>;
  const ano = t.slice(0, 4) !== todayISO().slice(0, 4) ? `/${t.slice(2, 4)}` : "";
  return <><span className="hdFull">{fmtDate(d)}</span><span className="hdCurto">{`${t.slice(8, 10)}/${t.slice(5, 7)}${ano}`}</span></>;
}

function SummaryCard({ icon, label, value, tone = "ink", sub }) {
  const colors = { ink: C.ink, green: C.emerald, red: C.coral, gold: C.amber };
  const c = colors[tone];
  return (
    <div className="tap" style={{
      background: C.card, boxShadow: shadowSm, borderRadius: 16,
      padding: "16px 17px", flex: "1 1 140px", minWidth: 140
    }}>
      <div style={{ display: "flex", alignItems: "center", gap: 6, color: C.muted, fontSize: 11.5, fontWeight: 700, marginBottom: 9, textTransform: "uppercase", letterSpacing: 0.4 }}>
        {icon}{label}
      </div>
      <div style={{
        fontFamily: "'IBM Plex Mono', monospace", fontSize: 21, fontWeight: 700,
        color: c, fontVariantNumeric: "tabular-nums", letterSpacing: -0.3
      }}>{value}</div>
      {sub && <div style={{ fontSize: 11, color: C.faint, marginTop: 6 }}>{sub}</div>}
    </div>
  );
}

// One unified card with divided columns, instead of several separate boxes —
// this is the "single widget" pattern real fintech dashboards use for quick stats.
function StatRow({ stats }) {
  const colors = { ink: C.ink, green: C.emerald, red: C.coral, gold: C.amber };
  return (
    <div className="in tap" style={{
      background: C.card, boxShadow: shadowSm, borderRadius: 18,
      display: "flex", marginBottom: 20, overflow: "hidden"
    }}>
      {stats.map((s, i) => (
        <div key={i} style={{
          flex: 1, padding: "16px 14px", minWidth: 0,
          borderLeft: i > 0 ? `1px solid ${C.border}` : "none"
        }}>
          <div style={{
            display: "flex", alignItems: "center", gap: 5, color: C.muted, fontSize: 10.5, fontWeight: 700,
            marginBottom: 8, textTransform: "uppercase", letterSpacing: 0.3, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis"
          }}>
            {s.icon}{s.label}
          </div>
          <div className="kpiVal" style={{
            fontFamily: "'IBM Plex Mono', monospace", fontSize: 17, fontWeight: 700,
            color: colors[s.tone || "ink"], fontVariantNumeric: "tabular-nums", letterSpacing: -0.3,
            whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis"
          }}>{s.value}</div>
          {s.trend && (
            <div style={{
              display: "flex", alignItems: "center", gap: 3, marginTop: 4, fontSize: 10.5, fontWeight: 700,
              color: s.trend.good ? C.emerald : C.coral
            }}>
              {s.trend.pct >= 0 ? <TrendingUp size={10} /> : <TrendingDown size={10} />}
              {Math.abs(s.trend.pct).toFixed(0)}% vs mês ant. até hoje
            </div>
          )}
        </div>
      ))}
    </div>
  );
}

// Filters wrapped in one consistent card, instead of raw labels+selects floating
// directly on the page background.
function FilterBar({ children }) {
  return (
    <div style={{
      background: C.card, boxShadow: shadowSm, borderRadius: 16,
      padding: "14px 16px", marginBottom: 20, display: "flex", flexWrap: "wrap", gap: 14, alignItems: "flex-end"
    }}>
      {children}
    </div>
  );
}

const NAV_ITEMS = [
  { key: "dashboard", label: "Início", icon: TrendingUp },
  { key: "custos", label: "Custos", icon: Wallet },
  { key: "receitas", label: "Receitas", icon: PiggyBank },
  { key: "resumo", label: "Anual", icon: IcoAnual },
  { key: "demandas", label: "Tarefas", icon: ClipboardList },
  { key: "calendario", label: "Calendário", icon: IcoAgenda },
];

// Global action, not a screen: reachable from any tab, opens a sheet on top
// of whatever the person is doing, and returns them there once confirmed.
// + Rápido aprende com o uso: só SUGERE (fonte mais usada, com 2+ lançamentos e 60% ou mais; último valor pago). Nada é salvo sem conferir.
function sugerirPeloHistorico(descricao, custos) {
  const k = nomeBaseCusto(descricao);
  if (!k) return {};
  const iguais = custos.filter(c => nomeBaseCusto(c.descricao) === k);
  const cont = {};
  iguais.forEach(c => { if (c.fonte) cont[c.fonte] = (cont[c.fonte] || 0) + 1; });
  const total = Object.values(cont).reduce((a, b) => a + b, 0);
  const top = Object.entries(cont).sort((a, b) => b[1] - a[1])[0];
  const ultimo = iguais.filter(c => Number(c.valorPago) > 0).sort((a, b) => String(b.dataPagamento || b.mes).localeCompare(String(a.dataPagamento || a.mes)))[0];
  return { fonte: top && total >= 2 && top[1] / total >= 0.6 ? top[0] : null, valor: ultimo ? Number(ultimo.valorPago) : null };
}

function QuickAddFab({ custos = [], onAddCusto, onAddReceita, onAddDemanda, demandas = [], onResolveDemanda, ocultarBotao = false }) {
  const [open, setOpen] = useState(false);
  // Atalho "Rápido" do Início abre o mesmo lançamento rápido por texto.
  useEffect(() => {
    const abrir = () => setOpen(true);
    window.addEventListener("pt-lancamento-rapido", abrir);
    return () => window.removeEventListener("pt-lancamento-rapido", abrir);
  }, []);
  const [step, setStep] = useState("input");
  const [text, setText] = useState("");
  const [draft, setDraft] = useState(null);
  const [saving, setSaving] = useState(false);

  const reset = () => { setOpen(false); setStep("input"); setText(""); setDraft(null); setSaving(false); };

  // draft is always an array — 1 item normally, 2+ when the sentence named a
  // split payment across different fontes (see parseQuickEntry). Each custo
  // entry also gets a matchedDemanda suggestion when its descrição clearly
  // corresponds to an open demanda (see matchDemanda) — pre-checked,
  // the person can untick it; ticked ones also mark that demanda Concluída on save.
  const analisar = async () => {
    if (!text.trim()) return;
    const parsed = parseQuickEntry(text).map(d => {
      if (d.tipo !== "custo") return d;
      const matched = matchDemanda(d.descricao, demandas);
      return matched ? { ...d, matchedDemandaId: matched.id, matchedDemandaNome: matched.nome, resolverDemanda: true } : d;
    });
    if (parsed.every(p => p.tipo !== "demanda" && !isValorValido(p.valor))) {
      const continuar = await confirmar(
        "Não encontrei nenhum valor no texto digitado. Quer continuar e preencher o valor manualmente na próxima tela?",
        { okLabel: "Continuar" }
      );
      if (!continuar) return;
    }
    // Amounts go into the editable field in Brazilian format ("2.675,00").
    setDraft(parsed.map(d => {
      const base = { ...d, valor: isValorValido(d.valor) ? fmtValorInput(d.valor) : "", prioridade: "Média" };
      if (d.tipo !== "custo") return base;
      const s = sugerirPeloHistorico(d.descricao, custos);
      const aviso = [];
      if (!base.fonte && s.fonte) { base.fonte = s.fonte; aviso.push("fonte mais usada"); }
      if (!base.valor && s.valor && parsed.length === 1) { base.valor = fmtValorInput(s.valor); aviso.push("último valor pago"); }
      return aviso.length ? { ...base, sugerido: aviso.join(" e ") } : base;
    }));
    setStep("review");
  };

  const updateDraft = (i, patch) => setDraft(ds => ds.map((d, j) => (j === i ? { ...d, ...patch } : d)));
  // Removing the last remaining card leaves nothing to confirm, so close the
  // whole flow instead of stranding an empty review screen.
  const removeDraft = (i) => {
    const next = draft.filter((_, j) => j !== i);
    if (next.length === 0) reset(); else setDraft(next);
  };

  const salvar = async () => {
    if (saving || !draft || draft.length === 0) return;
    if (draft.some(d => !d.descricao || !d.descricao.trim())) { alert("Preencha a descrição de todos os lançamentos."); return; }
    if (draft.some(d => d.tipo !== "demanda" && !d.data)) { alert("Preencha a data de todos os lançamentos."); return; }
    if (draft.some(d => d.tipo === "custo" && !d.fonte)) { alert("Escolha a fonte de pagamento de cada custo."); return; }
    const valores = draft.map(d => parseValorBR(d.valor));
    if (draft.some((d, i) => d.tipo !== "demanda" && !isValorValido(valores[i]))) {
      alert("Cada lançamento precisa de um valor maior que zero.");
      return;
    }
    if (draft[0].data && !(await confirmDateSanity(draft[0].data, draft[0].tipo === "custo" ? "data de vencimento" : draft[0].tipo === "demanda" ? "prazo" : "data de recebimento"))) return;
    setSaving(true);
    try {
      for (let i = 0; i < draft.length; i++) {
        const d = draft[i];
        const valorNum = valores[i];
        const mes = d.data.slice(0, 7);
        const anoNum = parseInt(d.data.slice(0, 4), 10);
        const status = d.status || "Pendente";
        if (d.tipo === "demanda") {
          await onAddDemanda({
            nome: d.descricao, contato: "",
            detalhes: d.hora ? `Horário: ${d.hora}` : "",
            prazo: d.data || "", prioridade: d.prioridade || "Média", status: "Pendente", obs: "", criadoEm: todayISO(), concluidaEm: ""
          });
        } else if (d.tipo === "custo") {
          await onAddCusto({
            mes, ano: anoNum, descricao: d.descricao,
            vencimento: d.data, dataPagamento: status === "Pago" ? d.data : "",
            valorPrevisto: valorNum, valorPago: status === "Pago" ? valorNum : null,
            fonte: d.fonte || FONTES[0], status, obs: ""
          });
          if (d.matchedDemandaId && d.resolverDemanda && onResolveDemanda) {
            await onResolveDemanda(d.matchedDemandaId);
          }
        } else {
          await onAddReceita({
            mes, ano: anoNum, descricao: d.descricao, dataRecebimento: d.data,
            valorPrevisto: valorNum, valorRecebido: status === "Recebido" ? valorNum : null,
            categoria: d.categoria || "", contaDestino: d.fonte || destinoPadraoReceita(d.descricao) || FONTES[1],
            status, obs: ""
          });
        }
      }
      reset();
    } finally {
      setSaving(false);
    }
  };

  // The button slides away while scrolling down (so it never covers a value or the
  // trash icon of the row underneath) and comes back as soon as the person scrolls up.
  const [escondido, setEscondido] = useState(false);
  useEffect(() => {
    let ultimo = window.scrollY || 0;
    const onScroll = () => {
      const y = window.scrollY || 0;
      if (y > ultimo + 8 && y > 80) setEscondido(true);
      else if (y < ultimo - 8 || y <= 80) setEscondido(false);
      ultimo = y;
    };
    window.addEventListener("scroll", onScroll, { passive: true });
    return () => window.removeEventListener("scroll", onScroll);
  }, []);

  return (
    <>
      {!ocultarBotao && <button className="tap fab-rapido" onClick={() => setOpen(true)} title="Lançamento rápido" aria-hidden={escondido} tabIndex={escondido ? -1 : 0} style={{
        position: "fixed", right: 8, bottom: "calc(88px + env(safe-area-inset-bottom))", zIndex: 42,
        width: 42, height: 42, borderRadius: 21, border: "none",
        background: C.emerald, color: "#0A0E1C", cursor: "pointer",
        display: "flex", alignItems: "center", justifyContent: "center",
        boxShadow: "0 6px 16px rgba(0,224,168,0.28)",
        transform: escondido ? "translateY(110px) scale(0.9)" : "translateY(0) scale(1)",
        opacity: escondido ? 0 : 0.82, pointerEvents: escondido ? "none" : "auto",
        transition: "transform .25s ease, opacity .2s ease"
      }}>
        <Plus size={24} strokeWidth={2} />
      </button>}

      {open && step === "input" && (
        <Modal title="Lançamento rápido" onClose={reset}>
          <div style={{ display: "flex", flexDirection: "column", gap: 12 }}>
            <span style={{ fontSize: 12.5, color: C.muted, lineHeight: 1.5 }}>
              Descreva em texto livre — ex: "aluguel 2675 dia 10" ou "recebi 800 freelance dia 15".
            </span>
            <TextArea rows={3} autoFocus value={text} onChange={e => setText(e.target.value)} placeholder="Digite aqui..." />
            <button className="tap" onClick={analisar} style={{ ...addBtnStyle, justifyContent: "center" }}>
              <Check size={16} /> Analisar
            </button>
          </div>
        </Modal>
      )}

      {open && step === "review" && draft && (
        <Modal
          title={draft.length > 1 ? `Confirmar ${draft.length} lançamentos` : "Confirmar lançamento"}
          onClose={reset}
          footer={
            <button type="button" onClick={salvar} disabled={saving} style={{ ...addBtnStyle, width: "100%", justifyContent: "center", opacity: saving ? 0.7 : 1, cursor: saving ? "default" : "pointer" }}>
              <Check size={16} /> {saving ? "Salvando..." : draft.length > 1 ? `Salvar os ${draft.length} lançamentos` : "Salvar"}
            </button>
          }
        >
          <div style={{ display: "flex", flexDirection: "column", gap: 16 }}>
            {draft.length > 1 && (
              <div style={{ fontSize: 12, color: C.muted, lineHeight: 1.5 }}>
                Encontrei {draft.length} valores com fontes diferentes nessa frase — conferi cada um separado, como um pagamento dividido. Confira antes de salvar.
              </div>
            )}
            {draft.map((d, i) => (
              <div key={i} style={{
                display: "grid", gridTemplateColumns: "minmax(0, 1fr) minmax(0, 1fr)", gap: 12,
                ...(draft.length > 1 ? { padding: 14, border: `1px solid ${C.border}`, borderRadius: 14 } : {})
              }}>
                {draft.length > 1 && (
                  <div style={{ gridColumn: "span 2", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                    <span style={{ fontSize: 11.5, fontWeight: 700, color: C.muted, textTransform: "uppercase", letterSpacing: 0.3 }}>Lançamento {i + 1}</span>
                    <button type="button" onClick={() => removeDraft(i)} style={{ border: "none", background: "transparent", color: C.coral, cursor: "pointer", display: "flex", alignItems: "center", padding: 2 }} aria-label="Remover este lançamento">
                      <Trash2 size={16} />
                    </button>
                  </div>
                )}
                <Field label="Tipo">
                  <div style={{ display: "flex", gap: 8 }}>
                    {["custo", "receita", "demanda"].map(t => (
                      <button key={t} type="button" onClick={() => updateDraft(i, { tipo: t })} style={{
                        flex: 1, padding: "9px 0", borderRadius: 10, border: `1px solid ${d.tipo === t ? C.emerald : C.border}`,
                        background: d.tipo === t ? C.emeraldSoft : C.card, color: d.tipo === t ? C.emerald : C.muted,
                        fontWeight: 700, fontSize: 12.5, cursor: "pointer"
                      }}>{t === "custo" ? "Custo" : t === "receita" ? "Receita" : "Demanda"}</button>
                    ))}
                  </div>
                </Field>
                {d.tipo === "demanda"
                  ? <Field label="Horário (opcional)"><TextInput type="time" value={d.hora || ""} onChange={e => updateDraft(i, { hora: e.target.value })} /></Field>
                  : <Field label="Valor (R$)"><TextInput type="text" inputMode="decimal" placeholder="0,00" value={d.valor} onChange={e => updateDraft(i, { valor: e.target.value })} /></Field>}
                <Field label="Descrição" span={2}><TextInput value={d.descricao} onChange={e => updateDraft(i, { descricao: e.target.value })} /></Field>
                <Field label={d.tipo === "custo" ? "Vencimento" : d.tipo === "demanda" ? "Prazo / data" : "Recebimento"}>
                  <TextInput type="date" value={d.data} onChange={e => updateDraft(i, { data: e.target.value })} />
                </Field>
                {d.tipo === "demanda" ? (
                  <Field label="Prioridade" span={2}><SelectInput options={PRIORIDADES} value={d.prioridade || "Média"} onChange={e => updateDraft(i, { prioridade: e.target.value })} /></Field>
                ) : (<>
                <Field label={d.tipo === "custo" ? "Fonte de Pagamento" : "Conta de Destino"}>
                  <SelectInput options={opcoesFonte(d.fonte)} placeholder={d.tipo === "custo" ? "Escolha a fonte" : undefined} value={d.fonte || (d.tipo === "custo" ? "" : (destinoPadraoReceita(d.descricao) || FONTES[1]))} onChange={e => updateDraft(i, { fonte: e.target.value })} />
                  {d.fonte === "Transferência" && <div style={{ fontSize: 11, color: C.amber, marginTop: 4 }}>Escolha de qual conta saiu: Transferência (Corrente) ou (Salário).</div>}
                </Field>
                <Field label="Status">
                  <SelectInput options={d.tipo === "custo" ? STATUS_CUSTO : STATUS_RECEITA} value={d.status || "Pendente"} onChange={e => updateDraft(i, { status: e.target.value })} />
                </Field>
                </>)}
                {d.sugerido && d.tipo === "custo" && (
                  <div style={{ gridColumn: "span 2", fontSize: 12, color: C.amber, lineHeight: 1.5 }}>Sugerido pelo seu histórico: {d.sugerido}. Confira antes de salvar.</div>
                )}
                {d.matchedDemandaId && (
                  <label style={{
                    gridColumn: "span 2", display: "flex", alignItems: "center", gap: 8,
                    padding: "9px 12px", borderRadius: 10, background: C.emeraldSoft,
                    fontSize: 12.5, color: C.emerald, fontWeight: 600, cursor: "pointer"
                  }}>
                    <input type="checkbox" checked={!!d.resolverDemanda} onChange={e => updateDraft(i, { resolverDemanda: e.target.checked })} style={{ accentColor: C.emerald, width: 15, height: 15 }} />
                    Marcar a demanda "{d.matchedDemandaNome}" como Concluída
                  </label>
                )}
              </div>
            ))}
          </div>
        </Modal>
      )}
    </>
  );
}

function BottomNav({ tab, setTab }) {
  return (
    <nav style={{
      position: "fixed", bottom: 0, left: 0, right: 0, zIndex: 40,
      background: C.card, boxShadow: `0 -1px 0 ${C.border}, ${shadowNav}`,
      display: "flex", justifyContent: "space-around", padding: "10px max(6px, calc((100vw - 760px) / 2)) calc(10px + env(safe-area-inset-bottom))"
    }}>
      {NAV_ITEMS.filter(i => i.key !== "calendario" || fase(4)).map(item => {
        const Icon = item.icon;
        const active = tab === item.key;
        return (
          <button key={item.key} className="tap" onClick={() => setTab(item.key)} style={{
            display: "flex", flexDirection: "column", alignItems: "center", gap: 4,
            border: "none", background: "transparent", cursor: "pointer",
            padding: "4px 6px", flex: 1, maxWidth: 92
          }}>
            <div style={{
              display: "flex", alignItems: "center", justifyContent: "center",
              width: active ? 52 : 36, height: 30, borderRadius: 15,
              background: active ? C.emerald : "transparent",
              boxShadow: active ? `0 4px 12px ${C.emeraldGlow}` : "none",
              transition: "all .25s cubic-bezier(.34,1.56,.64,1)"
            }}>
              <Icon size={24} color={active ? "#fff" : C.faint} strokeWidth={active ? 2 : ICO_TRACO} />
            </div>
            <span style={{ fontSize: 10.5, fontWeight: active ? 800 : 600, color: active ? C.emerald : C.faint, transition: "color .2s" }}>
              {item.label}
            </span>
          </button>
        );
      })}
    </nav>
  );
}

function LoginScreen({ onLogin, error, loading }) {
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");

  const submit = (e) => {
    e.preventDefault();
    onLogin(email, password);
  };

  return (
    <div style={{
      minHeight: "100vh", display: "flex", flexDirection: "column", justifyContent: "center",
      background: `linear-gradient(160deg, #0A0E1C 0%, #131A30 60%, #16203C 100%)`,
      fontFamily: "'Inter', sans-serif", padding: 24
    }}>
      <style>{`@import url('https://fonts.googleapis.com/css2?family=Fraunces:wght@600;700&family=Inter:wght@400;500;600;700&display=swap');`}</style>
      <div style={{ marginBottom: 28, textAlign: "center" }}>
        <div style={{ fontFamily: "'Fraunces', serif", fontSize: 14, color: C.lavender, marginBottom: 4 }}>Livro-Razão</div>
        <div style={{ fontFamily: "'Fraunces', serif", fontSize: 28, fontWeight: 700, color: "#F3F5FA" }}>Pauta Tutti</div>
      </div>
      <form onSubmit={submit} style={{
        background: C.card, borderRadius: 20, padding: "26px 22px", width: "100%", maxWidth: 360,
        margin: "0 auto", display: "flex", flexDirection: "column", gap: 14, boxShadow: shadowMd
      }}>
        <Field label="E-mail">
          <TextInput type="email" autoFocus value={email} onChange={e => setEmail(e.target.value)} />
        </Field>
        <Field label="Senha">
          <TextInput type="password" value={password} onChange={e => setPassword(e.target.value)} />
        </Field>
        {error && <div style={{ fontSize: 12.5, color: C.coral, fontWeight: 600 }}>{error}</div>}
        <button type="submit" disabled={loading} style={{
          display: "flex", alignItems: "center", justifyContent: "center", gap: 6,
          background: C.emerald, color: "#fff", border: "none", borderRadius: 12,
          padding: "13px 14px", fontSize: 14.5, fontWeight: 700, cursor: "pointer",
          opacity: loading ? 0.7 : 1, marginTop: 4
        }}>
          {loading ? "Entrando…" : "Entrar"}
        </button>
      </form>
    </div>
  );
}
// "Adicionar à Tela de Início": abre em tela cheia, com nome e ícone próprios. Tudo opcional e à prova de falha
// (sem suporte do navegador, simplesmente não faz nada). Não cria service worker nem manifesto, então não há modo offline.
function instalarComoApp(claro) {
  try {
    const meta = (name, content) => {
      let m = document.querySelector(`meta[name="${name}"]`);
      if (!m) { m = document.createElement("meta"); m.setAttribute("name", name); document.head.appendChild(m); }
      m.setAttribute("content", content);
    };
    meta("apple-mobile-web-app-capable", "yes");
    meta("mobile-web-app-capable", "yes");
    meta("apple-mobile-web-app-title", "Pauta Tutti");
    meta("apple-mobile-web-app-status-bar-style", claro ? "default" : "black");
    meta("theme-color", C.page);
    // Ícone só se a página ainda não tiver um: pauta de 5 linhas com uma nota.
    if (!document.querySelector('link[rel="apple-touch-icon"]')) {
      const cv = document.createElement("canvas");
      cv.width = 180; cv.height = 180;
      const g = cv.getContext("2d");
      if (g) {
        g.fillStyle = "#0A0E1C"; g.fillRect(0, 0, 180, 180);
        g.strokeStyle = "#4FE8BE"; g.fillStyle = "#4FE8BE"; g.lineCap = "round";
        g.lineWidth = 4;
        for (let i = 0; i < 5; i++) { g.beginPath(); g.moveTo(28, 62 + i * 14); g.lineTo(152, 62 + i * 14); g.stroke(); }
        g.beginPath(); g.ellipse(86, 104, 14, 10, -0.35, 0, Math.PI * 2); g.fill();
        g.lineWidth = 5; g.beginPath(); g.moveTo(99, 101); g.lineTo(99, 40); g.stroke();
        const link = document.createElement("link");
        link.rel = "apple-touch-icon";
        link.href = cv.toDataURL("image/png");
        document.head.appendChild(link);
      }
    }
  } catch (e) { /* sem suporte: segue sem */ }
}

export default function App() {
  // No toque, o balão do gráfico ficava preso: ao tocar fora do gráfico ele se fecha.
  useEffect(() => {
    const fechar = (e) => {
      document.querySelectorAll(".recharts-wrapper").forEach(w => {
        if (!w.contains(e.target)) w.dispatchEvent(new MouseEvent("mouseout", { bubbles: true, relatedTarget: document.body }));
      });
    };
    document.addEventListener("pointerdown", fechar, true);
    return () => document.removeEventListener("pointerdown", fechar, true);
  }, []);
  useEffect(() => { document.title = "Pauta Tutti"; }, []);
  const [user, setUser] = useState(undefined); // undefined = checking, null = logged out
  const [authError, setAuthError] = useState("");
  const [authLoading, setAuthLoading] = useState(false);
  const [custos, setCustos] = useState([]);
  const [receitas, setReceitas] = useState([]);
  const [demandas, setDemandas] = useState([]);
  const [fixos, setFixos] = useState([]);
  const [compromissos, setCompromissos] = useState([]);
  const [fixosErro, setFixosErro] = useState(false);
  const [recRec, setRecRec] = useState([]);
  const [recRecErro, setRecRecErro] = useState(false);
  const [loadedFlags, setLoadedFlags] = useState({ custos: false, receitas: false, demandas: false });
  const [tab, setTab] = useState("dashboard");
  const [temaPref, setTemaPref] = useState(lerTemaPref);
  const temaAtual = temaEfetivo(temaPref);
  useEffect(() => { if (fase(4)) instalarComoApp(temaAtual === "claro"); }, [temaAtual]);
  aplicarTema(temaAtual);   // before anything renders, so every C.* below already reads the right palette
  const escolherTema = (v) => { setTemaPref(v); salvarTemaPref(v); };
  const [inicioContagem, setInicioContagem] = useState(lerInicioContagem);
  const mudarInicioContagem = (v) => { setInicioContagem(v); salvarInicioContagem(v); };
  const [jumpTarget, setJumpTarget] = useState(null);
  const goToItem = (tab, id, extra = {}) => { setTab(tab); setJumpTarget({ tab, id, ...extra }); };
  const [saveError, setSaveError] = useState(false);
  const fileInputRef = useRef(null);
  const [menuOpen, setMenuOpen] = useState(false);

  const loading = !(loadedFlags.custos && loadedFlags.receitas && loadedFlags.demandas);
  const data = useMemo(() => ({ custos, receitas, demandas }), [custos, receitas, demandas]);
  // Dia de hoje: se o app passa a noite aberto (ou volta do segundo plano), tudo o que depende da data é recalculado.
  // Com uma janela aberta (formulário), a troca espera para não perder o que está sendo digitado.
  const [diaHoje, setDiaHoje] = useState(localISO);
  const [, setHoraHoje] = useState(() => new Date().getHours());
  useEffect(() => {
    const sync = () => {
      if (document.body && document.body.classList.contains("modal-aberto")) return;
      const agora = localISO();
      setDiaHoje(prev => (prev === agora ? prev : agora));
      setHoraHoje(new Date().getHours() * 60 + new Date().getMinutes());
    };
    const t = setInterval(sync, 60000);
    document.addEventListener("visibilitychange", sync);
    window.addEventListener("focus", sync);
    window.addEventListener("pageshow", sync);
    return () => {
      clearInterval(t);
      document.removeEventListener("visibilitychange", sync);
      window.removeEventListener("focus", sync);
      window.removeEventListener("pageshow", sync);
    };
  }, []);
  const [dispVer, setDispVer] = useState(0);
  useEffect(() => { const f = () => setDispVer(v => v + 1); DISP_OUVINTES.add(f); return () => { DISP_OUVINTES.delete(f); }; }, []);
  const central = useCentralAvisos(custos, demandas, fixos, 14, `${diaHoje}|${dispVer}`);
  const sugestoes = useSugestoes(custos, fixos, diaHoje);
  const nAtrasadosApp = central.nUrgentes;
  // Aviso "mês fechou": nos 10 primeiros dias do mês, enquanto não for aberto ou dispensado neste aparelho.
  const mesFechado = shiftMonth(currentMonth(), -1);
  const [fechVisto, setFechVisto] = useState(() => { try { return localStorage.getItem(`pt_fech_${mesFechado}`) === "1"; } catch (e) { return false; } });
  const [fechAberto, setFechAberto] = useState(false);
  const marcarFechVisto = () => { setFechVisto(true); try { localStorage.setItem(`pt_fech_${mesFechado}`, "1"); } catch (e) { /* sem armazenamento */ } };
  const fechamentoAviso = useMemo(() => {
    if (!fase(3) || fechVisto || new Date().getDate() > 10) return null;
    const tem = custos.some(c => c.mes === mesFechado && c.valorPago != null) || receitas.some(r => r.mes === mesFechado && r.valorRecebido != null);
    return tem ? { mes: mesFechado, nome: MESES[Number(mesFechado.slice(5, 7)) - 1] } : null;
  }, [fechVisto, custos, receitas, mesFechado, diaHoje]);
  // Limites do mês a 80% ou mais: aparecem na Central, mas não entram na contagem do sino.
  const limitesAlerta = useMemo(() => (fase(4) ? compromissos : []).filter(x => x.tipo === "limite" && Number(x.valor) > 0)
    .map(l => ({ id: l.id, nome: l.descricao, limite: Number(l.valor), gasto: gastoDoLimite(l, custos, currentMonth()) }))
    .filter(x => x.limite > 0 && x.gasto / x.limite >= 0.8).sort((a, b) => b.gasto / b.limite - a.gasto / a.limite), [compromissos, custos, diaHoje]);
  const agenda = fase(2) ? agendaTarefas(demandas) : { hoje: [], amanha: [] };
  const agendaPendHoje = agenda.hoje.some(t => !t.passou);
  // Central de avisos: abre por cima da aba atual (sino do topo) ou a partir do Início. null = fechada; { hidden } = valores ocultos?
  const [centralAberta, setCentralAberta] = useState(null);
  const [buscaAberta, setBuscaAberta] = useState(false);
  // Atalho da busca no PC: "/" (fora de campos de texto) ou Ctrl/Cmd+K.
  useEffect(() => {
    const onKey = (e) => {
      const t = e.target; const tag = (t && t.tagName) || "";
      const digitando = tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT" || (t && t.isContentEditable);
      const combo = (e.ctrlKey || e.metaKey) && !e.altKey && String(e.key).toLowerCase() === "k";
      const barra = e.key === "/" && !digitando && !e.ctrlKey && !e.metaKey && !e.altKey;
      if (!fase(4) || (!combo && !barra)) return;
      e.preventDefault();
      if (!document.body.classList.contains("modal-aberto")) setBuscaAberta(true);
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, []);
  const receitasRenda = useMemo(() => receitas.filter(r => !ehDeposito(r)), [receitas]);
  const depositosRec = useMemo(() => receitas.filter(ehDeposito), [receitas]);

  useEffect(() => {
    const unsub = onAuthStateChanged(auth, (u) => setUser(u));
    return () => unsub();
  }, []);

  const handleLogin = async (email, password) => {
    setAuthError("");
    setAuthLoading(true);
    try {
      await signInWithEmailAndPassword(auth, email, password);
    } catch (e) {
      setAuthError("E-mail ou senha incorretos.");
    } finally {
      setAuthLoading(false);
    }
  };

  const handleLogout = () => signOut(auth);

  // Real-time listeners — each collection reflects exactly what's in
  // Firestore. Nothing here ever writes; reading never has side effects.
  useEffect(() => {
    if (!user) return;
    const toRow = (d) => ({ id: d.id, ...d.data() });
    const unsubC = onSnapshot(custosCol, snap => {
      setCustos(snap.docs.map(toRow));
      setLoadedFlags(f => ({ ...f, custos: true }));
    }, () => setSaveError(true));
    const unsubR = onSnapshot(receitasCol, snap => {
      setReceitas(snap.docs.map(toRow));
      setLoadedFlags(f => ({ ...f, receitas: true }));
    }, () => setSaveError(true));
    const unsubD = onSnapshot(demandasCol, snap => {
      setDemandas(snap.docs.map(toRow));
      setLoadedFlags(f => ({ ...f, demandas: true }));
    }, () => setSaveError(true));
    // Fixos list: its own listener; a permission error here must not raise the app-wide save error.
    const unsubF = onSnapshot(fixosCol, snap => { const rows = snap.docs.map(toRow); setFixos(rows.filter(x => !x.tipo)); setCompromissos(rows.filter(x => x.tipo)); setFixosErro(false); }, () => setFixosErro(true));
    const unsubRR = onSnapshot(recRecCol, snap => { setRecRec(snap.docs.map(toRow)); setRecRecErro(false); }, () => setRecRecErro(true));
    return () => { unsubC(); unsubR(); unsubD(); unsubF(); unsubRR(); };
  }, [user]);

  // Every write below touches only the single document it concerns —
  // never the whole collection — so one action can never overwrite
  // or erase everything else.
  // Custo pago + tarefa pendente com o mesmo título: pergunta se conclui também (nada muda sem o seu "Concluir").
  // Pagamento dividido: só pergunta quando não resta outro custo do mesmo nome no mês sem pagar.
  const sugerirConcluirTarefa = (cNovo, idIgnorar) => {
    try {
      if (!fase(2) || !cNovo || cNovo.status !== "Pago") return;
      // Chave de comparação: sem maiúsculas, sem acento, sem pontuação, espaços repetidos viram um só.
      const chave = (t) => nomeBaseCusto(t).replace(/[^a-z0-9]+/g, " ").trim();
      const base = chave(cNovo.descricao);
      if (!base) return;
      const restaOutro = data.custos.some(x => x.id !== idIgnorar && x.mes === cNovo.mes && x.status !== "Pago" && chave(x.descricao) === base);
      if (restaOutro) return;
      const t = data.demandas.find(d => d.status !== "Concluída" && chave(d.nome) === base);
      if (!t) return;
      setTimeout(async () => {
        if (await confirmar(`Você pagou "${cNovo.descricao}". Existe a tarefa "${t.nome}" em aberto.\n\nConcluir a tarefa também?`, { titulo: "Concluir a tarefa?", okLabel: "Concluir" })) updateDemandaStatus(t.id, "Concluída");
      }, 350);
    } catch (e) { /* sem sugestão: nada a fazer */ }
  };
  const addCusto = async (c) => {
    try { await addDoc(custosCol, c); setSaveError(false); sugerirConcluirTarefa(c, null); } catch (e) { setSaveError(true); }
  };
  const removeCusto = async (id) => {
    try { await deleteDoc(doc(db, "custos", id)); setSaveError(false); } catch (e) { setSaveError(true); }
  };
  const updateCusto = async (id, c) => {
    try {
      const antes = data.custos.find(x => x.id === id);
      await updateDoc(doc(db, "custos", id), c); setSaveError(false);
      if (c && c.status === "Pago" && !(antes && antes.status === "Pago")) sugerirConcluirTarefa(c, id);
    } catch (e) { setSaveError(true); }
  };
  const avisoFixos = () => alert("Não consegui gravar a lista de fixos. Provavelmente falta liberar a coleção \"recorrentes\" nas regras do Firestore.");
  const avisoRecRec = () => alert("Não consegui gravar a lista de receitas recorrentes. Provavelmente falta liberar a coleção \"recorrentesReceitas\" nas regras do Firestore.");
  const addRecRec = async (x) => { try { await addDoc(recRecCol, x); } catch (e) { avisoRecRec(); } };
  const updateRecRec = async (id, x) => { try { await updateDoc(doc(db, "recorrentesReceitas", id), x); } catch (e) { avisoRecRec(); } };
  const removeRecRec = async (id) => { try { await deleteDoc(doc(db, "recorrentesReceitas", id)); } catch (e) { avisoRecRec(); } };
  const addFixo = async (x) => { try { await addDoc(fixosCol, x); } catch (e) { avisoFixos(); } };
  const updateFixo = async (id, x) => { try { await updateDoc(doc(db, "recorrentes", id), x); } catch (e) { avisoFixos(); } };
  const removeFixo = async (id) => { try { await deleteDoc(doc(db, "recorrentes", id)); } catch (e) { avisoFixos(); } };
  const addReceita = async (r) => {
    try { await addDoc(receitasCol, r); setSaveError(false); } catch (e) { setSaveError(true); }
  };
  const removeReceita = async (id) => {
    try { await deleteDoc(doc(db, "receitas", id)); setSaveError(false); } catch (e) { setSaveError(true); }
  };
  const updateReceita = async (id, r) => {
    try { await updateDoc(doc(db, "receitas", id), r); setSaveError(false); } catch (e) { setSaveError(true); }
  };
  const addDemanda = async (d) => {
    try { await addDoc(demandasCol, d); setSaveError(false); } catch (e) { setSaveError(true); }
  };
  const removeDemanda = async (id) => {
    try { await deleteDoc(doc(db, "demandas", id)); setSaveError(false); } catch (e) { setSaveError(true); }
  };
  // Excluir tarefa com "Desfazer": guarda uma cópia e, se você desfizer, recria a tarefa igual.
  const removerDemandaDesfazer = async (id) => {
    const d = demandas.find(x => x.id === id);
    await removeDemanda(id);
    if (d) { const { id: _id, ...resto } = d; mostrarAviso(`Tarefa "${d.nome}" excluída`, () => addDemanda(resto)); }
  };
  const excluirDemandaAlerta = async (id) => {
    const d = demandas.find(x => x.id === id);
    if (!d) return;
    if (!(await confirmar(`Excluir a tarefa "${d.nome}"?`, { perigo: true, okLabel: "Excluir" }))) return;
    await removerDemandaDesfazer(id);
  };
  const updateDemandaStatus = async (id, status) => {
    // Remember the day a demanda was concluded (only when the person moves it there);
    // moving it back out clears the date.
    const extra = status === "Concluída" ? { concluidaEm: todayISO() } : { concluidaEm: "" };
    try { await updateDoc(doc(db, "demandas", id), { status, ...extra }); setSaveError(false); } catch (e) { setSaveError(true); }
  };
  const updateDemanda = async (id, d) => {
    try { await updateDoc(doc(db, "demandas", id), d); setSaveError(false); } catch (e) { setSaveError(true); }
  };

  // Listas do arquivo (Fixos, Recorrentes, Parcelas, Limites, Metas): confirmação própria. Só troca as listas presentes no arquivo.
  const restaurarListas = async (listas, semBackup) => {
    const nomes = { fixos: "Fixos", recRec: "Receitas Recorrentes", parcelamento: "Parcelas", limite: "Limites", meta: "Metas" };
    const chaves = Object.keys(nomes).filter(k => listas && listas[k]);
    if (chaves.length === 0) return;
    const atual = (k) => k === "fixos" ? fixos : k === "recRec" ? recRec : compromissos.filter(x => x.tipo === k);
    const linhas = chaves.map(k => `${nomes[k]}: atual ${atual(k).length}, arquivo ${listas[k].length}`).join("\n");
    if (!(await confirmar(`Os lançamentos já foram importados.\n\nRestaurar também as listas? As listas abaixo serão substituídas pelas do arquivo:\n\n${linhas}`, { titulo: "Restaurar listas?", okLabel: "Restaurar listas" }))) return;
    try {
      if (semBackup && chaves.some(k => atual(k).length)) exportToExcel(data, "Backup_antes_de_importar", { fixos, recRec, compromissos });
      const ops = [];
      chaves.forEach(k => {
        const colecao = k === "recRec" ? "recorrentesReceitas" : "recorrentes";
        const mantidos = new Set();
        listas[k].forEach(({ id, dados }) => {
          const ref = id ? doc(db, colecao, id) : doc(k === "recRec" ? recRecCol : fixosCol);
          mantidos.add(ref.id);
          ops.push((b) => b.set(ref, dados));
        });
        atual(k).filter(x => !mantidos.has(x.id)).forEach(x => ops.push((b) => b.delete(doc(db, colecao, x.id))));
      });
      for (let i = 0; i < ops.length; i += 400) {
        const batch = writeBatch(db);
        ops.slice(i, i + 400).forEach(op => op(batch));
        await batch.commit();
      }
    } catch (e) {
      alert("Não consegui restaurar todas as listas. Os lançamentos foram importados; confira as listas antes de repetir.");
    }
  };

  const handleImportClick = () => fileInputRef.current?.click();
  const handleFileChange = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = await importFromExcel(file);
      const nArq = parsed.custos.length + parsed.receitas.length + parsed.demandas.length;
      if (nArq === 0) {
        alert("Este arquivo não tem custos, receitas nem demandas no formato do app. Nada foi alterado.");
        return;
      }
      const hasExisting = custos.length || receitas.length || demandas.length;
      if (hasExisting) {
        const menos = parsed.custos.length < custos.length || parsed.receitas.length < receitas.length || parsed.demandas.length < demandas.length;
        const resp = window.prompt(
          `ATENÇÃO: isso vai SUBSTITUIR todos os dados atuais pelos do arquivo.\n\n` +
          `Atual: ${custos.length} custos, ${receitas.length} receitas, ${demandas.length} demandas\n` +
          `Arquivo: ${parsed.custos.length} custos, ${parsed.receitas.length} receitas, ${parsed.demandas.length} demandas\n` +
          (menos ? `\nO arquivo tem MENOS registros do que o atual. Confira se é o arquivo certo.\n` : "") +
          `\nAntes de substituir, um Excel com os dados atuais (Backup_antes_de_importar) será baixado.\n\nPara continuar, digite SUBSTITUIR:`
        );
        if (!resp || resp.trim().toUpperCase() !== "SUBSTITUIR") return;
        // Safety copy of what is there now; if it cannot be produced, nothing is touched.
        exportToExcel(data, "Backup_antes_de_importar", { fixos, recRec, compromissos });
      }
      // New records are written first and the old ones removed afterwards, in small batches
      // (Firestore allows at most 500 operations per batch). If something fails midway, the
      // worst case is duplicates, never lost data.
      const gravar = [
        ...parsed.custos.map(c => { const { id, ...rest } = c; return (b) => b.set(doc(custosCol), rest); }),
        ...parsed.receitas.map(r => { const { id, ...rest } = r; return (b) => b.set(doc(receitasCol), rest); }),
        ...parsed.demandas.map(d => { const { id, ...rest } = d; return (b) => b.set(doc(demandasCol), rest); }),
      ];
      const apagar = [
        ...custos.map(c => (b) => b.delete(doc(db, "custos", c.id))),
        ...receitas.map(r => (b) => b.delete(doc(db, "receitas", r.id))),
        ...demandas.map(d => (b) => b.delete(doc(db, "demandas", d.id))),
      ];
      const emLotes = async (ops) => {
        for (let i = 0; i < ops.length; i += 400) {
          const batch = writeBatch(db);
          ops.slice(i, i + 400).forEach(op => op(batch));
          await batch.commit();
        }
      };
      let gravou = false;
      try {
        await emLotes(gravar);
        gravou = true;
        await emLotes(apagar);
      } catch (err2) {
        alert(gravou
          ? "Os dados novos foram gravados, mas não foi possível remover todos os antigos. Pode haver registros duplicados: confira antes de repetir. O backup foi baixado."
          : "A importação foi interrompida. Os dados antigos continuam intactos; alguns registros novos podem ter sido adicionados, então confira antes de repetir.");
        return;
      }
      setSaveError(false);
      await restaurarListas(parsed.listas, !hasExisting);
    } catch (err) {
      alert("Não foi possível importar este arquivo. Confirme se é um Excel exportado por este app.");
    } finally {
      e.target.value = "";
    }
  };

  if (user === undefined) {
    return (
      <div style={{ minHeight: "100vh", background: C.page }} />
    );
  }
  if (!user) {
    return (
      <LoginScreen onLogin={handleLogin} error={authError} loading={authLoading} />
    );
  }

  if (loading) {
    return (
      <div style={{
        minHeight: "100vh", display: "flex", alignItems: "center", justifyContent: "center",
        background: C.page, fontFamily: "'Inter', sans-serif", color: C.muted
      }}>
        Carregando…
      </div>
    );
  }

  // Personal single-user app: the e-mail prefix ("robertoauad") read badly as a
  // greeting, so the name is set directly.
  const greeting = "Roberto";
  const hojeLabel = `${new Date().getDate()} de ${MESES[new Date().getMonth()].toLowerCase()}`;
  const horaAgora = new Date().getHours();
  const diaSemana = ["domingo","segunda-feira","terça-feira","quarta-feira","quinta-feira","sexta-feira","sábado"][new Date().getDay()];
  const diaSemanaCap = diaSemana.charAt(0).toUpperCase() + diaSemana.slice(1);
  const saudacao = horaAgora < 5 ? "Boa noite" : horaAgora < 12 ? "Bom dia" : horaAgora < 18 ? "Boa tarde" : "Boa noite";

  // Conteúdo do topo (saudação, título, tema e menu): no Início ele vira a parte de cima do cartão de Saldo.
  // Botões de tema e menu (iguais no herói escuro e na barra fina das outras abas).
  const botoesApp = (claro) => {
    const corBorda = claro ? C.border : "rgba(255,255,255,0.18)";
    const corFundo = claro ? C.card : "rgba(255,255,255,0.08)";
    const corIcone = claro ? C.inkSoft : "#D5DBF5";
    return (
          <div style={{ position: "relative", display: "flex", alignItems: "center", gap: 8, flexShrink: 0 }}>
            {claro && (
              <button className="tap" onClick={() => setCentralAberta({ hidden: false })} aria-label={nAtrasadosApp > 0 ? `Central de avisos: ${nAtrasadosApp} precisam de atenção` : (agenda.hoje.length + agenda.amanha.length > 0 ? "Central de avisos: há tarefa agendada para hoje ou amanhã" : (fechamentoAviso && new Date().getDate() <= 5 ? "Central de avisos: o mês fechou, veja o resumo" : "Central de avisos: tudo em dia"))}
                style={{ position: "relative", width: 38, height: 38, borderRadius: 12, border: `1px solid ${corBorda}`, background: corFundo, color: nAtrasadosApp > 0 ? C.coral : corIcone, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>
                <Bell size={16} />
                {nAtrasadosApp === 0 && (agenda.hoje.length + agenda.amanha.length > 0) && <span className={agendaPendHoje ? "ptBlink" : undefined} style={{ position: "absolute", top: -3, right: -3, width: 10, height: 10, borderRadius: 5, background: C.amber, boxShadow: `0 0 0 2px ${C.page}` }} />}
                {nAtrasadosApp === 0 && agenda.hoje.length + agenda.amanha.length === 0 && fechamentoAviso && new Date().getDate() <= 5 && <span style={{ position: "absolute", top: -3, right: -3, width: 10, height: 10, borderRadius: 5, background: C.lavender, boxShadow: `0 0 0 2px ${C.page}` }} />}
                {nAtrasadosApp > 0 && <span className={agendaPendHoje ? "ptBlink" : undefined} style={{ position: "absolute", top: -5, right: -5, minWidth: 17, height: 17, borderRadius: 9, background: C.coral, color: "#fff", fontSize: 10, fontWeight: 800, display: "flex", alignItems: "center", justifyContent: "center", padding: "0 4px", boxSizing: "border-box" }}>{nAtrasadosApp > 99 ? "99+" : nAtrasadosApp}</span>}
              </button>
            )}
            {fase(4) && <button className="tap" onClick={() => setBuscaAberta(true)} aria-label="Buscar"
              style={{ width: 38, height: 38, borderRadius: 12, border: `1px solid ${corBorda}`, background: corFundo, color: corIcone, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>
              <IcoLupa size={16} color={corIcone} />
            </button>}
            <button className="tap" onClick={() => window.dispatchEvent(new Event("pt-lancamento-rapido"))} aria-label="Lançamento rápido"
              style={{ height: 38, borderRadius: 12, border: `1px solid ${claro ? C.emerald : "rgba(0,224,168,0.45)"}`, background: claro ? C.emeraldSoft : "rgba(0,224,168,0.12)", color: claro ? C.emerald : "#4FE8BE", cursor: "pointer", display: "flex", alignItems: "center", gap: 6, padding: "0 13px", fontSize: 12.5, fontWeight: 700, fontFamily: "inherit" }}>
              <Plus size={16} strokeWidth={2} /> <span className="rapido-txt">Rápido</span>
            </button>
            <button className="tap" onClick={() => setMenuOpen(o => !o)} aria-label="Menu"
              style={{ width: 38, height: 38, borderRadius: 12, border: `1px solid ${corBorda}`, background: corFundo, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>
              <span style={{ display: "flex", flexDirection: "column", gap: 3 }}>
                <span style={{ width: 4, height: 4, borderRadius: 2, background: corIcone }} />
                <span style={{ width: 4, height: 4, borderRadius: 2, background: corIcone }} />
                <span style={{ width: 4, height: 4, borderRadius: 2, background: corIcone }} />
              </span>
            </button>
            {menuOpen && (
              <>
                <div onClick={() => setMenuOpen(false)} style={{ position: "fixed", inset: 0, zIndex: 45 }} />
                <div style={{
                  position: "absolute", right: 0, top: 46, background: C.card, borderRadius: 14,
                  boxShadow: shadowMd, padding: 6, zIndex: 46, width: 210, animation: "fadeIn .15s ease-out"
                }}>
                  <input ref={fileInputRef} type="file" accept=".xlsx,.xls" onChange={handleFileChange} style={{ display: "none" }} />
                  <button onClick={() => { setMenuOpen(false); handleImportClick(); }} style={menuItemStyle}>
                    <Download size={16} style={{ transform: "rotate(180deg)" }} /> Importar Excel
                  </button>
                  <button onClick={() => { setMenuOpen(false); exportToExcel(data, undefined, { fixos, recRec, compromissos }); }} style={menuItemStyle}>
                    <Download size={16} /> Exportar Excel
                  </button>
                  <div style={{ height: 1, background: C.border, margin: "4px 6px" }} />
                  {[["escuro", "Tema escuro", Moon], ["claro", "Tema claro", Sun], ["auto", "Tema automático", Sun]].map(([v, rot, Ic]) => (
                    <button key={v} onClick={() => { setMenuOpen(false); escolherTema(v); }} style={menuItemStyle}>
                      <Ic size={16} /> {rot}
                      {temaPref === v && <Check size={16} color={C.emerald} style={{ marginLeft: "auto" }} />}
                    </button>
                  ))}
                  <div style={{ height: 1, background: C.border, margin: "4px 6px" }} />
                  <button onClick={() => { setMenuOpen(false); handleLogout(); }} style={{ ...menuItemStyle, color: C.coral }}>
                    <X size={16} /> Sair
                  </button>
                </div>
              </>
            )}
          </div>
    );
  };

  const topoApp = (
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10 }}>
          <div style={{ minWidth: 0 }}>
            <div style={{ fontSize: 12.5, color: "#B8C2E8", fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.6 }}>
              <span style={{ display: "inline-block", whiteSpace: "nowrap" }}>{saudacao}, {greeting}</span>{" "}<span style={{ display: "inline-block", whiteSpace: "nowrap" }}>· {hojeLabel}</span>
            </div>
            <div style={{ fontFamily: "'Fraunces', serif", fontWeight: 700, fontSize: "clamp(25px, 7.6vw, 38px)", letterSpacing: -1, color: "#F3F5FA", lineHeight: 1, marginTop: 6, whiteSpace: "nowrap" }}>
              Pauta Tutti
            </div>
          </div>
          {botoesApp(false)}
        </div>
  );

  return (
    <div key={temaAtual} style={{ minHeight: "100vh", background: C.page, fontFamily: "'Inter', sans-serif", paddingBottom: 150 }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Fraunces:wght@400;500;600;700&family=Inter:wght@400;500;600;700;800&family=IBM+Plex+Mono:wght@500;600;700&display=swap');
        * { box-sizing: border-box; }
        [style*="Fraunces"] { font-variant-numeric: lining-nums; }
        body { margin: 0; background: ${C.page}; }
        :root { color-scheme: ${temaAtual === "claro" ? "light" : "dark"}; }
        body.modal-aberto .fab-rapido { opacity: 0 !important; pointer-events: none !important; }
        @keyframes slideUp { from { transform: translateY(24px); opacity: 0 } to { transform: translateY(0); opacity: 1 } }
        @keyframes fadeIn { from { opacity: 0 } to { opacity: 1 } }
        ::-webkit-scrollbar { width: 8px; height: 8px; }
        ::-webkit-scrollbar-thumb { background: ${C.border}; border-radius: 4px; }
        @media (min-width: 761px) { .heroEsq { max-width: calc(100% - clamp(214px, 33%, 300px) - 16px); } }
        .heroLateral { position: absolute; right: 22px; top: 68px; bottom: 20px; width: clamp(214px, 33%, 300px); display: flex; flex-direction: column; }
        .heroLateral > * { flex: 1; }
        @media (max-width: 760px) { .heroLateral { position: relative; right: auto; top: auto; bottom: auto; width: auto; margin-top: 14px; display: block; } }
        ${temaAtual === "claro" ? `[style^="color: rgb(0, 166, 126)"], [style*="; color: rgb(0, 166, 126)"] { color: #007257 !important; }` : ""}
        button:focus-visible, select:focus-visible, input:focus-visible { outline: 2px solid ${C.emerald}; outline-offset: 1px; }
        .tap { transition: transform .15s cubic-bezier(.34,1.56,.64,1), box-shadow .15s ease, filter .15s ease; }
        @media (hover: hover) and (pointer: fine) {
          .tap:hover { filter: brightness(1.08); transform: translateY(-1px); }
        }
        .tap:active { transform: scale(0.96); }
        @keyframes ptPulse { 0% { transform: scale(1); } 30% { transform: scale(1.14); } 60% { transform: scale(1); } 80% { transform: scale(1.08); } 100% { transform: scale(1); } }
        @keyframes ptBlink { 0%, 100% { opacity: 1; } 50% { opacity: 0.4; } }
        .ptBlink { animation: ptBlink 1.6s ease-in-out infinite; }
        @media (prefers-reduced-motion: reduce) { .ptBlink { animation: none !important; } }
        @keyframes fadeInUp { from { opacity: 0; transform: translateY(10px); } to { opacity: 1; transform: translateY(0); } }
        .in { animation: fadeInUp .4s cubic-bezier(.22,1,.36,1) backwards; }
        @media (max-width: 440px) { .rapido-txt { display: none; } }
        .pdBtns { display: contents; }
        .hdCurto { display: none; }
        @media (max-width: 520px) {
          .pdRow { flex-wrap: wrap; row-gap: 8px; }
          .pdBtns { display: flex; gap: 8px; flex-basis: 100%; padding-left: 58px; }
          .kpiVal { font-size: 12.5px !important; letter-spacing: -0.6px !important; }
          .recEspVal { font-size: 8.5px !important; letter-spacing: -0.3px !important; }
        }
        @media (max-width: 560px) {
          .projVal { text-align: left !important; }
          .projRot { width: 54px !important; font-size: 10.5px !important; }
          .projNum { min-width: 0 !important; font-size: 11px !important; }
          .tilesAn > :last-child:nth-child(odd) { grid-column: 1 / -1; }
          #pt-analises { flex-wrap: nowrap !important; overflow-x: auto; scrollbar-width: none; -webkit-overflow-scrolling: touch; }
          #pt-analises::-webkit-scrollbar { display: none; }
          #pt-analises > * { flex-shrink: 0; white-space: nowrap; }
        }
        @media (max-width: 460px) { .hdFull { display: none; } .hdCurto { display: inline; } }
        .gridMeses { display: grid; gap: 12px; grid-template-columns: repeat(2, 1fr); }
        @media (min-width: 680px) { .gridMeses { grid-template-columns: repeat(4, 1fr); } }
        .grid2 { display: grid; grid-template-columns: 1fr; gap: 20px; }
        @media (min-width: 680px) { .grid2 { grid-template-columns: 1fr 1fr; } .grid2 > * { margin-bottom: 0 !important; } }
        @media (min-width: 680px) and (max-width: 1099px) { .grid2.igual { grid-auto-rows: 1fr; } }
        @media (min-width: 680px) { .cardAn { min-height: 380px; } }
        @media (min-width: 1100px) { .grid2 { grid-template-columns: 1fr 1fr 1fr; } }
        /* Sem buracos em tela larga: 2 ou 4 cartões ocupam a largura toda em 2 colunas; 1 cartão ocupa a linha. */
        @media (min-width: 1100px) { .listaCols{display:grid !important;grid-template-columns:1fr 1fr;gap:10px 14px;align-items:start} }
        @media (min-width: 1100px) { .grid2:has(> :nth-child(2):last-child), .grid2:has(> :nth-child(4):last-child) { grid-template-columns: 1fr 1fr; } .grid2:has(> :only-child) { grid-template-columns: 1fr; } }
        input[type="date"]::-webkit-date-and-time-value, input[type="month"]::-webkit-date-and-time-value { text-align: left; }
        .grid2c { display: grid; grid-template-columns: 1fr; gap: 20px; }
        @media (min-width: 680px) { .grid2c { grid-template-columns: 1fr 1fr; } .grid2c > * { margin-bottom: 0 !important; } }
        @media (min-width: 760px) { .kanban { grid-template-columns: var(--kcols, 1fr 1fr 1fr) !important; } }
      `}</style>

      {tab !== "dashboard" && (
      <div style={{ padding: "14px 20px 0" }}>
        <header style={{ position: "relative", maxWidth: 1080, margin: "0 auto", display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, padding: "13px 14px 13px 18px", borderRadius: 20, background: C.card, border: `1px solid ${C.border}`, boxShadow: shadowSm }}>
          <div aria-hidden="true" style={{ position: "absolute", inset: 0, overflow: "hidden", borderRadius: "inherit", pointerEvents: "none" }}>
            <svg width="100%" height="100%" style={{ position: "absolute", inset: 0 }}>
              {[0, 1, 2, 3, 4].map(i => <line key={i} x1="0" x2="100%" y1={`${22 + i * 14}%`} y2={`${22 + i * 14}%`} stroke={C.lavender} strokeOpacity="0.14" strokeWidth="1" />)}
              {[["46%", 3, 0], ["53%", 2, 1], ["60%", 4, 0], ["67%", 1, 1]].map(([x, linha, inv], k) => (
                <g key={k} fill={C.emerald} fillOpacity="0.22" stroke={C.emerald} strokeOpacity="0.22">
                  <ellipse cx={x} cy={`${22 + linha * 14}%`} rx="4.5" ry="3.3" />
                </g>
              ))}
            </svg>
            <div style={{ position: "absolute", top: -50, right: -40, width: 150, height: 150, borderRadius: "50%", background: `radial-gradient(circle, ${C.emeraldGlow} 0%, transparent 70%)`, opacity: 0.6 }} />
          </div>
          <div style={{ position: "relative", display: "flex", flexDirection: "column", gap: 3, minWidth: 0 }}>
            <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
              <span style={{ width: 10, height: 10, borderRadius: 5, background: "linear-gradient(135deg, #00E0A8, #9AA5D1)", flexShrink: 0 }} />
              <span style={{ fontSize: 15, fontWeight: 800, letterSpacing: 1.3, whiteSpace: "nowrap", flexShrink: 0, textTransform: "uppercase", background: `linear-gradient(90deg, ${C.emerald}, ${C.lavender})`, WebkitBackgroundClip: "text", backgroundClip: "text", color: "transparent", WebkitTextFillColor: "transparent" }}>Pauta Tutti</span>
            </div>
            <span style={{ paddingLeft: 20, fontSize: 12, color: C.muted, fontWeight: 600, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}><span className="hdFull">{diaSemanaCap} · {hojeLabel}</span><span className="hdCurto">{diaSemanaCap.slice(0, 3)} · {hojeLabel.replace(/ de (\S{3})\S*/, " de $1")}</span></span>
          </div>
          <div style={{ position: "relative" }}>{botoesApp(true)}</div>
        </header>
      </div>
      )}

      {fechAberto && <FechamentoMesModal custos={data.custos} receitas={receitasRenda} mes={mesFechado} hidden={false} {...destaquesMes(data.custos, mesFechado)} onClose={() => setFechAberto(false)} />}
      {fase(4) && buscaAberta && <BuscaGlobalModal custos={data.custos} receitas={receitasRenda} demandas={data.demandas} fixos={fixos} compromissos={compromissos} hidden={valoresOcultos} onPick={(t, id, extra) => { setBuscaAberta(false); goToItem(t, id, extra); }} onClose={() => setBuscaAberta(false)} />}
      {centralAberta && (
        <CentralAvisosModal central={central} limites={limitesAlerta} fechamento={fechamentoAviso} onVerFechamento={() => { marcarFechVisto(); setCentralAberta(null); setFechAberto(true); }} onDispensarFechamento={marcarFechVisto} sugestoes={sugestoes} hidden={centralAberta.hidden} onClose={() => setCentralAberta(null)}
          onNavigate={goToItem} onConcluirDemanda={(id) => updateDemandaStatus(id, "Concluída")} onExcluirDemanda={excluirDemandaAlerta} />
      )}
      <AvisoDesfazer />

      <main style={{ maxWidth: 1080, margin: "0 auto", padding: "20px 20px 0" }}>
        {tab === "dashboard" && <DashboardTab key={diaHoje} jumpTarget={jumpTarget && jumpTarget.tab === "dashboard" ? jumpTarget : null} onConsumeJump={() => setJumpTarget(null)} compromissos={compromissos} onAddComp={addFixo} onUpdateComp={updateFixo} onRemoveComp={removeFixo} custos={data.custos} receitas={receitasRenda} depositos={depositosRec} demandas={data.demandas} onNavigate={goToItem} onConcluirDemanda={(id) => updateDemandaStatus(id, "Concluída")} onExcluirDemanda={excluirDemandaAlerta} dispVer={dispVer} inicioContagem={inicioContagem} fixos={fixos} recRec={recRec} topo={topoApp} onAbrirCentral={(h) => setCentralAberta({ hidden: !!h })} central={central} agenda={agenda} />}
        {tab === "custos" && <CustosTab key={diaHoje} fixos={fixos} fixosErro={fixosErro} onAddFixo={addFixo} onUpdateFixo={updateFixo} onRemoveFixo={removeFixo} custos={data.custos} onAdd={addCusto} onRemove={removeCusto} onUpdate={updateCusto} jumpTarget={jumpTarget && jumpTarget.tab === "custos" ? jumpTarget : null} onConsumeJump={() => setJumpTarget(null)} />}
        {tab === "receitas" && <ReceitasTab key={diaHoje} recRec={recRec} recErro={recRecErro} onAddRec={addRecRec} onUpdateRec={updateRecRec} onRemoveRec={removeRecRec} receitas={data.receitas} onAdd={addReceita} onRemove={removeReceita} onUpdate={updateReceita} inicioContagem={inicioContagem} jumpTarget={jumpTarget && jumpTarget.tab === "receitas" ? jumpTarget : null} onConsumeJump={() => setJumpTarget(null)} />}
        {tab === "resumo" && <ResumoTab key={diaHoje} custos={data.custos} fixos={fixos} receitas={receitasRenda} inicioContagem={inicioContagem} onChangeInicio={mudarInicioContagem} />}
        {fase(4) && tab === "calendario" && <CalendarioTab key={diaHoje} fixos={fixos} custos={data.custos} receitas={receitasRenda} demandas={data.demandas} jumpTarget={jumpTarget && jumpTarget.tab === "calendario" ? jumpTarget : null} onConsumeJump={() => setJumpTarget(null)} />}
        {tab === "demandas" && <DemandasTab key={diaHoje} demandas={data.demandas} onAdd={addDemanda} onRemove={removerDemandaDesfazer} onUpdate={updateDemanda} onStatusChange={updateDemandaStatus} jumpTarget={jumpTarget && jumpTarget.tab === "demandas" ? jumpTarget : null} onConsumeJump={() => setJumpTarget(null)} />}
      </main>

      <BottomNav tab={tab} setTab={setTab} />
      <ConfirmHost />
      <QuickAddFab custos={data.custos} onAddCusto={addCusto} onAddReceita={addReceita} onAddDemanda={addDemanda} demandas={data.demandas} onResolveDemanda={(id) => updateDemandaStatus(id, "Concluída")} ocultarBotao={true} />

      {saveError && (
        <div style={{
          position: "fixed", bottom: 84, left: "50%", transform: "translateX(-50%)",
          background: C.coral, color: "#fff", padding: "8px 16px", borderRadius: 10,
          fontSize: 13, display: "flex", alignItems: "center", gap: 6, boxShadow: shadowMd, zIndex: 41
        }}>
          <AlertCircle size={16} /> Não foi possível salvar. Tente novamente.
        </div>
      )}
    </div>
  );
}

const menuItemStyle = {
  display: "flex", alignItems: "center", gap: 9, width: "100%", textAlign: "left",
  border: "none", background: "transparent", cursor: "pointer", borderRadius: 9,
  padding: "10px 10px", fontSize: 13.5, fontWeight: 600, color: C.ink
};

/* ------------------------------------------------------------------ */
/*  Dashboard                                                          */
/* ------------------------------------------------------------------ */

const MESES_ABR = MESES.map(m => m.slice(0, 3));

// Straight (not angled) axis label that wraps onto up to 3 short lines, so long
// names like "ALUGUEL VIA IPIRANGA" stay readable and distinguishable.
function WrapTick({ x, y, payload, fmt, max = 11 }) {
  const texto = fmt ? fmt(String(payload.value)) : String(payload.value);
  const linhas = [];
  let atual = "";
  texto.split(/\s+/).filter(Boolean).forEach(w => {
    if (atual && (atual + " " + w).length > max) { linhas.push(atual); atual = w; }
    else atual = atual ? atual + " " + w : w;
  });
  if (atual) linhas.push(atual);
  const vis = linhas.slice(0, 3);
  if (linhas.length > 3) vis[2] = vis[2].slice(0, max - 1) + "…";
  return (
    <text x={x} y={y + 10} textAnchor="middle" fontSize={9.5} fill={C.faint}>
      {vis.map((l, i) => <tspan key={i} x={x} dy={i === 0 ? 0 : 11}>{l}</tspan>)}
    </text>
  );
}

// Seletor de mês discreto: folha pequena com os 12 meses, setas de ano e "Hoje".
function SeletorMes({ mes, onPick, onClose }) {
  const [ano, setAno] = useState(parseInt(mes.split("-")[0], 10));
  const hoje = currentMonth();
  const pick = (m) => { onPick(m); onClose(); };
  return (
    <div onClick={onClose} style={{ position: "fixed", inset: 0, zIndex: 550, background: "#0A0E1Cb0", display: "flex", alignItems: "center", justifyContent: "center", padding: 20 }}>
      <div onClick={e => e.stopPropagation()} style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 20, width: "100%", maxWidth: 340, padding: "16px 16px 14px", boxShadow: "0 20px 50px #0008", animation: "slideUp .2s ease-out" }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12 }}>
          <button type="button" onClick={() => setAno(a => a - 1)} style={monthNavBtnStyle} aria-label="Ano anterior">‹</button>
          <span style={{ fontFamily: "'Fraunces', serif", fontSize: 18, fontWeight: 600, color: C.ink }}>{ano}</span>
          <button type="button" onClick={() => setAno(a => a + 1)} style={monthNavBtnStyle} aria-label="Próximo ano">›</button>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(4, 1fr)", gap: 8 }}>
          {MESES_ABR.map((nome, i) => {
            const key = `${ano}-${String(i + 1).padStart(2, "0")}`;
            const sel = key === mes;
            return (
              <button key={key} type="button" onClick={() => pick(key)} style={{
                position: "relative", height: 42, borderRadius: 12, cursor: "pointer", fontSize: 13.5, fontWeight: sel ? 800 : 600,
                border: `1px solid ${sel ? C.emerald : C.border}`, background: sel ? C.emeraldSoft : "transparent", color: sel ? C.emerald : C.ink
              }}>
                {nome}
                {key === hoje && <span style={{ position: "absolute", bottom: 5, left: "50%", marginLeft: -2, width: 4, height: 4, borderRadius: 2, background: C.emerald }} />}
              </button>
            );
          })}
        </div>
        <button type="button" onClick={() => pick(hoje)} style={{ width: "100%", marginTop: 12, height: 40, borderRadius: 12, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, fontSize: 13.5, fontWeight: 700, cursor: "pointer" }}>Hoje</button>
      </div>
    </div>
  );
}

function BalanceHero({ pix, saldo, trendAtual, trendAnterior, mesLabel, hidden, onToggle, saldosPorMes, porFonte, expanded, onToggleExpanded, inicioIdx = 0, mesIdxVisto = new Date().getMonth(), ehMesCorrente = true, onPickMes, onAbrirSeletor, semLancamentos = false, mesAnteriorLabel = "", onVerAnterior, contasLinha = [], topo = null, situacao = [], curva = null, atencao = null, agenda = null }) {
  // Scale only by the months that count (from "contar a partir de" on), so older
  // months with incomplete history can't flatten the ones that matter.
  const maxAbs = Math.max(1, ...saldosPorMes.filter((_, i) => i >= inicioIdx).map(s => Math.abs(s)));
  // Trend compares "recebido - pago até o mesmo dia do mês" on both sides (not
  // the full previous month — see the trend calc in DashboardTab for why) and,
  // within that, % only makes intuitive sense against a positive base: "466%"
  // over a negative previous saldo reads as nonsense, so that case falls back
  // to a plain R$ difference instead.
  const saldoDiffBruto = trendAnterior !== null ? trendAtual - trendAnterior : null;
  const saldoDiff = saldoDiffBruto !== null && Math.abs(saldoDiffBruto) < 0.005 ? null : saldoDiffBruto; // sem diferença, sem rótulo
  const trendPct = (trendAnterior !== null && trendAnterior > 0) ? (saldoDiff / trendAnterior) * 100 : null;
  const estiloLinkAtencao = { border: "none", background: "transparent", padding: 0, fontSize: 12.5, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.6, display: "inline-flex", alignItems: "center", gap: 7, fontFamily: "inherit" };
  const linkAtencao = !atencao ? null : atencao.n > 0 ? (
    <button type="button" className="tap" onClick={atencao.onOpen} style={{ ...estiloLinkAtencao, cursor: "pointer", color: "#FF8A76", animation: atencao.pulsar ? "ptPulse 1.2s ease-out 1" : "none" }}>
      <span style={{ minWidth: 22, height: 22, borderRadius: 11, background: "#FF5A68", color: "#fff", fontSize: 12, display: "inline-flex", alignItems: "center", justifyContent: "center", padding: "0 6px", letterSpacing: 0 }}>{atencao.n}</span>
      {atencao.n === 1 ? "precisa" : "precisam"} de atenção ›
    </button>
  ) : (
    atencao.parados > 0 ? (
      <button type="button" className="tap" onClick={atencao.onOpen} style={{ ...estiloLinkAtencao, cursor: "pointer", color: "#4FE8BE" }}>
        Contas em dia ✓ <span style={{ color: "#B8C2E8", fontWeight: 600, textTransform: "none", letterSpacing: 0 }}>· {atencao.parados} {atencao.parados === 1 ? "tarefa atrasada" : "tarefas atrasadas"} ›</span>
      </button>
    ) : <span style={{ ...estiloLinkAtencao, color: "#4FE8BE" }}>Contas em dia ✓</span>
  );
  // Aviso de tarefa agendada: HOJE (âmbar, piscando até passar da hora), HOJE já passou (coral) ou AMANHÃ (lavanda).
  const linhaAgenda = (() => {
    if (!agenda || (agenda.hoje.length === 0 && agenda.amanha.length === 0)) return null;
    const base = { border: "none", background: "transparent", padding: 0, fontFamily: "inherit", fontSize: 12.5, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.6, maxWidth: "100%", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", cursor: atencao ? "pointer" : "default", textAlign: "right" };
    const pend = agenda.hoje.filter(t => !t.passou);
    const passou = agenda.hoje.filter(t => t.passou);
    let cor, texto, pisca = false;
    if (pend.length > 0) {
      const t = pend[0];
      cor = "#FFC53D"; pisca = true;
      texto = `Hoje · ${tituloBonito(t.nome)}${t.hora ? " · " + t.hora : ""}${pend.length > 1 ? ` +${pend.length - 1}` : ""}`;
    } else if (passou.length > 0) {
      const t = passou[0];
      cor = "#FF8A76";
      texto = `Hoje · ${tituloBonito(t.nome)} · passou das ${t.hora}`;
    } else {
      const a = agenda.amanha;
      cor = "#B8A8FF";
      texto = a.length === 1 ? `Amanhã · ${tituloBonito(a[0].nome)}${a[0].hora ? " · " + a[0].hora : ""}` : `Amanhã · ${a.length} tarefas`;
    }
    return (
      <button type="button" className={pisca ? "tap ptBlink" : "tap"} onClick={atencao ? atencao.onOpen : undefined} style={{ ...base, color: cor, animation: pisca ? undefined : "ptPulse 1.2s ease-out 1" }}>{texto}</button>
    );
  })();
  const blocoAtencao = (linkAtencao || linhaAgenda) ? (
    <span style={{ display: "inline-flex", alignItems: "center", justifyContent: "flex-end", flexWrap: "wrap", gap: "6px 14px", minWidth: 0, maxWidth: "100%" }}>{linhaAgenda}{linkAtencao}</span>
  ) : null;
  return (
    <div className="in" style={{
      background: `linear-gradient(150deg, #0B0F1F 0%, #101632 55%, #0F3D33 100%)`,
      borderRadius: 28, padding: topo ? "24px 24px 26px" : "32px 26px", marginBottom: 24,
      boxShadow: "0 20px 48px rgba(11,15,31,0.35), 0 6px 16px rgba(11,15,31,0.2)",
      position: "relative",
      ...(topo ? { border: "5px solid transparent", background: "linear-gradient(150deg, #0B0F1F 0%, #101632 55%, #0F3D33 100%) padding-box, linear-gradient(135deg, #00E0A8, #9AA5D1) border-box" } : {})
    }}>
      <div style={{ position: "absolute", inset: 0, overflow: "hidden", borderRadius: "inherit", pointerEvents: "none" }}>
        <div style={{
          position: "absolute", top: -70, right: -60, width: 220, height: 220, borderRadius: "50%",
          background: `radial-gradient(circle, ${C.emeraldGlow} 0%, transparent 70%)`
        }} />
      </div>
      {topo && <div style={{ position: "relative", zIndex: 3, marginBottom: 22, paddingBottom: 20, borderBottom: "1px solid rgba(255,255,255,0.12)" }}>{topo}</div>}
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", position: "relative" }}>
        <div className="tap" onClick={onToggleExpanded} style={{ cursor: "pointer", flex: 1, minWidth: 0 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 8, flexWrap: "wrap" }}>
            <span style={{ fontSize: 12.5, color: C.lavender, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.6 }}>Saldo de {mesLabel}</span>
            {saldoDiff !== null && (
              <span style={{ display: "flex", alignItems: "center", gap: 3, fontSize: 10.5, fontWeight: 700, color: saldoDiff >= 0 ? "#4FE8BE" : "#FF8A76" }}>
                {saldoDiff >= 0 ? <TrendingUp size={11} /> : <TrendingDown size={11} />}
                {hidden ? "•••" : fmtBRL(Math.abs(saldoDiff))} {saldoDiff >= 0 ? "acima" : "abaixo"} do mês ant.{ehMesCorrente ? " até hoje" : ""}
              </span>
            )}
          </div>
          <div style={{
            fontFamily: "'Fraunces', serif", fontWeight: 700, fontSize: 48, letterSpacing: -1.2,
            color: saldo < 0 ? "#FF8A76" : "#4FE8BE", fontVariantNumeric: "tabular-nums", lineHeight: 1.02
          }}>
            {hidden ? "R$ •••••" : fmtBRL(saldo)}
          </div>
          {!hidden && contasLinha.length > 1 && (
            <div style={{ display: "flex", flexWrap: "wrap", gap: 6, marginTop: 12 }}>
              {contasLinha.map(c => (
                <span key={c.fonte} style={{ fontSize: 11.5, fontWeight: 600, fontVariantNumeric: "tabular-nums", borderRadius: 999, padding: "4px 10px", background: "rgba(255,255,255,0.07)", border: "1px solid rgba(255,255,255,0.1)", color: "#B8BFDB" }}>
                  {c.fonte === "Conta Salário" ? "CS" : c.fonte === "Conta Corrente" ? "CC" : c.fonte}{" "}
                  {(() => { const mov = c.saldo - (c.sobra || 0); return <strong style={{ color: mov < 0 ? "#FF8A76" : "#4FE8BE" }}>{mov < 0 ? "−" : "+"}{fmtBRL(Math.abs(mov)).replace("R$", "").trim()}</strong>; })()}
                  {c.sobra > 0 && <span style={{ fontWeight: 500, color: "#8B93B5" }}> · sobra {fmtBRL(c.sobra).replace("R$", "").trim()}<span className="hdFull"> de antes</span></span>}
                </span>
              ))}
            </div>
          )}
          {!hidden && situacao.length > 0 && (
            <div style={{ display: "flex", flexWrap: "wrap", gap: "4px 14px", marginTop: 12, fontSize: 12, fontWeight: 600, fontVariantNumeric: "tabular-nums" }}>
              {situacao.map((x, i) => x.onClick
                ? <button key={i} type="button" className="tap" onClick={x.onClick} style={{ border: "none", background: "transparent", padding: 0, font: "inherit", color: x.cor, cursor: "pointer" }}>{x.t}</button>
                : <span key={i} style={{ color: x.cor }}>{x.t}</span>)}
            </div>
          )}
        </div>
        <div style={{ display: "flex", flexDirection: "column", alignItems: "flex-end", gap: 8, flexShrink: 0 }}>
        <div style={{ display: "flex", gap: 8 }}>
          <button className="tap" onClick={onToggleExpanded} aria-label="Ver saldo por fonte" style={{
            width: 38, height: 38, borderRadius: 12, border: "1px solid rgba(255,255,255,0.12)", background: "rgba(255,255,255,0.06)",
            color: C.lavender, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center",
          }}>
            <ChevronDown size={17} style={{ transform: expanded ? "rotate(180deg)" : "none", transition: "transform .2s ease" }} />
          </button>
          <button className="tap" onClick={onToggle} style={{
            width: 38, height: 38, borderRadius: 12, border: "1px solid rgba(255,255,255,0.12)", background: "rgba(255,255,255,0.06)",
            color: C.lavender, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center"
          }}>
            {hidden ? <EyeOff size={16} /> : <Eye size={16} />}
          </button>
        </div>
        </div>
      </div>
      <div style={{ position: "relative", marginTop: 22 }}>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center" }}>
          {MESES_ABR.map((m, i) => {
            if (i < inicioIdx || i > Math.max(mesIdxVisto, new Date().getMonth())) return null;
            const sel = i === mesIdxVisto;
            return (
              <button key={i} type="button" className="tap" onClick={() => onPickMes && onPickMes(i)} title={MESES[i]}
                style={{ border: `1px solid ${sel ? "#4FE8BE" : "rgba(255,255,255,0.14)"}`, background: sel ? "rgba(79,232,190,0.16)" : "rgba(255,255,255,0.05)", color: sel ? "#4FE8BE" : "#B8BFDB", borderRadius: 999, padding: "6px 13px", fontSize: 12, fontWeight: 700, cursor: "pointer" }}>{m}</button>
            );
          })}
          <button type="button" className="tap" onClick={onAbrirSeletor} aria-label="Escolher outro mês"
            style={{ border: `1px solid ${ehMesCorrente ? "rgba(255,255,255,0.14)" : "rgba(255,255,255,0.14)"}`, background: "transparent", color: "#8B93B5", borderRadius: 999, padding: "6px 12px", fontSize: 12, fontWeight: 700, cursor: "pointer" }}>Outro mês</button>
        </div>
        {curva && curva.rows.length > 1 && (
          <>
            <div style={{ height: 96, marginTop: 16 }}>
              <ResponsiveContainer width="100%" height="100%">
                <AreaChart data={curva.rows} margin={{ top: 8, right: 8, left: 8, bottom: 8 }}>
                  <defs>
                    <linearGradient id="gCurva" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="0%" stopColor={saldo < 0 ? "#FF8A76" : "#4FE8BE"} stopOpacity={0.35} /><stop offset="100%" stopColor={saldo < 0 ? "#FF8A76" : "#4FE8BE"} stopOpacity={0.02} />
                    </linearGradient>
                  </defs>
                  <XAxis dataKey="dia" hide />
                  <YAxis hide domain={["dataMin", "dataMax"]} />
                  <ReferenceLine y={0} stroke="rgba(255,255,255,0.2)" strokeDasharray="3 3" />
                  <Tooltip cursor={{ stroke: "rgba(255,255,255,0.25)", strokeWidth: 1 }} content={({ active, payload, label }) => (active && payload && payload.length) ? (
                    <div style={{ background: "#0B0F1F", border: "1px solid rgba(255,255,255,0.16)", borderRadius: 10, padding: "7px 10px", fontSize: 11.5, color: "#F3F5FA" }}>
                      <div style={{ color: "#8B93B5", fontWeight: 700, marginBottom: 2 }}>Dia {label}</div>
                      {payload.filter(x => x.value != null).map(x => (
                        <div key={x.dataKey} style={{ display: "flex", gap: 10, justifyContent: "space-between" }}>
                          <span style={{ color: "#B8BFDB" }}>{x.dataKey === "atual" ? "Este mês" : "Mês anterior"}</span>
                          <strong style={{ fontVariantNumeric: "tabular-nums" }}>{hidden ? "•••" : fmtBRL(x.value)}</strong>
                        </div>
                      ))}
                    </div>
                  ) : null} />
                  <Area type="stepAfter" dataKey="anterior" stroke="#7C86AD" strokeWidth={1.5} strokeDasharray="4 4" fill="none" dot={false} isAnimationActive={false} />
                  <Area type="stepAfter" dataKey="atual" stroke={saldo < 0 ? "#FF8A76" : "#4FE8BE"} strokeWidth={2.5} fill="url(#gCurva)" connectNulls={false} isAnimationActive={false}
                    dot={(p) => (p.payload && p.payload.dia === curva.hojeDia && p.cx != null)
                      ? <circle key="hoje" cx={p.cx} cy={p.cy} r={5} fill={saldo < 0 ? "#FF8A76" : "#4FE8BE"} stroke="#fff" strokeWidth={2} />
                      : <g key={"g" + p.index} />} />
                </AreaChart>
              </ResponsiveContainer>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 10, marginTop: 8 }}>
              <div style={{ display: "flex", gap: 16, fontSize: 10.5, color: "#7C86AD", fontWeight: 600 }}>
                <span style={{ display: "flex", alignItems: "center", gap: 5 }}><span style={{ width: 14, height: 2.5, borderRadius: 2, background: saldo < 0 ? "#FF8A76" : "#4FE8BE" }} />saldo dia a dia</span>
                <span style={{ display: "flex", alignItems: "center", gap: 5 }}><span style={{ width: 14, borderTop: "2px dashed #7C86AD" }} />mês anterior</span>
              </div>
              {blocoAtencao}
            </div>
          </>
        )}
        {!(curva && curva.rows.length > 1) && blocoAtencao && <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 14 }}>{blocoAtencao}</div>}
      </div>

      {semLancamentos && (
        <div className="tap" onClick={onVerAnterior} style={{ marginTop: 14, textAlign: "center", fontSize: 12, color: "#7C86AD", cursor: "pointer", position: "relative" }}>
          Mês começando, sem lançamentos ainda · <span style={{ color: "#4FE8BE", fontWeight: 700 }}>ver {mesAnteriorLabel} ›</span>
        </div>
      )}

      {expanded && (
        <div className="in" style={{ marginTop: 22, paddingTop: 18, borderTop: "1px solid rgba(255,255,255,0.1)", position: "relative" }}>
          <div style={{ fontSize: 11, fontWeight: 700, color: C.lavender, textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 12 }}>
            Movimento do mês, por fonte
          </div>
          {porFonte.length === 0 ? (
            <div style={{ fontSize: 12.5, color: "#7C86AD" }}>Nenhuma fonte com movimento neste mês ainda.</div>
          ) : (
            <div style={{ display: "flex", flexDirection: "column", gap: 4 }}>
              {porFonte.map(f => (
                <div key={f.fonte}>
                  <div style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 0" }}>
                    <span style={{ width: 9, height: 9, borderRadius: 3, background: fonteColor(f.fonte), flexShrink: 0 }} />
                    <div style={{ flex: 1, minWidth: 0 }}>
                      <div style={{ fontSize: 13, fontWeight: 600, color: "#F3F5FA" }}>{f.fonte}</div>
                      <div style={{ fontSize: 10.5, color: "#7C86AD", marginTop: 3 }}>
                        Recebido {hidden ? "•••" : fmtBRL(f.recebido)} · {f.pendente > 0 ? "a pagar" : "pago"} {hidden ? "•••" : fmtBRL(f.pendente > 0 ? f.pendente : f.pago)}
                        {!hidden && f.meios && Object.keys(f.meios).length > 0 && ` · inclui ${Object.entries(f.meios).map(([m, v]) => `${m} ${fmtBRL(v)}`).join(" e ")}`}
                        {!hidden && f.sobra > 0 && ` · inclui sobra dos meses anteriores ${fmtBRL(f.sobra)}`}
                        {!hidden && f.depositoSaida > 0 && ` · depositado na conta ${fmtBRL(f.depositoSaida)}`}
                        {!hidden && f.depositoEntrada > 0 && ` · depósitos recebidos ${fmtBRL(f.depositoEntrada)}`}
                      </div>
                    </div>
                    <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontWeight: 700, fontSize: 13.5, color: f.saldo >= 0 ? "#4FE8BE" : "#FF8A76", flexShrink: 0 }}>
                      {hidden ? "•••" : `${f.saldo >= 0 ? "+" : "−"}${fmtBRL(Math.abs(f.saldo))}`}
                    </div>
                  </div>
                  {f.vaiNegativar && (
                    <div style={{
                      background: "#2A151C", border: "1px solid #4A2430", borderRadius: 12, padding: "9px 11px",
                      display: "flex", alignItems: "flex-start", gap: 7, fontSize: 11.5, color: "#FFB4BE", marginBottom: 4
                    }}>
                      <AlertCircle size={13} style={{ flexShrink: 0, marginTop: 1 }} />
                      <span>
                        {f.fonte} fica negativa com {f.itensPendentes.length > 1 ? `os ${f.itensPendentes.length} custos pendentes` : "o custo pendente"} desta fonte
                        {" "}({f.itensPendentes.slice(0, 2).map(it => it.descricao).join(", ")}{f.itensPendentes.length > 2 ? "…" : ""}) — considere transferir de outra fonte antes do vencimento.
                      </span>
                    </div>
                  )}
                </div>
              ))}
              {pix && (pix.n > 0 || pix.nPend > 0) && (
                <div style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 0 2px", borderTop: "1px dashed rgba(255,255,255,0.12)", marginTop: 4 }}>
                  <span style={{ width: 9, height: 9, borderRadius: 3, border: "1.5px solid #7C86AD", flexShrink: 0 }} />
                  <div style={{ flex: 1, minWidth: 0 }}>
                    <div style={{ fontSize: 13.5, fontWeight: 700, color: "#B8BFDB" }}>PIX <span style={{ fontWeight: 500, fontSize: 11.5, color: "#7C86AD" }}>· meio de pagamento</span></div>
                    <div style={{ fontSize: 11.5, color: "#7C86AD", marginTop: 3 }}>
                      {pix.n} {pix.n === 1 ? "lançamento pago" : "lançamentos pagos"} · já somado na Conta Corrente
                      {pix.nPend > 0 && !hidden ? ` · ${pix.nPend} a pagar ${fmtBRL(pix.totalPend)}` : ""}
                    </div>
                  </div>
                  <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontWeight: 700, fontSize: 13.5, color: "#B8BFDB", flexShrink: 0 }}>
                    {hidden ? "•••" : fmtBRL(pix.total)}
                  </div>
                </div>
              )}
            </div>
          )}
        </div>
      )}
    </div>
  );
}

// Overdue or due-within-7-days custos/demandas, surfaced at the very top
// of the dashboard so nothing urgent needs to be hunted for.
function useAtencao(custos, demandas, dias = 7, diaHoje = null) {
  return useMemo(() => {
    const hoje = new Date(); hoje.setHours(0, 0, 0, 0);
    const limite = new Date(hoje); limite.setDate(limite.getDate() + dias);
    const toDateObj = (s) => {
      if (!s) return null;
      const [y, m, d] = s.split("-").map(Number);
      if (!y || !m || !d) return null;
      return new Date(y, m - 1, d);
    };
    const itensCusto = custos
      .filter(c => c.status !== "Pago" && c.vencimento)
      .map(c => ({ id: `c-${c.id}`, rawId: c.id, tab: "custos", label: c.descricao, valor: Number(c.valorPrevisto || 0), data: c.vencimento, dateObj: toDateObj(c.vencimento) }))
      .filter(i => i.dateObj && i.dateObj <= limite);
    const itensDemanda = demandas
      .filter(d => d.status !== "Concluída" && d.prazo)
      .map(d => ({ id: `d-${d.id}`, rawId: d.id, tab: "demandas", label: d.nome, data: d.prazo, dateObj: toDateObj(d.prazo), prio: d.prioridade, hora: horaDeTexto(d.detalhes) }))
      .filter(i => i.dateObj && i.dateObj <= limite);
    return [...itensCusto, ...itensDemanda]
      .map(i => ({ ...i, atrasado: i.dateObj < hoje, diasAtraso: Math.max(0, Math.round((hoje - i.dateObj) / 86400000)), diasFalta: Math.max(0, Math.round((i.dateObj - hoje) / 86400000)) }))
      .sort((a, b) => {
        // Mesmo dia: prioridade (Alta primeiro) e depois nome — igual à ordem da aba Tarefas.
        const ord = { "Alta": 0, "Média": 1, "Baixa": 2 };
        return (a.dateObj - b.dateObj) || ((ord[a.prio] ?? 1) - (ord[b.prio] ?? 1)) || String(a.label || "").localeCompare(String(b.label || ""));
      });
  }, [custos, demandas, dias, diaHoje]);
}

// "Atrasado há 20 dias" stays in days; very old items read better in months.
// Center label for donut charts (total inside the hole).
function DonutTotal({ total, hidden, grande = false }) {
  const txt = hidden ? "•••" : Number(total || 0).toLocaleString("pt-BR", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  return (
    <div style={{ position: "absolute", inset: 0, display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", pointerEvents: "none" }}>
      <span style={{ fontSize: grande ? 11 : 9, color: C.faint, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.5 }}>total</span>
      <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: grande ? 17 : 11, fontWeight: 700, color: C.ink }}>{txt}</span>
    </div>
  );
}
// Phone numbers inside free text become tappable (tel:) links.
const renderTel = (texto) => {
  const partes = String(texto || "").split(/(\+?\(?\d[\d\s\-()]{6,}\d)/g);
  return partes.map((p, i) => i % 2 === 1
    ? <a key={i} href={`tel:${p.replace(/[^\d+]/g, "")}`} onClick={(e) => e.stopPropagation()} style={{ color: C.lavender, textDecoration: "underline", whiteSpace: "nowrap" }}>{p}</a>
    : p);
};
// Saldos within this distance of zero are shown in a neutral tone (a month that closed even).
const SALDO_NEUTRO = 100;
const pctDe = (v, lista) => { const t = lista.reduce((s, x) => s + x.value, 0); return t > 0 ? `${Math.round((v / t) * 100)}%` : ""; };
const saldoCor = (v) => Math.abs(v) < SALDO_NEUTRO ? C.lavender : v < 0 ? C.coral : C.emerald;
const fmtAtraso = (dias) => {
  if (!(dias > 0)) return "Atrasado";
  if (dias < 30) return `Atrasado há ${dias} ${dias === 1 ? "dia" : "dias"}`;
  const meses = Math.max(1, Math.floor(dias / 30));
  return `Atrasado há ${meses} ${meses === 1 ? "mês" : "meses"}`;
};

// Days from today to a YYYY-MM-DD date (negative = already past); null when there is no valid date.
const diasAteVenc = (iso) => {
  if (!iso) return null;
  const [y, m, d] = String(iso).split("-").map(Number);
  if (!y || !m || !d) return null;
  const hoje = new Date(); hoje.setHours(0, 0, 0, 0);
  return Math.round((new Date(y, m - 1, d) - hoje) / 86400000);
};

// Agenda: "qua 19/11 · 10:00 · em 20 dias" (hoje/amanhã por extenso).
// Central de avisos: atrasados + o que vence nos próximos 14 dias (custos, tarefas e fixos ainda não lançados). Só leitura.
// Tarefa atrasada há 30 dias ou mais sai da contagem de urgentes e vai para o grupo "Paradas" (continua visível e acionável).
const PARADA_DIAS = 30;
function useCentralAvisos(custos, demandas, fixos, dias = 14, diaHoje = null) {
  const base = useAtencao(custos, demandas, dias, diaHoje);
  return useMemo(() => {
    const mes = currentMonth();
    const lista = base.map(i => ({
      id: i.id, tipo: i.tab === "demandas" ? "Tarefa" : "Custo", label: i.label, data: i.data, tab: i.tab, rawId: i.rawId,
      valor: i.tab === "custos" ? i.valor : null, atrasado: i.atrasado,
      sub: i.atrasado ? fmtAtraso(i.diasAtraso) : rotuloAgenda(i)
    }));
    (fixos && fixos.length ? fixosPendentes(fixos, custos, mes).faltam : []).forEach(f => {
      const data = vencimentoDoFixo(f, mes);
      const d = diasAteVenc(data);
      if (d === null || d > dias) return;
      // Mesma regra do Próximos dias e da Projeção: sem valor cadastrado, usa o lançamento do mês anterior com o mesmo nome.
      const ant = custos.find(c => c.mes === shiftMonth(mes, -1) && normDesc(c.descricao) === normDesc(f.descricao));
      const v = Number(f.valorPago || f.valor || 0) || (ant ? Number(ant.valorPrevisto || ant.valorPago || 0) : 0);
      lista.push({
        id: `f-${f.id || f.descricao}`, tipo: "Fixo", label: f.descricao, data, fixo: true, fixoRef: f, valor: v > 0 ? v : null, estimado: !(Number(f.valorPago || f.valor || 0) > 0) && v > 0, atrasado: d < 0,
        sub: d < 0 ? `a lançar · venceu há ${-d} ${-d === 1 ? "dia" : "dias"}` : d === 0 ? "a lançar · vence hoje" : d === 1 ? "a lançar · vence amanhã" : `a lançar · vence em ${d} dias`
      });
    });
    lista.sort((a, b) => String(a.data).localeCompare(String(b.data)) || (Number(b.valor || 0) - Number(a.valor || 0)) || String(a.label).localeCompare(String(b.label)));
    const ehParada = (i) => i.tipo === "Tarefa" && (diasAteVenc(i.data) ?? 0) <= -PARADA_DIAS;
    const itens = lista.filter(i => !ehParada(i));
    const parados = lista.filter(ehParada);
    return { itens, parados, nUrgentes: itens.filter(i => diasAteVenc(i.data) <= 0).length };
  }, [base, custos, fixos, dias, diaHoje]);
}
// Sugestões do app (só leitura, fora da contagem do sininho): (1) itens que se repetem todo mês e não estão nos Fixos;
// (2) lançamentos deste mês bem acima do que esse mesmo item costuma custar. Nada é gravado: o app sugere, você decide.
function useSugestoes(custos, fixos, diaHoje = null) {
  return useMemo(() => {
    const mes = currentMonth();
    const [a0, m0] = mes.split("-").map(Number);
    const mk = (i) => { const d = new Date(a0, m0 - 1 - i, 1); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`; };
    const prev = [1, 2, 3, 4].map(mk);
    const valorDe = (c) => Number(c.status === "Pago" ? (c.valorPago ?? c.valorPrevisto) : c.valorPrevisto) || 0;
    const porDesc = new Map();
    custos.forEach(c => {
      const n = normDesc(c.descricao); if (!n || /^(saque|deposito)\b/.test(n)) return;
      const e = porDesc.get(n) || { label: c.descricao, meses: {}, ultimo: "" };
      e.meses[c.mes] = (e.meses[c.mes] || 0) + valorDe(c);
      if (c.mes >= e.ultimo) { e.ultimo = c.mes; e.label = c.descricao; }
      porDesc.set(n, e);
    });
    const nomesFixos = new Set((fixos || []).filter(f => f.ativo !== false).map(f => normDesc(f.descricao)));
    const arrFixos = [...nomesFixos];
    const recorrentes = [], foraPadrao = [];
    porDesc.forEach((e, n) => {
      const hist = prev.filter(m => e.meses[m] > 0);
      if (!arrFixos.some(x => tituloMesmo(n, x)) && hist.length >= 3) {
        recorrentes.push({ key: `r|${n}`, label: e.label, n: hist.length, media: hist.reduce((s, m) => s + e.meses[m], 0) / hist.length });
      }
      const atual = e.meses[mes];
      const h3 = prev.slice(0, 3).filter(m => e.meses[m] > 0);
      if (atual > 0 && h3.length >= 2) {
        const media = h3.reduce((s, m) => s + e.meses[m], 0) / h3.length;
        if (atual > media * 1.25 && atual - media >= 50) foraPadrao.push({ key: `f|${mes}|${n}`, label: e.label, atual, media, pct: Math.round((atual / media - 1) * 100) });
      }
    });
    recorrentes.sort((x, y) => y.n - x.n || y.media - x.media);
    foraPadrao.sort((x, y) => (y.atual - y.media) - (x.atual - x.media));
    return { recorrentes, foraPadrao };
  }, [custos, fixos, diaHoje]);
}
const SUG_KEY = "pt_sug_ignoradas";
const lerSugIgn = () => { try { return JSON.parse(localStorage.getItem(SUG_KEY) || "[]"); } catch (e) { return []; } };
// Tarefas agendadas para hoje e amanhã (com o horário, quando houver em "detalhes"); "passou" = o horário de hoje já passou.
function agendaTarefas(demandas) {
  const hoje = localISO();
  const d1 = new Date(); d1.setDate(d1.getDate() + 1);
  const amanha = localISO(d1);
  const agora = new Date();
  const minAgora = agora.getHours() * 60 + agora.getMinutes();
  const lista = (demandas || []).filter(d => d && d.status !== "Concluída" && d.prazo);
  const mk = (d) => {
    const hora = horaDeTexto(d.detalhes);
    let passou = false;
    if (hora) { const [h, m] = hora.split(":").map(Number); passou = h * 60 + m < minAgora; }
    return { nome: d.nome || "Tarefa", hora, passou };
  };
  const ord = (a, b) => String(a.hora || "99:99").localeCompare(String(b.hora || "99:99"));
  return {
    hoje: lista.filter(d => d.prazo === hoje).map(mk).sort(ord),
    amanha: lista.filter(d => d.prazo === amanha).map(mk).sort(ord)
  };
}
const rotuloAgenda = (item) => {
  const [y, m, d] = String(item.data).split("-").map(Number);
  const dow = ["dom", "seg", "ter", "qua", "qui", "sex", "sáb"][new Date(y, m - 1, d).getDay()];
  const quando = item.diasFalta === 0 ? "hoje" : item.diasFalta === 1 ? "amanhã" : `em ${item.diasFalta} dias`;
  return `${dow} ${fmtDate(item.data).slice(0, 5)}${item.hora ? " · " + item.hora : ""} · ${quando}`;
};
function AttentionCard({ itens, onNavigate, onConcluirDemanda, title = "Precisa de atenção", limit = 6, emptyText, okWhenEmpty = false, neutro = false, agenda = false, flush = false, recolhivel = false, onPagar = null, semCabecalho = false }) {
  const [aberto, setAberto] = useState(false);
  // Recolhível: começa fechado (a escolha fica guardada neste aparelho) e abre sozinho se aparecer um atraso novo.
  const [recolhido, setRecolhido] = useState(() => {
    if (!recolhivel) return false;
    try { return localStorage.getItem("pt_atencao_aberta") !== "1"; } catch (e) { return true; }
  });
  const qtdAnterior = useRef(itens.length);
  useEffect(() => {
    if (recolhivel && itens.length > qtdAnterior.current) setRecolhido(false);
    qtdAnterior.current = itens.length;
  }, [itens.length, recolhivel]);
  const alternarRecolhido = () => setRecolhido(r => {
    const n = !r;
    try { localStorage.setItem("pt_atencao_aberta", n ? "0" : "1"); } catch (e) { /* sem armazenamento: só não lembra */ }
    return n;
  });
  const fechado = recolhivel && recolhido;
  if (itens.length === 0) {
    // Cards with an emptyText stay on screen with a calm message; the others simply disappear.
    if (!emptyText) return null;
    return (
      <div className="in" style={{ background: C.card, boxShadow: shadowSm, borderRadius: 18, padding: "16px 18px", marginBottom: flush ? 0 : 20 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 8 }}>
          {okWhenEmpty ? <Check size={16} color={C.emerald} strokeWidth={2} /> : <Clock size={16} color={C.faint} />}
          <span style={{ fontWeight: 700, fontSize: 13, color: C.ink, textTransform: "uppercase", letterSpacing: 0.4 }}>{title}</span>
        </div>
        <div style={{ fontSize: 12.5, color: okWhenEmpty ? C.emerald : C.muted, fontWeight: okWhenEmpty ? 600 : 400 }}>{emptyText}</div>
      </div>
    );
  }
  const visiveis = aberto ? itens : itens.slice(0, limit);
  const escondidos = itens.length - limit;
  return (
    <div className="in" style={{ background: C.card, boxShadow: shadowSm, borderRadius: 18, padding: "16px 18px", marginBottom: flush ? 0 : 20 }}>
      <div onClick={recolhivel ? alternarRecolhido : undefined} role={recolhivel ? "button" : undefined} aria-expanded={recolhivel ? !recolhido : undefined}
        style={{ display: semCabecalho ? "none" : "flex", alignItems: "center", gap: 8, marginBottom: fechado ? 0 : 12, cursor: recolhivel ? "pointer" : "default" }}>
        {neutro ? <Calendar size={16} color={C.lavender} /> : <AlertCircle size={16} color={C.coral} />}
        <span style={{ fontWeight: 700, fontSize: 13, color: C.ink, textTransform: "uppercase", letterSpacing: 0.4 }}>{title}</span>
        <span style={{ fontSize: 11, fontWeight: 700, color: neutro ? C.muted : C.coral, background: neutro ? C.border : C.coralSoft, borderRadius: 10, padding: "1px 8px" }}>
          {itens.length}
        </span>
        {fechado && itens[0] && (
          <span style={{ flex: 1, minWidth: 0, fontSize: 12, color: C.muted, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
            {itens[0].label} · {itens[0].atrasado ? fmtAtraso(itens[0].diasAtraso) : fmtDate(itens[0].data)}
          </span>
        )}
        {recolhivel && (
          <span style={{ marginLeft: "auto", flexShrink: 0, width: 30, height: 30, borderRadius: 10, border: `1px solid ${C.border}`, color: C.inkSoft, display: "flex", alignItems: "center", justifyContent: "center" }}>
            <Plus size={16} style={{ transform: fechado ? "none" : "rotate(45deg)", transition: "transform .2s ease" }} />
          </span>
        )}
      </div>
      {!fechado && <div style={{ display: "flex", flexDirection: "column" }}>
        {visiveis.map((item, i) => (
          <div
            key={item.id}
            className="tap"
            onClick={() => onNavigate && onNavigate(item.tab, item.rawId)}
            style={{
              display: "flex", alignItems: "center", gap: 10, cursor: onNavigate ? "pointer" : "default",
              padding: "9px 2px", borderBottom: i < visiveis.length - 1 ? `1px solid ${C.border}` : "none"
            }}
          >
            <Clock size={14} color={item.atrasado ? C.coral : C.amber} style={{ flexShrink: 0 }} />
            {agenda && !item.atrasado ? (
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontSize: 13, color: C.ink, fontWeight: 600, lineHeight: 1.3 }}>{item.label}</div>
                <div style={{ fontSize: 11.5, fontWeight: 700, color: C.amber, marginTop: 4 }}>{rotuloAgenda(item)}</div>
              </div>
            ) : (<>
            <span style={{ flex: 1, fontSize: 13, color: C.ink, fontWeight: 600, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
              {item.label}
            </span>
            <span style={{ fontSize: 11.5, fontWeight: 700, color: item.atrasado ? C.coral : C.amber, flexShrink: 0 }}>
              {item.atrasado ? fmtAtraso(item.diasAtraso) : fmtDate(item.data)}
            </span>
            {item.tab === "custos" && <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 11.5, color: C.muted, flexShrink: 0, minWidth: 78, textAlign: "right" }}>{item.valor > 0 ? fmtBRL(item.valor) : <span style={{ fontFamily: "inherit", fontSize: 11 }}>sem valor</span>}</span>}</>)}
            {item.tab === "custos" && onPagar && (
              <button type="button" title="Pagar" onClick={(e) => { e.stopPropagation(); onPagar(item.rawId); }}
                style={{ flexShrink: 0, height: 26, borderRadius: 13, border: `1px solid ${C.emerald}`, background: C.emeraldSoft, color: C.emerald, cursor: "pointer", fontSize: 11.5, fontWeight: 700, padding: "0 10px" }}>
                Pagar
              </button>
            )}
            {item.tab === "demandas" && onConcluirDemanda && (
              <button
                type="button"
                title="Marcar como concluída"
                aria-label="Marcar demanda como concluída"
                onClick={async (e) => {
                  e.stopPropagation();
                  if (await confirmar(`Marcar "${item.label}" como Concluída?`, { okLabel: "Concluir" })) onConcluirDemanda(item.rawId);
                }}
                style={{
                  flexShrink: 0, width: 26, height: 26, borderRadius: 13, border: `1px solid ${C.border}`,
                  background: "transparent", color: C.emerald, cursor: "pointer",
                  display: "flex", alignItems: "center", justifyContent: "center", padding: 0
                }}
              >
                <Check size={14} />
              </button>
            )}
          </div>
        ))}
      </div>}
      {!fechado && escondidos > 0 && (
        <button type="button" onClick={() => setAberto(a => !a)} style={{
          marginTop: 8, border: "none", background: "transparent", color: C.muted, cursor: "pointer",
          fontSize: 12, fontWeight: 700, padding: "4px 2px"
        }}>
          {aberto ? "Ver menos" : `+${escondidos} mais`}
        </button>
      )}
    </div>
  );
}

// Ícones próprios (SVG simples), para os títulos de card. Não dependem da biblioteca de ícones.
function IcoBase({ size = 16, color = "currentColor", style = undefined, strokeWidth = ICO_TRACO, children }) {
  return <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke={color} strokeWidth={strokeWidth} strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" style={style}>{children}</svg>;
}
const IcoDonut = (p) => <IcoBase {...p}><path d="M21.21 15.89A10 10 0 1 1 8 2.83" /><path d="M22 12A10 10 0 0 0 12 2v10z" /></IcoBase>;
const IcoBarras = (p) => <IcoBase {...p}><path d="M5 20V10M12 20V4M19 20v-7" /></IcoBase>;
const IcoLinha = (p) => <IcoBase {...p}><path d="M3 17l6-6 4 4 8-9" /></IcoBase>;
const IcoLista = (p) => <IcoBase {...p}><path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01" /></IcoBase>;
const IcoLupa = (p) => <IcoBase {...p}><circle cx="11" cy="11" r="7" /><path d="M20 20l-4-4" /></IcoBase>;
const IcoTroca = (p) => <IcoBase {...p}><path d="M4 8h16l-4-4M20 16H4l4 4" /></IcoBase>;
const IcoRaio = (p) => <IcoBase {...p}><path d="M13 2L4 14h7l-1 8 9-12h-7l1-8z" /></IcoBase>;
const IcoPilha = (p) => <IcoBase {...p}><path d="M12 3l9 5-9 5-9-5 9-5z" /><path d="M3 13l9 5 9-5" /></IcoBase>;
const IcoAlvo = (p) => <IcoBase {...p}><circle cx="12" cy="12" r="9" /><circle cx="12" cy="12" r="4" /></IcoBase>;
// Título padrão dos cards: ícone + CAIXA ALTA; o mês (ou detalhe) vai pequeno e apagado.
function TituloCard({ Icone, children, direita = null, sufixo = null, sub = null, mb = 12 }) {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: mb, minWidth: 0 }}>
      {Icone && <Icone size={20} color={C.lavender} style={{ flexShrink: 0 }} />}
      <span style={{ fontWeight: 700, fontSize: 13, color: C.ink, textTransform: "uppercase", letterSpacing: 0.4, minWidth: 0 }}>{children}</span>
      {sufixo && <span style={{ fontSize: 11, color: C.faint, fontWeight: 500, whiteSpace: "nowrap" }}>· {sufixo}</span>}
      {sub && <span style={{ fontWeight: 500, fontSize: 11.5, color: C.faint }}>{sub}</span>}
      {direita && <span style={{ marginLeft: "auto", fontSize: 11, color: C.faint, fontWeight: 500, whiteSpace: "nowrap" }}>{direita}</span>}
    </div>
  );
}

function ProjBar({ label, done, pending, color, max, hidden }) {
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
      <span className="projRot" style={{ width: 62, fontSize: 11.5, fontWeight: 700, color: C.muted, textTransform: "uppercase", letterSpacing: 0.3 }}>{label}</span>
      <div style={{ flex: 1, height: 28, borderRadius: 14, background: C.border, overflow: "hidden", display: "flex" }}>
        <div style={{ width: `${(done / max) * 100}%`, background: color }} />
        <div style={{ width: `${(pending / max) * 100}%`, background: `repeating-linear-gradient(135deg, ${color}88 0 6px, ${color}33 6px 12px)` }} />
      </div>
      <span className="projNum" style={{ minWidth: 130, textAlign: "right", fontFamily: "'IBM Plex Mono', monospace", fontSize: 12, color: C.ink }}>
        {hidden ? "•••" : fmtBRL(done + pending)}
      </span>
    </div>
  );
}

// "Ritmo do mês": compares what's been paid so far this month against what was
// typically already paid by this same day of the month, averaged over the last
// few months of REAL per-day payment history (dataPagamento), not a uniform/
// linear daily distribution — months front-load several fixed costs (Pólo,
// Pensão, Unimed...), so a naive average would trigger false alarms early on.
// Degrades gracefully to "indisponível" when there's no paid history yet.
function useRitmoMes(custos, mesAtual, nMeses = 3) {
  return useMemo(() => {
    const [anoAtual, mesNumAtual] = mesAtual.split("-").map(Number);
    const hoje = new Date();
    const ehMesCorrente = hoje.getFullYear() === anoAtual && (hoje.getMonth() + 1) === mesNumAtual;
    const diaRef = ehMesCorrente ? hoje.getDate() : new Date(anoAtual, mesNumAtual, 0).getDate();

    const historico = [];
    for (let i = 1; i <= nMeses; i++) {
      const d = new Date(anoAtual, mesNumAtual - 1 - i, 1);
      const mk = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
      const pagosDoMes = custos.filter(c => c.mes === mk && c.status === "Pago" && c.dataPagamento);
      if (pagosDoMes.length === 0) continue;
      const ateODia = pagosDoMes
        .filter(c => Number(c.dataPagamento.split("-")[2]) <= diaRef)
        .reduce((s, c) => s + Number(c.valorPago || 0), 0);
      const totalMes = pagosDoMes.reduce((s, c) => s + Number(c.valorPago || 0), 0);
      historico.push({ mk, ateODia, totalMes });
    }

    if (historico.length === 0) return { disponivel: false, diaRef };

    const mediaAteODia = historico.reduce((s, m) => s + m.ateODia, 0) / historico.length;
    // If nothing was ever paid this early in the month across the historical
    // months, there's no usable reference point yet — showing a fabricated
    // "999%" would be as misleading as the metric this replaced.
    if (mediaAteODia <= 0) return { disponivel: false, diaRef };

    const mediaMensal = historico.reduce((s, m) => s + m.totalMes, 0) / historico.length;
    const pagoAteAgora = custos
      .filter(c => c.mes === mesAtual && c.status === "Pago" && c.dataPagamento && Number(c.dataPagamento.split("-")[2]) <= diaRef)
      .reduce((s, c) => s + Number(c.valorPago || 0), 0);
    const pct = (pagoAteAgora / mediaAteODia) * 100;

    return { disponivel: true, diaRef, mediaAteODia, mediaMensal, pagoAteAgora, pct, nMeses: historico.length, meses: historico.map(m => m.mk).reverse() };
  }, [custos, mesAtual, nMeses]);
}

// Cumulative "pago" day by day for one month, plus what is still to pay placed on its
// due date (overdue items land on today), against the average cumulative of the
// previous 3 months that had payments (same method as the Ritmo do mês).
function serieSaidas(custos, mesKey, fonte, minMes) {
  const [ano, mes] = mesKey.split("-").map(Number);
  const nDias = new Date(ano, mes, 0).getDate();
  const hoje = new Date();
  const corrente = hoje.getFullYear() === ano && hoje.getMonth() + 1 === mes;
  const futuro = mesKey > currentMonth();
  const diaRef = corrente ? hoje.getDate() : futuro ? 0 : nDias;
  const doFiltro = (c) => fonteCombina(c, fonte);
  const porDia = (mk) => {
    const arr = new Array(32).fill(0);
    let n = 0;
    custos.forEach(c => {
      if (c.mes !== mk || c.status !== "Pago" || !c.dataPagamento || !doFiltro(c)) return;
      const d = Number(c.dataPagamento.split("-")[2]);
      if (d >= 1 && d <= 31) { arr[d] += Number(c.valorPago || 0); n++; }
    });
    return { arr, n };
  };
  const atual = porDia(mesKey);
  const hist = [];
  for (let i = 1; i <= 3; i++) {
    const mk = shiftMonth(mesKey, -i);
    if (minMes && mk < minMes) continue; // months before "contar a partir de" have incomplete launches
    const h = porDia(mk);
    if (h.n > 0) hist.push(h.arr);
  }
  // Still to pay: placed on the due date (clamped to the month); overdue ones on today.
  const abertos = custos.filter(c => c.mes === mesKey && c.status !== "Pago" && doFiltro(c));
  const faltam = abertos.reduce((t, c) => t + Number(c.valorPrevisto || 0), 0);
  const pendPorDia = new Array(nDias + 2).fill(0);
  let nComData = 0;
  abertos.forEach(c => {
    if (!c.vencimento) return;
    const [vy, vm, vd] = c.vencimento.split("-").map(Number);
    if (!vy || !vm || !vd) return;
    let dia = (vy === ano && vm === mes) ? vd : (vy * 12 + vm < ano * 12 + mes ? 1 : nDias);
    dia = Math.min(nDias, Math.max(1, dia));
    if (corrente) dia = Math.max(dia, diaRef);
    pendPorDia[dia] += Number(c.valorPrevisto || 0);
    nComData++;
  });
  const temProj = (corrente || futuro) && nComData > 0;
  const rows = [];
  let acA = 0;
  const acH = hist.map(() => 0);
  for (let d = 1; d <= nDias; d++) {
    acA += atual.arr[d];
    hist.forEach((arr, i) => { acH[i] += arr[d]; });
    rows.push({
      dia: d,
      atual: d <= diaRef ? acA : null,
      normal: hist.length ? acH.reduce((t, v) => t + v, 0) / hist.length : null,
      prev: null
    });
  }
  if (temProj) {
    // dashed projection: real cumulative at the reference day + pending items due up to each day
    let base = 0;
    for (let d = 1; d <= diaRef; d++) base += atual.arr[d];
    let acc = 0;
    for (let d = 1; d <= nDias; d++) {
      acc += pendPorDia[d];
      if (d >= Math.max(1, diaRef)) rows[d - 1].prev = base + acc;
    }
  }
  const ref = rows[Math.max(0, diaRef - 1)];
  return {
    rows, nDias, diaRef, corrente, futuro, nBase: hist.length, temProj, faltam, nFaltam: abertos.length, nSemValor: abertos.filter(c => !(Number(c.valorPrevisto || 0) > 0)).length,
    pagoAteHoje: diaRef > 0 && ref ? ref.atual || 0 : 0, normalAteHoje: ref && ref.normal !== null && diaRef > 0 ? ref.normal : 0,
    temDados: atual.n > 0 || ((corrente || futuro) && (hist.length > 0 || abertos.length > 0))
  };
}

function SaidasMesCard({ serie, mesLabel, entrada = false }) {
  const { rows, nDias, diaRef, corrente, nBase, temProj, faltam, nFaltam, nSemValor, pagoAteHoje, normalAteHoje } = serie;
  const ticks = [1, 5, 10, 15, 20, 25, nDias].filter((v, i, a) => v <= nDias && a.indexOf(v) === i);
  const cor = entrada ? "#00E0A8" : "#FF5A68";
  const T = entrada
    ? { titulo: "Entradas ao longo do mês", feito: "Recebido", falta: "A receber", feitoMin: "recebido", sem: "sem receber", un: ["receita", "receitas"], gid: "gEntradasMes", serie: "Com o que falta receber" }
    : { titulo: "Saídas ao longo do mês", feito: "Pago", falta: "A pagar", feitoMin: "pago", sem: "sem pagar", un: ["conta", "contas"], gid: "gSaidasMes", serie: "Com o que falta pagar" };
  const dado = (t) => <strong style={{ color: C.ink }}>{t}</strong>;
  return (
    <div className="in" style={{ background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: 16, display: "flex", flexDirection: "column" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: "6px 8px", flexWrap: "wrap", marginBottom: 6 }}>
        <TituloCard Icone={IcoLinha} mb={0}>{T.titulo}</TituloCard>
        <span style={{ display: "flex", gap: 10, fontSize: 11, color: C.muted, fontWeight: 600, flexWrap: "wrap" }}>
          <span style={{ display: "flex", alignItems: "center", gap: 4 }}><span style={{ width: 10, height: 3, borderRadius: 2, background: cor }} />{T.feito}</span>
          {temProj && <span style={{ display: "flex", alignItems: "center", gap: 4 }}><span style={{ width: 10, height: 0, borderTop: `2px dotted ${cor}` }} />{T.falta}</span>}
          {nBase > 0 && <span style={{ display: "flex", alignItems: "center", gap: 4 }}><span style={{ width: 10, height: 0, borderTop: `2px dashed ${C.muted}` }} />Normal</span>}
        </span>
      </div>
      <div style={{ fontSize: 11.5, color: C.faint, marginBottom: 8, lineHeight: 1.5 }}>
        <div>
          {corrente ? <>Até o dia {diaRef}: {T.feitoMin} {dado(fmtBRL(pagoAteHoje))}</> : serie.futuro ? <>Mês ainda não começou</> : <>Mês fechado: {T.feitoMin} {dado(fmtBRL(pagoAteHoje))}</>}
          {nFaltam > 0 && <> · {corrente || serie.futuro ? "faltam" : T.sem} {dado(fmtBRL(faltam))} em {nFaltam} {nFaltam === 1 ? T.un[0] : T.un[1]}{nSemValor > 0 && <> ({nSemValor} sem valor)</>}</>}
        </div>
        {nBase > 0 && !serie.futuro && <div>Normal até o dia {diaRef}: {dado(fmtBRL(normalAteHoje))}</div>}
        {nBase === 0 && !temProj && <div>Ainda sem meses anteriores com {entrada ? "recebimentos" : "pagamentos"} para comparar.</div>}
      </div>
      <div style={{ width: "100%", flex: 1, minHeight: 150 }}>
        <ResponsiveContainer width="100%" height="100%" minHeight={150}>
          <AreaChart data={rows} margin={{ top: 6, right: 6, left: 6, bottom: 0 }}>
            <defs>
              <linearGradient id={T.gid} x1="0" y1="0" x2="0" y2="1">
                <stop offset="0%" stopColor={cor} stopOpacity={0.35} /><stop offset="100%" stopColor={cor} stopOpacity={0.02} />
              </linearGradient>
            </defs>
            <XAxis dataKey="dia" ticks={ticks} tick={{ fontSize: 10.5, fill: C.faint }} axisLine={{ stroke: C.border }} tickLine={false} />
            <YAxis hide domain={[0, "dataMax"]} />
            {corrente && <ReferenceLine x={diaRef} stroke={C.border} strokeDasharray="3 3" />}
            <Tooltip
              labelFormatter={(l) => `Dia ${l}`}
              formatter={(v, n) => [fmtBRL(v), n]}
              contentStyle={{ borderRadius: 10, border: "none", background: C.card, boxShadow: shadowMd, fontSize: 12, color: C.ink }}
              itemStyle={{ color: C.ink }} labelStyle={{ color: C.muted }} />
            {nBase > 0 && <Area type="monotone" dataKey="normal" name="Normal" stroke={C.muted} strokeWidth={1.6} strokeDasharray="5 4" fill="none" dot={false} isAnimationActive={false} />}
            {temProj && <Area type="stepAfter" dataKey="prev" name={T.serie} stroke={cor} strokeOpacity={0.75} strokeWidth={2} strokeDasharray="2 4" fill="none" dot={false} isAnimationActive={false} />}
            <Area type="monotone" dataKey="atual" name={T.feito} stroke={cor} strokeWidth={2.4} fill={`url(#${T.gid})`} dot={false} connectNulls={false} />
          </AreaChart>
        </ResponsiveContainer>
      </div>
    </div>
  );
}

// Receitas seen as custo-shaped rows, so the same month series and "next due" led work for both.
const receitasComoCustos = (rs) => rs.map(r => {
  const rec = r.status === "Recebido";
  return { ...r, orig: r, status: rec ? "Pago" : "Pendente", dataPagamento: rec ? (r.dataRecebimento || "") : "",
    valorPago: r.valorRecebido, vencimento: rec ? "" : (r.dataRecebimento || ""), fonte: r.contaDestino };
});

// "Led" with the next cost to be paid: red if overdue, amber within 7 days, green beyond.
function proximoVencimento(filtrados) {
  const abertos = filtrados.filter(c => c.status !== "Pago");
  if (abertos.length === 0) return null;
  const comData = abertos.filter(c => c.vencimento).sort((a, b) => a.vencimento.localeCompare(b.vencimento));
  const item = comData[0] || abertos[0];
  const dias = item.vencimento ? diasAteVenc(item.vencimento) : null;
  const faltaPagar = abertos.reduce((t, c) => t + Number(c.valorPrevisto || 0), 0);
  let texto, cor;
  if (dias === null) { texto = "Sem data de vencimento"; cor = C.amber; }
  else if (dias < 0) { texto = fmtAtraso(-dias); cor = C.coral; }
  else if (dias === 0) { texto = "Vence hoje"; cor = C.amber; }
  else { texto = `Vence em ${dias} ${dias === 1 ? "dia" : "dias"}`; cor = dias <= 7 ? C.amber : C.emerald; }
  return { item, texto, cor, nAbertos: abertos.length, faltaPagar };
}

/* ------------------------------------------------------------------ */
/*  Fixos do mês — recurring costs list. It never writes by itself:    */
/*  "Lançar" only opens the normal new-custo form, pre-filled.         */
/* ------------------------------------------------------------------ */
const FIXOS_INICIAIS = [
  { descricao: "Aluguel", dia: 10, valor: 2675, fonte: "Conta Corrente" },
  { descricao: "Prestação Pólo", dia: 3, valor: 1773.86, fonte: "Conta Salário" },
  { descricao: "Prestação Gibson", dia: 30, valor: null, fonte: "Dinheiro" },
  { descricao: "Facul Roberto", dia: 10, valor: 963.16, valorPago: 679.33, fonte: "" },
  { descricao: "Facul Rubem", dia: 10, valor: 1282.85, valorPago: 862.90, fonte: "" },
  { descricao: "Condomínio Via", dia: 10, valor: 813.47, fonte: "" },
  { descricao: "Condomínio Altos", dia: 10, valor: 688.57, fonte: "" },
  { descricao: "Unimed", dia: 15, valor: null, fonte: "" },
  { descricao: "Pensão Rubem", dia: 5, valor: 1000, fonte: "" },
  { descricao: "Pensão Zannie", dia: 5, valor: 700, fonte: "" },
];
// Mesmo título de receita, tolerando acréscimo no fim ("Aluguel Via" = "Aluguel Via Ipiranga"). Só leitura: usado nas estimativas.
const tituloMesmo = (a, b) => a === b || a.startsWith(b + " ") || b.startsWith(a + " ");
// BC entra 4 vezes no mês (às vezes 5), 1.500 cada: o que falta = 4 menos os já lançados, nunca negativo.
const BC_REGRA = { titulo: "BC", vezes: 4, valor: 1500 };
const ehBC = (t) => /^\s*bc(\s|$)/i.test(t || "");
const chaveDispBC = { id: "rec-bc", descricao: BC_REGRA.titulo };
function esperadaBC(receitas, recRec, mes) {
  const daLista = (recRec || []).filter(x => ehBC(x.descricao));
  if (daLista.length > 0 && daLista.every(x => x.ativo === false)) return null;
  const doMes = (m) => receitas.filter(r => r.mes === m && ehBC(r.descricao) && !ehDeposito(r));
  const recentes = [0, 1, 2, 3].map(i => doMes(shiftMonth(mes, -i)));
  if (daLista.length === 0 && recentes.every(l => l.length === 0)) return null;
  const faltam = Math.max(0, BC_REGRA.vezes - recentes[0].length);
  if (faltam === 0 || DISP_FX.includes(dispKey(chaveDispBC, mes))) return null;
  const base = recentes.flat()[0] || {};
  const x = daLista[0] || {};
  return { titulo: BC_REGRA.titulo, descricao: BC_REGRA.titulo, valor: faltam * BC_REGRA.valor, faltam, unidade: BC_REGRA.valor, categoria: x.categoria || base.categoria || "", conta: x.conta || base.contaDestino || "Dinheiro", dia: 0, prevAnt: BC_REGRA.valor, recAnt: BC_REGRA.valor, obsAnt: "" };
}
const dispensarBC = (mes) => {
  const k = dispKey(chaveDispBC, mes);
  if (!DISP_FX.includes(k)) salvarDisp([...DISP_FX, k]);
  mostrarAviso("BC restante dispensado neste mês", () => desfazerDispensa(chaveDispBC, mes));
};
// Receitas esperadas no mês (ainda não lançadas). Se existe lista de recorrentes ativa, ELA manda; sem lista, vale o mês anterior (como antes).
function esperadasReceitas(receitas, recRec, mes) {
  const tit = (r) => (r.descricao || "Outras").toUpperCase();
  const titsAtuais = receitas.filter(r => r.mes === mes && !ehDeposito(r)).map(tit);
  const jaTem = (t) => titsAtuais.some(x => tituloMesmo(x, t));
  const grupos = new Map();
  const ativos = (recRec || []).filter(x => x.ativo !== false);
  if (ativos.length > 0) {
    ativos.forEach(x => {
      const t = tit(x);
      if (jaTem(t)) return;
      const g = grupos.get(t) || { titulo: t, descricao: x.descricao, valor: 0, categoria: x.categoria || "", conta: x.conta || "", dia: 0 };
      g.valor += Number(x.valor || 0);
      const dd = Number(x.dia) || 0; if (dd > g.dia) g.dia = dd;
      grupos.set(t, g);
    });
  } else {
    const ant = shiftMonth(mes, -1);
    receitas.filter(r => r.mes === ant && !ehDeposito(r)).forEach(r => {
      const t = tit(r);
      if (jaTem(t)) return;
      const g = grupos.get(t) || { titulo: t, descricao: r.descricao, valor: 0, categoria: r.categoria || "", conta: r.contaDestino || "", dia: 0 };
      g.valor += Number(r.valorRecebido ?? r.valorPrevisto ?? 0);
      const dd = Number(String(r.dataRecebimento || "").slice(8, 10)) || 0;
      if (dd > g.dia) g.dia = dd;
      grupos.set(t, g);
    });
  }
  // Para pré-preencher o formulário: previsto e recebido do mesmo lançamento no mês mais recente (até 3 meses atrás), pois não são iguais (descontos no salário, por exemplo). Só acrescenta campos; "valor" não muda.
  grupos.forEach(g => {
    for (let i = 1; i <= 3; i++) {
      const rs = receitas.filter(r => r.mes === shiftMonth(mes, -i) && !ehDeposito(r) && tituloMesmo(tit(r), g.titulo));
      if (rs.length === 0) continue;
      const prev = rs.reduce((t, r) => t + Number(r.valorPrevisto ?? r.valorRecebido ?? 0), 0);
      const todosRec = rs.every(r => r.valorRecebido != null && r.valorRecebido !== "");
      const rec = todosRec ? rs.reduce((t, r) => t + Number(r.valorRecebido || 0), 0) : 0;
      g.prevAnt = prev > 0 ? prev : 0; g.recAnt = rec > 0 ? rec : 0;
      const prim = (campo) => { const x = rs.find(r => String(r[campo] || "").trim() !== ""); return x ? x[campo] : ""; };
      g.obsAnt = prim("obs"); g.catAnt = prim("categoria"); g.contaAnt = prim("contaDestino");
      break;
    }
  });
  const lista = [...grupos.values()].filter(g => g.valor > 0 && (!fase(5) || !ehBC(g.titulo)));
  const bc = fase(5) ? esperadaBC(receitas, recRec, mes) : null;
  if (bc) lista.push(bc);
  return lista.sort((a, b) => b.valor - a.valor);
}
const normDesc = (t) => String(t || "").trim().toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
// Vencimento of a fixo in month "AAAA-MM", clamped to the month's last day.
function vencimentoDoFixo(f, mes) {
  const [a, mm] = mes.split("-").map(Number);
  const ultimo = new Date(a, mm, 0).getDate();
  const d = Math.min(Math.max(parseInt(f.dia, 10) || 1, 1), ultimo);
  return `${mes}-${String(d).padStart(2, "0")}`;
}
// Ordem dos fixos: dia do vencimento; no mesmo dia, maior valor primeiro (valor varia por último); depois nome.
const cmpFixos = (a, b) => (a.dia || 0) - (b.dia || 0) || (Number(b.valor || 0) - Number(a.valor || 0)) || String(a.descricao || "").localeCompare(String(b.descricao || ""));
// "Dispensar no mês": esconde o fixo dos avisos só neste mês (não apaga nada). Fica guardado neste aparelho.
const DISP_KEY = "pt_fixos_disp";
const lerDisp = () => { try { return JSON.parse(localStorage.getItem(DISP_KEY) || "[]"); } catch (e) { return []; } };
let DISP_FX = lerDisp();
const DISP_OUVINTES = new Set();
const dispKey = (f, mes) => `${mes}|${f.id || normDesc(f.descricao)}`;
const salvarDisp = (l) => { DISP_FX = l.slice(-300); try { localStorage.setItem(DISP_KEY, JSON.stringify(DISP_FX)); } catch (e) { /* sem armazenamento: só não lembra */ } DISP_OUVINTES.forEach(fn => fn()); };
const desfazerDispensa = (f, mes) => salvarDisp(DISP_FX.filter(x => x !== dispKey(f, mes)));
// Aviso curto com "Desfazer" (usado ao dispensar um fixo e ao excluir uma tarefa).
const AVISO_OUVINTES = new Set();
const mostrarAviso = (texto, desfazer = null) => AVISO_OUVINTES.forEach(fn => fn({ texto, desfazer, id: Date.now() }));
const dispensarFixo = (f, mes) => {
  if (!f) return;
  const k = dispKey(f, mes);
  if (!DISP_FX.includes(k)) salvarDisp([...DISP_FX, k]);
  mostrarAviso(`"${f.descricao}" dispensado neste mês`, () => desfazerDispensa(f, mes));
};
function AvisoDesfazer() {
  const [t, setT] = useState(null);
  useEffect(() => { const f = (x) => setT(x); AVISO_OUVINTES.add(f); return () => { AVISO_OUVINTES.delete(f); }; }, []);
  useEffect(() => { if (!t) return undefined; const h = setTimeout(() => setT(null), 6000); return () => clearTimeout(h); }, [t]);
  if (!t) return null;
  return (
    <div role="status" style={{ position: "fixed", left: 0, right: 0, bottom: "calc(96px + env(safe-area-inset-bottom))", display: "flex", justifyContent: "center", zIndex: 9000, pointerEvents: "none", padding: "0 16px" }}>
      <div style={{ pointerEvents: "auto", display: "flex", alignItems: "center", gap: 14, background: C.card, border: `1px solid ${C.border}`, boxShadow: shadowMd, borderRadius: 14, padding: "10px 12px 10px 16px", maxWidth: 520, animation: "fadeInUp .25s ease-out" }}>
        <span style={{ fontSize: 13, color: C.ink, fontWeight: 600, minWidth: 0 }}>{t.texto}</span>
        {t.desfazer && <button type="button" className="tap" onClick={() => { const fn = t.desfazer; setT(null); fn(); }} style={{ flexShrink: 0, height: 30, borderRadius: 15, border: `1px solid ${C.emerald}`, background: C.emeraldSoft, color: C.emerald, cursor: "pointer", fontSize: 12, fontWeight: 700, padding: "0 14px", fontFamily: "inherit" }}>Desfazer</button>}
      </div>
    </div>
  );
}
// Fixo já lançado no mês: por vínculo (fixoId, gravado ao tocar em "Lançar") ou por nome — "Condomínio Via" casa com "Condomínio Via Ipiranga".
// Custo Pendente sem valor: a projeção usa o lançamento do mês anterior com o mesmo nome (a mesma ideia dos fixos sem valor).
const estimativaSemValor = (c, custos, mesAnt) => {
  const n = normDesc(c.descricao);
  const a = custos.find(x => x.mes === mesAnt && casaFixo(normDesc(x.descricao), n, mesAnt));
  if (a && Number(a.valorPago || a.valorPrevisto || 0) > 0) return Number(a.valorPago || a.valorPrevisto || 0);
  // Sem lançamento no mês anterior (ex.: "Unimed Outubro" foi lançada em novembro): usa o último PAGO com o mesmo nome, em qualquer mês, ignorando nome de mês.
  const semMes = (t) => t.split(/\s+/).filter(w => !MESES_NOME.includes(w)).join(" ");
  const nb = semMes(n);
  const ult = custos.filter(x => x.id !== c.id && x.status === "Pago" && Number(x.valorPago || 0) > 0 && semMes(normDesc(x.descricao)) === nb)
    .sort((x, y) => String(y.dataPagamento || y.vencimento || "").localeCompare(String(x.dataPagamento || x.vencimento || "")))[0];
  return ult ? Number(ult.valorPago) : 0;
};
// "Unimed Outubro" lançado em novembro é a conta de outubro, não a de novembro: nome com OUTRO mês não conta como lançado.
const MESES_NOME = ["janeiro", "fevereiro", "marco", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];
const casaFixo = (nomeCusto, nomeFixo, mes) => {
  if (nomeCusto === nomeFixo) return true;
  if (nomeFixo.startsWith(nomeCusto + " ")) return true;
  if (nomeCusto.startsWith(nomeFixo + " ")) {
    const m = nomeCusto.slice(nomeFixo.length + 1).split(/\s+/).map(w => MESES_NOME.indexOf(w)).find(i => i >= 0);
    return m === undefined || m === Number(String(mes).slice(5, 7)) - 1;
  }
  return false;
};
function fixosPendentes(fixos, custos, mes) {
  const doMes = custos.filter(c => c.mes === mes);
  const nomes = doMes.map(c => normDesc(c.descricao));
  const vinculados = new Set(doMes.map(c => c.fixoId).filter(Boolean));
  const ativos = fixos.filter(f => f.ativo !== false);
  const jaLancado = (f) => (f.id && vinculados.has(f.id)) || nomes.some(n => casaFixo(n, normDesc(f.descricao), mes));
  return { ativos, faltam: ativos.filter(f => !jaLancado(f) && !DISP_FX.includes(dispKey(f, mes))).sort(cmpFixos) };
}

function FixosAVencerCard({ itens, onOpen }) {
  if (!itens || itens.length === 0) return null;
  const nomes = itens.slice(0, 3).map(f => `${f.descricao} (dia ${f.dia})`).join(" · ");
  const resto = itens.length - 3;
  const um = itens.length === 1;
  return (
    <div className="tap in" onClick={onOpen} style={{ display: "flex", alignItems: "center", gap: 12, background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: "13px 16px", marginBottom: 16, cursor: "pointer" }}>
      <span style={{ width: 11, height: 11, borderRadius: 6, background: C.amber, boxShadow: `0 0 10px ${C.amber}`, flexShrink: 0 }} />
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ fontSize: 10.5, fontWeight: 700, color: C.muted, textTransform: "uppercase", letterSpacing: 0.5 }}>Fixos a lançar</div>
        <div style={{ fontSize: 14, fontWeight: 700, color: C.ink }}>{itens.length} {um ? "fixo vence" : "fixos vencem"} em até 7 dias e ainda {um ? "não foi lançado" : "não foram lançados"}</div>
        <div style={{ fontSize: 11.5, color: C.faint, marginTop: 4, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{nomes}{resto > 0 ? ` · +${resto}` : ""}</div>
      </div>
      <ChevronDown size={16} color={C.faint} style={{ transform: "rotate(-90deg)", flexShrink: 0 }} />
    </div>
  );
}

function FixosLed({ fixos, custos, mes, onOpen, erro }) {
  const { ativos, faltam } = useMemo(() => fixosPendentes(fixos, custos, mes), [fixos, custos, mes]);
  const base = { display: "flex", alignItems: "center", gap: 12, borderRadius: 16, padding: "13px 16px", marginBottom: 16, cursor: "pointer" };
  if (erro) {
    return (
      <div className="in" style={{ marginBottom: 16, padding: "11px 14px", borderRadius: 14, background: C.amberSoft, color: C.amber, fontSize: 12.5 }}>
        Não consegui ler a lista de fixos (provavelmente falta liberar a coleção "recorrentes" nas regras do Firestore). O resto do app segue normal.
      </div>
    );
  }
  if (ativos.length === 0) {
    return (
      <div className="tap in" onClick={onOpen} style={{ ...base, border: `1px dashed ${C.border}`, background: C.card }}>
        <span style={{ flex: 1, fontSize: 13, color: C.muted }}>Fixos do mês: a lista inicial já está pronta ({FIXOS_INICIAIS.length} fixos). Toque para criar.</span>
        <span style={{ fontSize: 12, fontWeight: 700, color: C.lavender }}>Abrir</span>
      </div>
    );
  }
  const tudo = faltam.length === 0;
  const cor = tudo ? C.emerald : C.amber;
  return (
    <div className="tap in" onClick={onOpen} style={{ ...base, background: tudo ? C.emeraldSoft : C.card, boxShadow: tudo ? "none" : shadowSm }}>
      <span style={{ width: 11, height: 11, borderRadius: 6, background: cor, boxShadow: `0 0 10px ${cor}`, flexShrink: 0 }} />
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ fontSize: 10.5, fontWeight: 700, color: C.muted, textTransform: "uppercase", letterSpacing: 0.5 }}>Fixos do mês</div>
        <div style={{ fontSize: 14, fontWeight: 700, color: tudo ? C.emerald : C.ink }}>
          {tudo ? `Os ${ativos.length} fixos já estão lançados` : `Faltam lançar ${faltam.length} de ${ativos.length}`}
        </div>
      </div>
      <ChevronDown size={16} color={C.faint} style={{ transform: "rotate(-90deg)", flexShrink: 0 }} />
    </div>
  );
}

function FixosModal({ fixos, custos, mes, onLancar, onAdd, onUpdate, onRemove, onClose }) {
  const { ativos, faltam } = useMemo(() => fixosPendentes(fixos, custos, mes), [fixos, custos, mes]);
  const [aba, setAba] = useState("mes");
  // Sugestões (só leitura): itens que se repetem todo mês e ainda não são fixos. "Cadastrar" só preenche o formulário; você confirma em Adicionar.
  const sug = useSugestoes(custos, fixos);
  const [ignFx, setIgnFx] = useState(lerSugIgn);
  const sugFx = sug.recorrentes.filter(x => !ignFx.includes(x.key)).slice(0, 6);
  const ignorarFx = (k) => setIgnFx(l => { const n = [...l, k].slice(-200); try { localStorage.setItem(SUG_KEY, JSON.stringify(n)); } catch (e) { /* sem armazenamento: só não lembra */ } return n; });
  const cadastrarSug = (x) => {
    const n = normDesc(x.label);
    const ult = [...custos].filter(c => normDesc(c.descricao) === n).sort((a, b) => String(b.mes).localeCompare(String(a.mes)))[0];
    const dia = ult && ult.vencimento ? String(parseInt(ult.vencimento.slice(8, 10), 10) || "") : "";
    const fonte = ult && FONTES_FORM.includes(ult.fonte) ? ult.fonte : "Varia";
    setF({ id: null, descricao: x.label, dia, valor: "", valorPago: "", fonte, ativo: true });
  };
  const vazio = { id: null, descricao: "", dia: "", valor: "", valorPago: "", fonte: "Varia", ativo: true };
  const [f, setF] = useState(vazio);
  const [busy, setBusy] = useState(false);
  const lista = useMemo(() => [...fixos].sort(cmpFixos), [fixos]);
  const salvar = async (e) => {
    e.preventDefault();
    if (busy) return;
    const dia = parseInt(f.dia, 10);
    if (!f.descricao.trim() || !(dia >= 1 && dia <= 31)) { alert("Informe a descrição e o dia do mês (1 a 31)."); return; }
    let valor = null;
    if (String(f.valor).trim() !== "") {
      valor = parseValorBR(f.valor);
      if (!isValorValido(valor)) { alert("O valor precisa ser maior que zero (ou deixe em branco se varia)."); return; }
    }
    let valorPago = null;
    if (String(f.valorPago).trim() !== "") {
      valorPago = parseValorBR(f.valorPago);
      if (!isValorValido(valorPago)) { alert("O valor pago esperado precisa ser maior que zero (ou deixe em branco)."); return; }
    }
    const payload = { descricao: f.descricao.trim(), dia, valor, valorPago, fonte: f.fonte === "Varia" ? "" : f.fonte, ativo: f.ativo !== false };
    setBusy(true);
    try { if (f.id) await onUpdate(f.id, payload); else await onAdd(payload); setF(vazio); } finally { setBusy(false); }
  };
  const iniciais = async () => {
    if (busy) return;
    if (!(await confirmar(`Criar a lista inicial com ${FIXOS_INICIAIS.length} fixos? Você pode editar tudo depois.`, { okLabel: "Criar" }))) return;
    setBusy(true);
    try { for (const x of FIXOS_INICIAIS) await onAdd({ ...x, ativo: true }); } finally { setBusy(false); }
  };
  const mini = { border: `1px solid ${C.border}`, background: C.page, color: C.muted, borderRadius: 9, padding: "6px 10px", fontSize: 12, fontWeight: 700, cursor: "pointer" };
  return (
    <Modal title="Fixos do mês" onClose={onClose}>
      <div style={{ padding: "4px 0 24px" }}>
        <div style={{ display: "flex", gap: 8, marginBottom: 16 }}>
          {[["mes", `Para lançar (${faltam.length})`], ["lista", sugFx.length > 0 ? `Gerenciar lista · ${sugFx.length} ${sugFx.length === 1 ? "sugestão" : "sugestões"}` : "Gerenciar lista"]].map(([k, t]) => (
            <button key={k} type="button" onClick={() => setAba(k)} style={{ border: `1px solid ${aba === k ? C.emerald : C.border}`, background: aba === k ? C.emeraldSoft : C.page, color: aba === k ? C.emerald : C.muted, borderRadius: 10, padding: "8px 14px", fontSize: 13, fontWeight: 700, cursor: "pointer" }}>{t}</button>
          ))}
        </div>
        {aba === "mes" && (
          <div>
            {ativos.length === 0 ? (
              <div style={{ border: `1px dashed ${C.border}`, borderRadius: 14, padding: 18, color: C.muted, fontSize: 13.5 }}>
                <div style={{ marginBottom: 8 }}>A lista inicial já está pronta, é só criar com um toque:</div>
                <div style={{ fontSize: 12.5, color: C.faint, lineHeight: 1.6, marginBottom: 12 }}>{FIXOS_INICIAIS.map(x => x.descricao).join(" · ")}</div>
                <button type="button" onClick={iniciais} disabled={busy} style={{ ...addBtnStyle, opacity: busy ? 0.7 : 1 }}>Criar lista inicial</button>
              </div>
            ) : faltam.length === 0 ? (
              <div style={{ display: "flex", alignItems: "center", gap: 8, color: C.emerald, fontSize: 13.5, fontWeight: 600, padding: "12px 0" }}><Check size={16} strokeWidth={2} /> Todos os {ativos.length} fixos de {monthLabel(mes)} já estão lançados.</div>
            ) : faltam.map((f, i) => (
              <div key={f.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "10px 0", borderTop: i === 0 ? "none" : `1px solid ${C.border}` }}>
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ fontSize: 14, fontWeight: 700, color: C.ink }}>{f.descricao}</div>
                  <div style={{ fontSize: 11.5, color: C.faint }}>dia {f.dia} · {f.fonte || "fonte varia"}</div>
                </div>
                <div style={{ textAlign: "right" }}>
                  <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 13, fontWeight: 700, color: f.valor ? C.ink : C.faint }}>{f.valor ? fmtBRL(f.valor) : "valor varia"}</div>
                  {f.valorPago ? <div style={{ fontSize: 11, color: C.emerald }}>paga {fmtBRL(f.valorPago)}</div> : null}
                </div>
                <button type="button" onClick={() => onLancar(f, false)} style={{ border: `1px solid ${C.border}`, background: C.page, color: C.inkSoft, borderRadius: 10, padding: "8px 12px", fontSize: 12.5, fontWeight: 700, cursor: "pointer" }}>Lançar</button>
                <button type="button" onClick={() => onLancar(f, true)} style={{ border: `1px solid ${C.emerald}`, background: C.emeraldSoft, color: C.emerald, borderRadius: 10, padding: "8px 12px", fontSize: 12.5, fontWeight: 700, cursor: "pointer" }}>✓ Pago hoje</button>
              </div>
            ))}
          </div>
        )}
        {aba === "lista" && <div>
        {lista.length === 0 && (
          <div style={{ border: `1px dashed ${C.border}`, borderRadius: 14, padding: 18, textAlign: "center", color: C.muted, fontSize: 13.5, marginBottom: 16 }}>
            Nenhum fixo ainda.
            <div style={{ marginTop: 10 }}><button type="button" onClick={iniciais} disabled={busy} style={{ ...addBtnStyle, margin: "0 auto" }}>Criar lista inicial</button></div>
          </div>
        )}
        {lista.map(x => (
          <div key={x.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "10px 0", borderBottom: `1px solid ${C.border}`, opacity: x.ativo === false ? 0.5 : 1 }}>
            <div style={{ flex: 1, minWidth: 0 }}>
              <div style={{ fontSize: 14, fontWeight: 700, color: C.ink }}>{x.descricao}{x.ativo === false ? " · desativado" : ""}</div>
              <div style={{ fontSize: 11.5, color: C.faint }}>dia {x.dia} · {x.valor ? fmtBRL(x.valor) : "valor varia"}{x.valorPago ? ` (paga ${fmtBRL(x.valorPago)})` : ""} · {x.fonte || "fonte varia"}</div>
            </div>
            <button type="button" style={mini} onClick={() => setF({ id: x.id, descricao: x.descricao, dia: String(x.dia), valor: x.valor ? fmtValorInput(x.valor) : "", valorPago: x.valorPago ? fmtValorInput(x.valorPago) : "", fonte: x.fonte || "Varia", ativo: x.ativo !== false })}>Editar</button>
            <button type="button" style={mini} onClick={() => onUpdate(x.id, { ativo: x.ativo === false })}>{x.ativo === false ? "Ativar" : "Desativar"}</button>
            <button type="button" style={{ ...mini, color: C.coral }} onClick={async () => { if (await confirmar(`Excluir "${x.descricao}" da lista de fixos? Os custos já lançados não mudam.`, { perigo: true, okLabel: "Excluir" })) onRemove(x.id); }}>Excluir</button>
          </div>
        ))}
        {sugFx.length > 0 && (
          <div style={{ marginTop: 18 }}>
            <div style={{ fontSize: 12, fontWeight: 700, color: C.muted, textTransform: "uppercase", letterSpacing: 0.5 }}>Sugestões do app ({sugFx.length})</div>
            <div style={{ fontSize: 11.5, color: C.faint, margin: "2px 0 4px", lineHeight: 1.45 }}>Aparecem quase todo mês e ainda não estão nos Fixos. "Cadastrar" só preenche o formulário abaixo; nada é gravado até você tocar em Adicionar.</div>
            {sugFx.map(x => (
              <div key={x.key} style={{ display: "flex", alignItems: "center", gap: 8, padding: "8px 0", borderTop: `1px solid ${C.border}` }}>
                <div style={{ flex: 1, minWidth: 0 }}>
                  <div style={{ fontSize: 13.5, fontWeight: 600, color: C.ink, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{x.label}</div>
                  <div style={{ fontSize: 11.5, color: C.faint }}>em {x.n} dos últimos 4 meses · média {fmtBRL(x.media)}</div>
                </div>
                <button type="button" style={mini} onClick={() => cadastrarSug(x)}>Cadastrar</button>
                <button type="button" style={mini} onClick={() => ignorarFx(x.key)}>Ignorar</button>
              </div>
            ))}
          </div>
        )}
        <form onSubmit={salvar} style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginTop: 20 }}>
          <div style={{ gridColumn: "span 2", fontSize: 12, fontWeight: 700, color: C.muted, textTransform: "uppercase", letterSpacing: 0.5 }}>{f.id ? "Editar fixo" : "Novo fixo"}</div>
          <Field label="Descrição" span={2}><TextInput value={f.descricao} onChange={e => setF({ ...f, descricao: e.target.value })} /></Field>
          <Field label="Dia do vencimento"><TextInput type="text" inputMode="numeric" placeholder="1 a 31" value={f.dia} onChange={e => setF({ ...f, dia: e.target.value.replace(/\D/g, "").slice(0, 2) })} /></Field>
          <Field label="Valor previsto (vazio = varia)"><TextInput type="text" inputMode="decimal" placeholder="0,00" value={f.valor} onChange={e => setF({ ...f, valor: e.target.value })} /></Field>
          <Field label="Valor pago esperado (ex.: com desconto)"><TextInput type="text" inputMode="decimal" placeholder="0,00" value={f.valorPago} onChange={e => setF({ ...f, valorPago: e.target.value })} /></Field>
          <Field label="Fonte"><SelectInput options={["Varia", ...FONTES_FORM]} value={f.fonte} onChange={e => setF({ ...f, fonte: e.target.value })} /></Field>
          <div style={{ display: "flex", gap: 10, alignItems: "flex-end" }}>
            <button type="submit" disabled={busy} style={{ ...addBtnStyle, opacity: busy ? 0.7 : 1 }}><Check size={16} /> {f.id ? "Salvar" : "Adicionar"}</button>
            {f.id && <button type="button" style={mini} onClick={() => setF(vazio)}>Cancelar</button>}
          </div>
        </form>
        </div>}
      </div>
    </Modal>
  );
}

function RecorrentesReceitasModal({ lista, receitas, mes, erro, onAdd, onUpdate, onRemove, onClose }) {
  const vazio = { id: null, descricao: "", dia: "", valor: "", conta: "Conta Corrente", categoria: "" };
  const [f, setF] = useState(vazio);
  const [busy, setBusy] = useState(false);
  const ord = useMemo(() => [...lista].sort((a, b) => (Number(a.dia) || 0) - (Number(b.dia) || 0) || String(a.descricao || "").localeCompare(String(b.descricao || ""))), [lista]);
  // Lista inicial: a partir das receitas do mês anterior (mesmo título soma). Só cria quando você toca no botão.
  const base = useMemo(() => {
    const ant = shiftMonth(mes, -1);
    const m = new Map();
    receitas.filter(r => r.mes === ant && !ehDeposito(r)).forEach(r => {
      const t = (r.descricao || "").toUpperCase(); if (!t) return;
      const g = m.get(t) || { descricao: r.descricao, valor: 0, conta: r.contaDestino || "Conta Corrente", categoria: r.categoria || "", dia: 0 };
      g.valor += Number(r.valorRecebido ?? r.valorPrevisto ?? 0);
      const dd = Number(String(r.dataRecebimento || "").slice(8, 10)) || 0; if (dd > g.dia) g.dia = dd;
      m.set(t, g);
    });
    return [...m.values()].filter(g => g.valor > 0);
  }, [receitas, mes]);
  const criarBase = async () => {
    if (busy || base.length === 0) return;
    if (!(await confirmar(`Criar a lista com ${base.length} ${base.length === 1 ? "receita" : "receitas"} do mês anterior (${base.map(x => x.descricao).join(", ")})? Você edita tudo depois.`, { okLabel: "Criar" }))) return;
    setBusy(true);
    try { for (const g of base) await onAdd({ descricao: g.descricao, valor: Math.round(g.valor * 100) / 100, dia: g.dia || 1, conta: g.conta, categoria: g.categoria, ativo: true }); } finally { setBusy(false); }
  };
  const salvar = async (e) => {
    e.preventDefault();
    if (busy) return;
    const dia = parseInt(f.dia, 10);
    const valor = parseValorBR(f.valor);
    if (!f.descricao.trim() || !(dia >= 1 && dia <= 31) || !isValorValido(valor)) { alert("Informe a descrição, o dia do mês (1 a 31) e um valor maior que zero."); return; }
    const payload = { descricao: f.descricao.trim(), dia, valor, conta: f.conta, categoria: f.categoria.trim(), ativo: true };
    setBusy(true);
    try {
      if (f.id) { const { ativo, ...resto } = payload; await onUpdate(f.id, resto); } else await onAdd(payload);
      setF(vazio);
    } finally { setBusy(false); }
  };
  const mini = { border: `1px solid ${C.border}`, background: C.page, color: C.muted, borderRadius: 9, padding: "6px 10px", fontSize: 12, fontWeight: 700, cursor: "pointer" };
  return (
    <Modal title="Receitas recorrentes" onClose={onClose}>
      <div style={{ padding: "4px 0 24px" }}>
        <div style={{ fontSize: 12.5, color: C.faint, lineHeight: 1.5, marginBottom: 12 }}>
          Receitas que entram todo mês. O que ainda não foi lançado no mês vira "Esperada" (e entra na projeção de fechamento). Com a lista vazia, o app usa as receitas do mês anterior.
        </div>
        {erro && <div style={{ color: C.coral, fontSize: 12.5, marginBottom: 10 }}>Não consegui ler a lista (provavelmente falta liberar a coleção "recorrentesReceitas" no Firestore). O resto do app segue normal.</div>}
        {ord.length === 0 && (
          <div style={{ border: `1px dashed ${C.border}`, borderRadius: 14, padding: 18, textAlign: "center", color: C.muted, fontSize: 13.5, marginBottom: 16 }}>
            Nenhuma receita recorrente ainda.
            {base.length > 0 && <div style={{ marginTop: 10 }}><button type="button" onClick={criarBase} disabled={busy} style={{ ...addBtnStyle, margin: "0 auto", opacity: busy ? 0.7 : 1 }}>Criar a partir do mês anterior ({base.length} {base.length === 1 ? "receita" : "receitas"})</button></div>}
          </div>
        )}
        {ord.map(x => (
          <div key={x.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "10px 0", borderBottom: `1px solid ${C.border}`, opacity: x.ativo === false ? 0.5 : 1 }}>
            <div style={{ flex: 1, minWidth: 0 }}>
              <div style={{ fontSize: 14, fontWeight: 700, color: C.ink }}>{tituloBonito(x.descricao)}{x.ativo === false ? " · desativada" : ""}</div>
              <div style={{ fontSize: 11.5, color: C.faint }}>dia {x.dia} · {fmtBRL(x.valor)} · {x.conta || "conta varia"}</div>
            </div>
            <button type="button" style={mini} onClick={() => setF({ id: x.id, descricao: x.descricao, dia: String(x.dia), valor: fmtValorInput(x.valor), conta: x.conta || "Conta Corrente", categoria: x.categoria || "" })}>Editar</button>
            <button type="button" style={mini} onClick={() => onUpdate(x.id, { ativo: x.ativo === false })}>{x.ativo === false ? "Ativar" : "Desativar"}</button>
            <button type="button" style={{ ...mini, color: C.coral }} onClick={async () => { if (await confirmar(`Excluir "${x.descricao}" da lista de recorrentes? As receitas já lançadas não mudam.`, { perigo: true, okLabel: "Excluir" })) onRemove(x.id); }}>Excluir</button>
          </div>
        ))}
        <form onSubmit={salvar} style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginTop: 20 }}>
          <div style={{ gridColumn: "span 2", fontSize: 12, fontWeight: 700, color: C.muted, textTransform: "uppercase", letterSpacing: 0.5 }}>{f.id ? "Editar receita recorrente" : "Nova receita recorrente"}</div>
          <Field label="Descrição" span={2}><TextInput value={f.descricao} onChange={e => setF({ ...f, descricao: e.target.value })} /></Field>
          <Field label="Dia do recebimento"><TextInput type="text" inputMode="numeric" placeholder="1 a 31" value={f.dia} onChange={e => setF({ ...f, dia: e.target.value.replace(/\D/g, "").slice(0, 2) })} /></Field>
          <Field label="Valor previsto (R$)"><TextInput type="text" inputMode="decimal" placeholder="0,00" value={f.valor} onChange={e => setF({ ...f, valor: e.target.value })} /></Field>
          <Field label="Conta de destino"><SelectInput options={opcoesFonte(f.conta)} value={f.conta} onChange={e => setF({ ...f, conta: e.target.value })} /></Field>
          <Field label="Categoria (opcional)"><TextInput value={f.categoria} onChange={e => setF({ ...f, categoria: e.target.value })} /></Field>
          <div style={{ display: "flex", gap: 10, alignItems: "flex-end" }}>
            <button type="submit" disabled={busy} style={{ ...addBtnStyle, opacity: busy ? 0.7 : 1 }}><Check size={16} /> {f.id ? "Salvar" : "Adicionar"}</button>
            {f.id && <button type="button" style={mini} onClick={() => setF(vazio)}>Cancelar</button>}
          </div>
        </form>
      </div>
    </Modal>
  );
}

const rotuloK = (v) => v >= 1000 ? (v / 1000).toFixed(1).replace(".", ",") + "k" : String(Math.round(v));
function ProximoVencLed({ info, onOpen, entrada = false }) {
  const { item, texto, cor, nAbertos, faltaPagar } = info;
  return (
    <div className="tap in" onClick={() => onOpen(item.orig || item)} style={{
      display: "flex", alignItems: "center", gap: 12, background: C.card, boxShadow: shadowSm, borderRadius: 16,
      padding: "13px 16px", marginBottom: 16, cursor: "pointer"
    }}>
      <span style={{ width: 11, height: 11, borderRadius: 6, background: cor, boxShadow: `0 0 10px ${cor}`, flexShrink: 0 }} />
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ fontSize: 10.5, fontWeight: 700, color: C.muted, textTransform: "uppercase", letterSpacing: 0.5 }}>{entrada ? "Próximo a receber" : "Próximo vencimento"}</div>
        <div style={{ fontSize: 14, fontWeight: 700, color: C.ink, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
          {item.descricao}{item.vencimento ? ` · ${fmtDate(item.vencimento)}` : ""}
        </div>
        <div style={{ fontSize: 11, color: C.faint, marginTop: 4 }}>
          {nAbertos > 1 ? `${nAbertos} ${entrada ? "a receber" : "a pagar"} neste mês` : `Último ${entrada ? "a receber" : "a pagar"} neste mês`}
        </div>
      </div>
      <div style={{ textAlign: "right", flexShrink: 0 }}>
        <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontWeight: 700, fontSize: 14, color: C.ink }}>{fmtBRL(item.valorPrevisto)}</div>
        <div style={{ fontSize: 11.5, fontWeight: 700, color: cor }}>{entrada ? texto.replace("Atrasado", "Atrasada") : texto}</div>
      </div>
    </div>
  );
}

function PixMesCard({ pix, mesLabel, hidden, onVerTodos = null }) {
  const { n, total, nPend, totalPend, itens } = pix;
  // Soma por dia do mês (só dias com PIX), em ordem cronológica.
  const porDia = Object.entries(itens.reduce((m, c) => { const d = String(c.dataPagamento || "").slice(8, 10); if (d) m[d] = (m[d] || 0) + Number(c.valorPago || 0); return m; }, {}))
    .sort((x, y) => Number(x[0]) - Number(y[0])).map(([d, v]) => ({ dia: String(Number(d)), v }));
  return (
    <div className="in" style={{ background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: 16, flex: 1 }}>
      <TituloCard Icone={IcoRaio} direita={mesLabel} mb={8}>PIX do mês</TituloCard>
      {n === 0 && nPend === 0 ? (
        <div style={{ fontSize: 13, color: C.muted, padding: "10px 0 4px" }}>Nenhum PIX registrado neste mês.</div>
      ) : (
        <>
          <div style={{ display: "flex", alignItems: "baseline", gap: 10, flexWrap: "wrap", margin: "10px 0 8px" }}>
            <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontWeight: 700, fontSize: 22, color: C.ink }}>{hidden ? "•••" : fmtBRL(total)}</span>
            <span style={{ fontSize: 12.5, color: C.muted, fontWeight: 600 }}>{n} {n === 1 ? "PIX pago" : "PIX pagos"}</span>
          </div>
          <div style={{ fontSize: 11, color: C.faint, marginBottom: itens.length ? 20 : 0 }}>
            Só os lançados com fonte PIX; já somados na Conta Corrente.
            {nPend > 0 && !hidden ? ` Mais ${nPend} a pagar (${fmtBRL(totalPend)}).` : ""}
          </div>
          {itens.slice(0, 7).map(c => (
            <div key={c.id} style={{ display: "flex", justifyContent: "space-between", gap: 10, fontSize: 12.5, padding: "8px 0", borderTop: `1px solid ${C.border}` }}>
              <span style={{ color: C.ink, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                {c.descricao}<span style={{ color: C.faint }}> · {fmtDate(c.dataPagamento)}</span>
              </span>
              <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.muted, flexShrink: 0 }}>{hidden ? "•••" : fmtBRL(c.valorPago)}</span>
            </div>
          ))}
          {itens.length > 7 && (onVerTodos
            ? <button type="button" className="tap" onClick={onVerTodos} style={{ border: "none", background: "transparent", cursor: "pointer", fontFamily: "inherit", fontSize: 11.5, fontWeight: 700, color: C.emerald, padding: "8px 0 2px" }}>+{itens.length - 7} mais · ver todos em Custos ›</button>
            : <div style={{ fontSize: 11, color: C.faint, paddingTop: 6 }}>+{itens.length - 7} mais</div>)}
          {porDia.length >= 2 && (
            <div style={{ marginTop: 18, paddingTop: 14, borderTop: `1px solid ${C.border}` }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 8, marginBottom: 6 }}>
                <span style={{ fontSize: 10.5, fontWeight: 700, color: C.faint, textTransform: "uppercase", letterSpacing: 0.5 }}>PIX por dia</span>
                <span style={{ fontSize: 11.5, color: C.muted }}>média por PIX <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.ink, fontWeight: 700 }}>{hidden ? "•••" : fmtBRL(total / (n || 1))}</span></span>
              </div>
              <div style={{ width: "100%", height: 96 }}>
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={porDia} margin={{ top: 14, right: 4, left: 4, bottom: 0 }}>
                    <XAxis dataKey="dia" tick={{ fontSize: 10.5, fill: C.faint }} axisLine={{ stroke: C.border }} tickLine={false} />
                    <Bar dataKey="v" fill={fonteColor("PIX")} radius={[4, 4, 0, 0]} maxBarSize={28} isAnimationActive={false}>
                      {!hidden && <LabelList dataKey="v" position="top" formatter={(v) => (v >= 1000 ? `${(v / 1000).toFixed(1).replace(".", ",")}k` : Math.round(v))} style={{ fontSize: 10, fill: C.muted }} />}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>
          )}
        </>
      )}
    </div>
  );
}

// "ALUGUEL APTO 1" → "Aluguel Apto 1" (siglas curtas como "BC" ficam como estão).
// Siglas de 1–2 letras (BC, CC) ficam em maiúsculas; o resto vira "Título".
const PEQUENAS_PT = new Set(["de", "da", "do", "das", "dos", "e", "em", "a", "o", "as", "os", "no", "na", "ao", "um"]);
const SIGLAS_PT = new Set(["ipva", "iptu", "cpf", "cnpj", "inss", "irpf", "fgts", "cnh", "pix", "ted", "doc", "mei", "tv", "rg", "psi"]);
const tituloCaso = (v) => String(v).toLowerCase().replace(/(^|\s)(\S+)/g, (m, sp, w, pos) => sp + (((w.length <= 2 && !PEQUENAS_PT.has(w) && /^[a-zà-ú]+$/.test(w)) || SIGLAS_PT.has(w)) ? w.toUpperCase() : (PEQUENAS_PT.has(w) && pos > 0) ? w : w.charAt(0).toUpperCase() + w.slice(1)));
const tituloBonito = (v) => { if (typeof v !== "string") return v; const t = (v === v.toUpperCase() && /[A-ZÀ-Ú]{3}/.test(v)) ? tituloCaso(v) : v; return t.replace(/\bBc\b/g, "BC"); };

function TooltipPT({ active, payload, label }) {
  if (!active || !payload || payload.length === 0) return null;
  const curto = (n) => String(n).replace("Conta Salário", "CS").replace("Conta Corrente", "CC");
  return (
    <div style={{ background: C.card, boxShadow: shadowMd, border: `1px solid ${C.border}`, borderRadius: 12, padding: "9px 12px", fontSize: 12.5, color: C.ink }}>
      <div style={{ fontSize: 11, color: C.muted, fontWeight: 700, marginBottom: 6 }}>{label}</div>
      {payload.filter(p => p.value != null).map(p => (
        <div key={p.dataKey} style={{ display: "flex", alignItems: "center", gap: 7, padding: "1px 0" }}>
          <span style={{ width: 8, height: 8, borderRadius: 2, background: p.stroke || p.color || p.fill }} />
          <span style={{ color: C.muted }}>{curto(p.name || p.dataKey)}</span>
          <span style={{ marginLeft: "auto", paddingLeft: 12, fontFamily: "'IBM Plex Mono', monospace", fontWeight: 700 }}>{fmtBRL(p.value)}</span>
        </div>
      ))}
    </div>
  );
}

// Números-chave no topo de cada aba das Análises.
function TilesAnalise({ itens, hidden }) {
  return (
    <div className="tilesAn" style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 10, marginBottom: 14 }}>
      {itens.map(t => (
        <div key={t.rotulo} style={{ background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: "14px 16px", minWidth: 0 }}>
          <div style={{ fontSize: 10.5, fontWeight: 700, color: C.muted, textTransform: "uppercase", letterSpacing: 0.5 }}>{t.rotulo}</div>
          <div style={{ fontFamily: "'Fraunces', serif", fontWeight: 700, fontSize: 22, letterSpacing: -0.4, color: t.cor || C.ink, marginTop: 6, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", fontVariantNumeric: "tabular-nums" }}>{hidden && t.mask ? "•••" : tituloBonito(t.valor)}</div>
          {t.sub && <div style={{ fontSize: 11, color: C.faint, marginTop: 3, lineHeight: 1.4, whiteSpace: "pre-line", overflowWrap: "anywhere" }}>{hidden && t.mask ? "•••" : t.sub}</div>}
        </div>
      ))}
    </div>
  );
}

// Cartão de abertura das abas (Custos, Receitas, Anual, Tarefas): título, número principal, ação e navegação de mês.
function TabHero({ titulo, mesLabel, onLabelClick, destaque, pct = null, pctLabel = null, chips = null, aposChips = null, faixa = null, lateral = null, rodapeExtra = null, rodapeTexto = null, rodapeCor = "#B8C2E8", acao, onPrev, onNext, prevOff = false, nextOff = false }) {
  const navBtn = (off) => ({ width: 34, height: 34, borderRadius: 11, border: "1px solid rgba(255,255,255,0.14)", background: "rgba(255,255,255,0.06)", color: off ? "#5C6485" : "#D5DBF5", cursor: off ? "default" : "pointer", fontSize: 18, lineHeight: 1, display: "flex", alignItems: "center", justifyContent: "center" });
  const chipSt = (cor, clicavel) => ({ fontSize: 12, fontWeight: 700, padding: "4px 11px", borderRadius: 999, background: "rgba(255,255,255,0.07)", border: "1px solid rgba(255,255,255,0.12)", color: cor || "#D5DBF5", cursor: clicavel ? "pointer" : "default", fontFamily: "inherit", textTransform: "uppercase", letterSpacing: 0.3 });
  return (
    <div className="in" style={{
      position: "relative", display: "flex", flexDirection: "column", minHeight: 356, borderRadius: 24, padding: "20px 22px", marginBottom: 20, border: "3px solid transparent",
      background: "linear-gradient(150deg, #0B0F1F 0%, #101632 60%, #0F3D33 100%) padding-box, linear-gradient(135deg, #00E0A8, #9AA5D1) border-box",
      boxShadow: "0 14px 34px rgba(11,15,31,0.28), 0 4px 12px rgba(11,15,31,0.18)"
    }}>
      <div style={{ position: "absolute", inset: 0, overflow: "hidden", borderRadius: "inherit", pointerEvents: "none" }}>
        <div style={{ position: "absolute", top: -70, right: -60, width: 200, height: 200, borderRadius: "50%", background: `radial-gradient(circle, ${C.emeraldGlow} 0%, transparent 70%)` }} />
      </div>
      <div style={{ position: "relative", display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 12 }}>
        <div style={{ minWidth: 0 }}>
          <div style={{ fontSize: 12.5, color: "#B8C2E8", fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.6 }}>{titulo}</div>
          {destaque && (
            <>
              <div style={{ fontSize: 11.5, color: "#8B93B5", fontWeight: 600, marginTop: 12 }}>{destaque.rotulo}</div>
              <div style={{ fontFamily: "'Fraunces', serif", fontWeight: 700, fontSize: "clamp(30px, 8vw, 40px)", letterSpacing: -1, lineHeight: 1.05, color: destaque.cor || "#F3F5FA", fontVariantNumeric: "tabular-nums", marginTop: 2 }}>{destaque.valor}</div>
              {destaque.sub && <div style={{ fontSize: 12, color: "#8B93B5", marginTop: 6 }}>{typeof destaque.sub === "string" && destaque.sub.includes(" · ") && !destaque.sub.includes("\n") ? destaque.sub.split(" · ").map((parte, i) => <React.Fragment key={i}>{i > 0 && " · "}<span style={parte.length <= 34 ? { display: "inline-block", whiteSpace: "nowrap" } : undefined}>{parte}</span></React.Fragment>) : destaque.sub}</div>}
            </>
          )}
        </div>
        {acao && (
          <button className="tap" onClick={acao.onClick} style={{ flexShrink: 0, height: 38, borderRadius: 12, border: "none", background: "#00E0A8", color: "#04201A", fontWeight: 700, fontSize: 13, padding: "0 14px", display: "flex", alignItems: "center", gap: 6, cursor: "pointer" }}>
            <Plus size={16} strokeWidth={2} /> {acao.label}
          </button>
        )}
      </div>
      {chips && chips.length > 0 && (
        <div className={lateral ? "heroEsq" : undefined} style={{ position: "relative", display: "flex", flexWrap: "wrap", gap: 8, marginTop: 14 }}>
          {chips.map((c, i) => c.onClick
            ? <button key={i} type="button" className="tap" onClick={c.onClick} title={c.title} style={chipSt(c.cor, true)}>{c.t}</button>
            : <span key={i} title={c.title} style={chipSt(c.cor, false)}>{c.t}</span>)}
        </div>
      )}
      {aposChips && <div className={lateral ? "heroEsq" : undefined} style={{ position: "relative", marginTop: 12 }}>{aposChips}</div>}
      {lateral && <div className="heroLateral">{lateral}</div>}
      {pct !== null && (
        <div style={{ position: "relative", marginTop: 16 }}>
          <div style={{ height: 6, borderRadius: 3, background: "rgba(255,255,255,0.1)", overflow: "hidden" }}>
            <div style={{ width: `${Math.max(0, Math.min(100, pct))}%`, height: "100%", borderRadius: 3, background: "linear-gradient(90deg, #00E0A8, #22D3EE)" }} />
          </div>
          {pctLabel && <div style={{ fontSize: 11, color: "#8B93B5", fontWeight: 600, marginTop: 6, textAlign: "right" }}>{pctLabel}</div>}
        </div>
      )}
      {faixa && <div style={{ position: "relative", marginTop: 16 }}>{faixa}</div>}
      {(onPrev || rodapeTexto || rodapeExtra) && (
        <div style={{ position: "relative", marginTop: "auto", paddingTop: 16, display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 10 }}>
          {onPrev ? (
            <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
              <button type="button" onClick={prevOff ? undefined : onPrev} style={navBtn(prevOff)} aria-label="Anterior">‹</button>
              {onLabelClick
                ? <button type="button" className="tap" onClick={onLabelClick} aria-label="Escolher mês" style={{ border: "none", background: "transparent", cursor: "pointer", fontFamily: "inherit", fontSize: 13.5, fontWeight: 700, color: "#F3F5FA", minWidth: 118, display: "flex", alignItems: "center", justifyContent: "center", gap: 5 }}>{mesLabel}<ChevronDown size={14} color="#8B93B5" /></button>
                : <span style={{ fontSize: 13.5, fontWeight: 700, color: "#F3F5FA", minWidth: 118, textAlign: "center" }}>{mesLabel}</span>}
              <button type="button" onClick={nextOff ? undefined : onNext} style={navBtn(nextOff)} aria-label="Próximo">›</button>
            </div>
          ) : (
            <div style={{ fontSize: 12.5, color: rodapeCor, fontWeight: 600, minWidth: 0, flex: 1, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{rodapeTexto}</div>
          )}
          {rodapeExtra}
        </div>
      )}
    </div>
  );
}

function BarraEmpilhada({ dados, corDe, hidden, nota, totalLabel = "Total", altura = 40, espaco = 8, rosca = false, tamanho = 190 }) {
  const total = dados.reduce((t, d) => t + d.value, 0) || 1;
  if (rosca) {
    return (
      <div>
        <div style={{ display: "flex", justifyContent: "center", marginBottom: 8 }}>
          <div style={{ width: tamanho, maxWidth: "100%", aspectRatio: "1 / 1", position: "relative" }}>
            <DonutTotal total={dados.reduce((t, d) => t + d.value, 0)} hidden={hidden} grande={tamanho > 220} />
            <ResponsiveContainer width="100%" height="100%">
              <PieChart>
                <Pie stroke="none" data={dados} dataKey="value" nameKey="name" innerRadius="61%" outerRadius="97%" paddingAngle={dados.length > 1 ? 2 : 0}>
                  {dados.map(d => <Cell key={d.name} fill={corDe(d.name)} />)}
                </Pie>
                <Tooltip separator=": " formatter={(v) => fmtBRL(v)} contentStyle={{ borderRadius: 10, border: "none", background: C.card, boxShadow: shadowMd, fontSize: 12, color: C.ink }} itemStyle={{ color: C.ink }} labelStyle={{ color: C.muted }} />
              </PieChart>
            </ResponsiveContainer>
          </div>
        </div>
        {totalLabel !== "Total" && <div style={{ textAlign: "center", fontSize: 10.5, fontWeight: 700, color: C.faint, textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 14 }}>{totalLabel}</div>}
        <div style={{ display: "flex", flexDirection: "column", gap: espaco }}>
          {dados.map(d => (
            <div key={d.name} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12.5 }}>
              <span style={{ width: 9, height: 9, borderRadius: 3, background: corDe(d.name), flexShrink: 0 }} />
              <span style={{ color: C.ink, flex: 1, minWidth: 0, lineHeight: 1.25, overflow: "hidden", textOverflow: "ellipsis" }}>{tituloBonito(d.name)}</span>
              <span style={{ fontSize: 10.5, color: C.faint, minWidth: 28, textAlign: "right" }}>{pctDe(d.value, dados)}</span>
              <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.muted, fontSize: 12 }}>{hidden ? "•••" : fmtBRL(d.value)}</span>
            </div>
          ))}
        </div>
        {nota && <div style={{ fontSize: 10.5, color: C.faint, marginTop: 12 }}>{nota}</div>}
      </div>
    );
  }
  return (
    <div>
      <div style={{ display: "flex", height: altura, borderRadius: 12, overflow: "hidden", gap: 2, marginBottom: 16 }}>
        {dados.map(d => (
          <div key={d.name} title={d.name} style={{ width: `${(d.value / total) * 100}%`, minWidth: 3, background: corDe(d.name), position: "relative", overflow: "hidden" }}>
            {d.pend > 0 && d.value > 0 && <div style={{ position: "absolute", right: 0, top: 0, bottom: 0, width: `${Math.min(100, (d.pend / d.value) * 100)}%`, background: "repeating-linear-gradient(135deg, rgba(10,14,28,0.55) 0 4px, transparent 4px 8px)" }} />}
          </div>
        ))}
      </div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 12 }}>
        <span style={{ fontSize: 11, fontWeight: 700, color: C.faint, textTransform: "uppercase", letterSpacing: 0.5 }}>{totalLabel}</span>
        <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 14, fontWeight: 700, color: C.ink }}>{hidden ? "•••" : fmtBRL(total)}</span>
      </div>
      <div style={{ display: "flex", flexDirection: "column", gap: espaco }}>
        {dados.map(d => (
          <div key={d.name} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 12.5 }}>
            <span style={{ width: 9, height: 9, borderRadius: 3, background: corDe(d.name), flexShrink: 0 }} />
            <span style={{ color: C.ink, flex: 1, minWidth: 0, lineHeight: 1.25, overflow: "hidden", textOverflow: "ellipsis" }}>{tituloBonito(d.name)}</span>
            <span style={{ fontSize: 10.5, color: C.faint, minWidth: 28, textAlign: "right" }}>{pctDe(d.value, dados)}</span>
            <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.muted, fontSize: 12 }}>{hidden ? "•••" : fmtBRL(d.value)}</span>
          </div>
        ))}
      </div>
      {dados.some(d => d.pend > 0) && <div style={{ fontSize: 10.5, color: C.faint, marginTop: 12 }}>Listrado = ainda a pagar</div>}
      {nota && <div style={{ fontSize: 10.5, color: C.faint, marginTop: 12 }}>{nota}</div>}
    </div>
  );
}

// Régua dos próximos 14 dias (hero de Tarefas): um ponto em cada dia que tem tarefa em aberto com prazo.
function ReguaDias({ dias }) {
  return (
    <div style={{ display: "flex", gap: 4 }} aria-label="Próximos 14 dias com prazos de tarefas">
      {dias.map(d => (
        <div key={d.iso} style={{ flex: 1, minWidth: 0, textAlign: "center", padding: "5px 0 6px", borderRadius: 9, background: d.hoje ? "rgba(0,224,168,0.14)" : "rgba(255,255,255,0.04)", border: d.hoje ? "1px solid rgba(0,224,168,0.5)" : "1px solid transparent" }}>
          <div style={{ fontSize: 9, fontWeight: 700, color: "#8B93B5", letterSpacing: 0.3 }}>{d.dow}</div>
          <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 11.5, fontWeight: 700, color: d.hoje ? "#4FE8BE" : "#D5DBF5", lineHeight: 1.3 }}>{d.dia}</div>
          <div style={{ height: 8, display: "flex", alignItems: "center", justifyContent: "center" }}>
            {d.atr > 0 && <span title="Atrasada(s) recente(s)" style={{ width: d.atr > 1 ? 12 : 7, height: 7, borderRadius: 4, background: "#FF8A76", marginRight: d.n > 0 ? 3 : 0 }} />}
            {d.n > 0 && <span style={{ width: d.n > 1 ? 12 : 7, height: 7, borderRadius: 4, background: "#FFC53D" }} />}
          </div>
        </div>
      ))}
    </div>
  );
}

// Linha que aceita "deslizar para a direita" para executar a ação principal (Pagar, Lançar, Concluir).
// Só o gesto horizontal conta (a rolagem vertical segue normal), ignora a borda esquerda da tela (voltar do iPad)
// e a ação passa pelas mesmas confirmações do botão.
function SwipeRow({ onAcionar = null, rotulo = "", onClick = null, borderBottom = "none", children }) {
  const [dx, setDx] = useState(0);
  const ref = useRef({ x: 0, y: 0, modo: null, moveu: false });
  const LIMITE = 84;
  const iniciar = (e) => { const t = e.touches[0]; ref.current = { x: t.clientX, y: t.clientY, modo: (!onAcionar || t.clientX < 28) ? "ignora" : null, moveu: false }; };
  const mover = (e) => {
    const r = ref.current;
    if (r.modo === "ignora" || r.modo === "vertical") return;
    const t = e.touches[0]; const ddx = t.clientX - r.x; const ddy = t.clientY - r.y;
    if (!r.modo) {
      if (Math.abs(ddy) > 10 && Math.abs(ddy) > Math.abs(ddx)) { r.modo = "vertical"; return; }
      if (ddx > 12 && ddx > Math.abs(ddy) * 1.5) r.modo = "horizontal"; else return;
    }
    r.moveu = true;
    setDx(Math.max(0, Math.min(ddx, 130)));
  };
  const soltar = () => {
    const r = ref.current;
    const ok = r.modo === "horizontal" && dx >= LIMITE;
    r.modo = null;
    setDx(0);
    if (ok && onAcionar) onAcionar();
  };
  const cancelar = () => { ref.current.modo = null; setDx(0); };
  const clicar = (e) => { if (ref.current.moveu) { ref.current.moveu = false; return; } if (onClick) onClick(e); };
  return (
    <div style={{ position: "relative", overflow: "hidden", borderBottom, touchAction: "pan-y" }}>
      <div aria-hidden="true" style={{ position: "absolute", inset: 0, display: "flex", alignItems: "center", paddingLeft: 14, background: C.emeraldSoft, color: C.emerald, fontSize: 12, fontWeight: 800, letterSpacing: 0.5, textTransform: "uppercase", opacity: Math.min(1, dx / 50), pointerEvents: "none" }}>
        {dx >= LIMITE ? "Solte ✓" : `${rotulo} ›`}
      </div>
      <div className="tap" onClick={clicar} onTouchStart={iniciar} onTouchMove={mover} onTouchEnd={soltar} onTouchCancel={cancelar}
        style={{ position: "relative", background: C.card, transform: dx > 0 ? `translateX(${dx}px)` : "none", transition: dx === 0 ? "transform .2s ease" : "none", display: "flex", alignItems: "center", gap: 12, padding: "9px 0", cursor: "pointer" }}>
        {children}
      </div>
    </div>
  );
}

function ProximosDiasCard({ itens, onOpenItem, onAcao, onSecundaria = null, hidden, central = false, grupoUnico = null, vazioTexto = null }) {
  const [aberto, setAberto] = useState(false);
  const limite = central ? 999 : 3;
  const vis = aberto ? itens : itens.slice(0, limite);
  const cor = (t) => t === "Fixo" ? C.amber : t === "Tarefa" ? C.emerald : C.lavender;
  const fimSemana = (7 - new Date().getDay()) % 7; // dias até o domingo (semana do calendário)
  const grupoDe = (it) => { if (grupoUnico) return grupoUnico; const d = diasAteVenc(it.data); return d < 0 ? (central ? "Atrasados" : "Já venceu") : d === 0 ? "Hoje" : d === 1 ? "Amanhã" : d <= fimSemana ? "Esta semana" : d <= fimSemana + 7 ? "Próxima semana" : "Depois"; };
  return (
    <div className={central ? undefined : "in"} style={central ? { padding: 0 } : { background: C.card, boxShadow: shadowSm, borderRadius: 18, padding: "16px 18px", marginBottom: 20 }}>
      {!central && <div className={itens.length > limite ? "tap" : undefined} onClick={itens.length > limite ? () => setAberto(a => !a) : undefined} style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: itens.length ? 10 : 6, cursor: itens.length > limite ? "pointer" : "default" }}>
        <Calendar size={16} color={C.lavender} />
        <span style={{ fontWeight: 700, fontSize: 13, color: C.ink, textTransform: "uppercase", letterSpacing: 0.4 }}>Próximos dias</span>
        <span style={{ fontSize: 11, color: C.muted }}>· 30 dias</span>
        {itens.length > 0 && <span style={{ fontSize: 11, fontWeight: 700, color: C.muted, background: C.border, borderRadius: 10, padding: "1px 8px" }}>{itens.length}</span>}
        {itens.length > limite && <ChevronDown size={18} color={C.muted} style={{ marginLeft: "auto", transform: aberto ? "rotate(180deg)" : "none", transition: "transform .2s ease" }} />}
      </div>}
      {itens.length === 0 ? (
        <div style={{ fontSize: 12.5, color: C.muted }}>{central ? (vazioTexto || "Nada atrasado nem agendado pelos próximos 14 dias. Tudo em dia ✓") : "Nada a lançar nem agendado pelos próximos dias."}</div>
      ) : (
        <div style={{ display: "flex", flexDirection: "column" }}>
          {vis.map((it, i) => (
            <React.Fragment key={it.id}>
            {!grupoUnico && (i === 0 || grupoDe(vis[i - 1]) !== grupoDe(it)) && (
              <div style={{ fontSize: 10.5, fontWeight: 700, color: grupoDe(it) === "Atrasados" && !grupoUnico ? C.coral : C.faint, textTransform: "uppercase", letterSpacing: 0.6, padding: i === 0 ? "0 0 4px" : "12px 0 4px" }}>{grupoDe(it)}</div>
            )}
            <SwipeRow onAcionar={fase(2) && onAcao ? () => onAcao(it) : null} rotulo={it.tipo === "Fixo" ? "Lançar" : it.tipo === "Custo" ? "Pagar" : "Concluir"} onClick={() => onOpenItem && onOpenItem(it)}
              borderBottom={i < vis.length - 1 ? `1px solid ${C.border}` : "none"}>
              <div className="pdRow" style={{ display: "flex", alignItems: "center", gap: 12, flex: 1, minWidth: 0 }}>
              <div style={{ width: 46, flexShrink: 0, textAlign: "center", borderRadius: 10, background: C.border, padding: "5px 0" }}>
                <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 15, fontWeight: 700, color: C.ink, lineHeight: 1.1 }}>{String(it.data).slice(8, 10)}</div>
                <div style={{ fontSize: 9.5, fontWeight: 700, color: C.muted, textTransform: "uppercase", letterSpacing: 0.4 }}>{MESES_ABR[Number(String(it.data).slice(5, 7)) - 1]}</div>
              </div>
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontSize: 13, fontWeight: 600, color: C.ink, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{tituloBonito(it.label)}</div>
                <div style={{ fontSize: 11.5, color: it.atrasado && !grupoUnico ? C.coral : C.faint, marginTop: 4 }}>
                  <span style={{ color: cor(it.tipo), fontWeight: 700 }}>{it.tipo}</span> · {it.sub}
                </div>
              </div>
              {it.valor ? <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 12, color: C.muted, flexShrink: 0, minWidth: 74, textAlign: "right" }}>{hidden ? "•••" : fmtBRL(it.valor)}{it.estimado && <span style={{ display: "block", fontFamily: "'Inter', sans-serif", fontSize: 10, color: C.faint, marginTop: 2 }}>valor estimado</span>}</span> : (it.tipo === "Fixo" || (it.tipo === "Custo" && it.valor === 0)) ? <span style={{ fontSize: 11, color: C.faint, flexShrink: 0, minWidth: 74, textAlign: "right" }}>sem valor</span> : <span style={{ flexShrink: 0, minWidth: 74 }} />}
              <div className="pdBtns">
              {onAcao && (
                <button type="button" onClick={(e) => { e.stopPropagation(); onAcao(it); }}
                  style={{ flexShrink: 0, width: 74, height: 28, borderRadius: 14, border: `1px solid ${grupoUnico ? C.border : C.emerald}`, background: grupoUnico ? "transparent" : C.emeraldSoft, color: grupoUnico ? C.inkSoft : C.emerald, cursor: "pointer", fontSize: 11.5, fontWeight: 700, padding: 0 }}>
                  {it.tipo === "Fixo" ? "Lançar" : it.tipo === "Custo" ? "Pagar" : "Concluir"}
                </button>
              )}
              {onSecundaria && (it.tipo === "Fixo" || it.tipo === "Tarefa" ? (
                <button type="button" className="tap" onClick={(e) => { e.stopPropagation(); onSecundaria(it); }}
                  style={{ flexShrink: 0, width: 76, height: 28, borderRadius: 14, border: `1px solid ${C.border}`, background: "transparent", color: C.muted, cursor: "pointer", fontSize: 11.5, fontWeight: 700, padding: 0, fontFamily: "inherit" }}>
                  {it.tipo === "Fixo" ? "Dispensar" : "Excluir"}
                </button>
              ) : <span style={{ flexShrink: 0, width: 76 }} />)}
              </div>
              </div>
            </SwipeRow>
            </React.Fragment>
          ))}
        </div>
      )}
      {itens.length > limite && (
        <button type="button" className="tap" onClick={() => setAberto(a => !a)} style={{ marginTop: 8, minHeight: 36, border: `1px solid ${C.border}`, borderRadius: 18, background: "transparent", color: C.inkSoft, cursor: "pointer", fontSize: 12, fontWeight: 700, padding: "4px 14px", fontFamily: "inherit" }}>
          {aberto ? "Ver menos" : `+${itens.length - limite} mais`}
        </button>
      )}
    </div>
  );
}

// Central de avisos: atrasados e o que vence nos próximos 14 dias (+ tarefas paradas há muito tempo, recolhidas).
// Fica no nível do App para abrir por cima de qualquer aba, sem trocar de aba.
function CentralAvisosModal({ central, limites = [], fechamento = null, onVerFechamento = () => {}, onDispensarFechamento = () => {}, sugestoes = null, hidden = false, onClose, onNavigate, onConcluirDemanda, onExcluirDemanda }) {
  // Lembra, neste aparelho, se "Paradas" e "Sugestões" ficaram abertas.
  const lerFlag = (k) => { try { return localStorage.getItem(k) === "1"; } catch (e) { return false; } };
  const gravarFlag = (k, v) => { try { localStorage.setItem(k, v ? "1" : "0"); } catch (e) { /* sem armazenamento */ } };
  const [paradosAberto, setParadosRaw] = useState(() => lerFlag("pt_central_paradas"));
  const [sugAberto, setSugRaw] = useState(() => lerFlag("pt_central_sug"));
  const setParadosAberto = (fn) => setParadosRaw(a => { const n = typeof fn === "function" ? fn(a) : fn; gravarFlag("pt_central_paradas", n); return n; });
  const setSugAberto = (fn) => setSugRaw(a => { const n = typeof fn === "function" ? fn(a) : fn; gravarFlag("pt_central_sug", n); return n; });
  const montadoRef = useRef(false);
  // Ao abrir uma seção no fim da janela, rola até ela: o conteúdo novo nascia abaixo da borda e parecia que "não abriu".
  const parRef = useRef(null);
  const sugRef = useRef(null);
  useEffect(() => { if (!montadoRef.current || !paradosAberto) return undefined; const h = setTimeout(() => { try { if (parRef.current) parRef.current.scrollIntoView({ behavior: "smooth", block: "nearest" }); } catch (e) { /* sem rolagem */ } }, 80); return () => clearTimeout(h); }, [paradosAberto]);
  useEffect(() => { if (!montadoRef.current || !sugAberto) return undefined; const h = setTimeout(() => { try { if (sugRef.current) sugRef.current.scrollIntoView({ behavior: "smooth", block: "nearest" }); } catch (e) { /* sem rolagem */ } }, 80); return () => clearTimeout(h); }, [sugAberto]);
  useEffect(() => { montadoRef.current = true; }, []);
  const [ign, setIgn] = useState(lerSugIgn);
  const ignorar = (k) => setIgn(l => { const n = [...l, k].slice(-200); try { localStorage.setItem(SUG_KEY, JSON.stringify(n)); } catch (e) { /* sem armazenamento: só não lembra */ } return n; });
  const sugRec = sugestoes ? sugestoes.recorrentes.filter(x => !ign.includes(x.key)).slice(0, 6) : [];
  const sugFora = sugestoes ? sugestoes.foraPadrao.filter(x => !ign.includes(x.key)).slice(0, 6) : [];
  const nSug = sugRec.length + sugFora.length;
  const btnIgn = (k) => <button type="button" className="tap" onClick={() => ignorar(k)} style={{ border: `1px solid ${C.border}`, background: "transparent", color: C.muted, borderRadius: 12, height: 26, padding: "0 10px", fontSize: 11, fontWeight: 700, cursor: "pointer", fontFamily: "inherit", flexShrink: 0 }}>Ignorar</button>;
  return (
    <Modal title="Central de avisos" onClose={onClose} alto>
      <div style={{ fontSize: 11.5, color: C.faint, marginBottom: 10 }}>Atrasados e tudo o que vence nos próximos 14 dias.</div>
      <ProximosDiasCard central itens={central.itens} hidden={hidden}
        onSecundaria={(it) => it.tipo === "Fixo" ? dispensarFixo(it.fixoRef, currentMonth()) : (onExcluirDemanda && onExcluirDemanda(it.rawId))}
        vazioTexto={central.parados && central.parados.length > 0 ? "Nada urgente nem agendado pelos próximos 14 dias ✓" : null}
        onAcao={async (it) => {
          if (it.tipo === "Fixo") { onClose(); onNavigate && onNavigate("custos", null, { lancarFixo: it.label, mes: currentMonth() }); }
          else if (it.tipo === "Custo") { onClose(); onNavigate && onNavigate("custos", it.rawId, { pagar: true }); }
          else if (onConcluirDemanda && await confirmar(`Marcar "${it.label}" como Concluída?`, { okLabel: "Concluir" })) onConcluirDemanda(it.rawId);
        }}
        onOpenItem={(it) => { onClose(); it.fixo ? (onNavigate && onNavigate("custos", null, { abrirFixos: true })) : (onNavigate && onNavigate(it.tab, it.rawId)); }} />
      {fechamento && (
        <div style={{ marginTop: central.itens.length ? 18 : 12, padding: "16px 16px", borderRadius: 14, background: C.page, border: `1px solid ${C.border}` }}>
          <div style={{ fontSize: 11, fontWeight: 800, letterSpacing: 0.6, textTransform: "uppercase", color: C.muted }}>Mês fechado</div>
          <div style={{ fontSize: 14.5, fontWeight: 700, marginTop: 8 }}>{fechamento.nome} fechou. Veja o resumo.</div>
          <div style={{ display: "flex", gap: 10, marginTop: 14 }}>
            <button type="button" className="tap" onClick={onVerFechamento} style={{ border: "none", background: C.emerald, color: "#fff", borderRadius: 11, padding: "9px 16px", fontSize: 13, fontWeight: 700, cursor: "pointer" }}>Ver resumo</button>
            <button type="button" className="tap" onClick={onDispensarFechamento} style={{ border: `1px solid ${C.border}`, background: "transparent", color: C.muted, borderRadius: 11, padding: "9px 14px", fontSize: 13, fontWeight: 700, cursor: "pointer" }}>Dispensar</button>
          </div>
        </div>
      )}
      {limites.length > 0 && (
        <div style={{ marginTop: central.itens.length ? 18 : 12, paddingTop: 14, borderTop: central.itens.length ? `1px solid ${C.border}` : "none" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 11, fontWeight: 800, letterSpacing: 0.6, textTransform: "uppercase", color: C.muted }}>
            <IcoAlvo size={14} />Limites do mês
          </div>
          <div style={{ fontSize: 11.5, color: C.faint, margin: "4px 0 6px" }}>Chegaram a 80% ou mais. Não entram na contagem de avisos.</div>
          {limites.map(x => {
            const pct = x.gasto / x.limite;
            return (
              <div key={x.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 12, padding: "12px 0", borderBottom: `1px solid ${C.border}` }}>
                <div style={{ fontWeight: 700, fontSize: 14, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{tituloBonito(x.nome)}</div>
                <div style={{ fontSize: 12.5, color: pct > 1 ? C.coral : C.amber, fontWeight: 700, flexShrink: 0 }}>{hidden ? "•••" : pct > 1 ? `passou ${fmtBRL(x.gasto - x.limite)}` : `${Math.round(pct * 100)}% · resta ${fmtBRL(x.limite - x.gasto)}`}</div>
              </div>
            );
          })}
        </div>
      )}
      {central.parados && central.parados.length > 0 && (
        <div ref={parRef} style={{ marginTop: central.itens.length ? 18 : 12, paddingTop: 12, borderTop: central.itens.length ? `1px solid ${C.border}` : "none" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <button type="button" className="tap" onClick={() => setParadosAberto(a => !a)} aria-expanded={paradosAberto}
              style={{ flex: 1, minWidth: 0, display: "flex", alignItems: "center", gap: 8, border: "none", background: "transparent", color: C.ink, cursor: "pointer", fontFamily: "inherit", padding: "4px 0", textAlign: "left" }}>
              <span style={{ fontWeight: 700, fontSize: 12.5, textTransform: "uppercase", letterSpacing: 0.4 }}>Atrasadas há mais de {PARADA_DIAS} dias</span>
              <span style={{ fontSize: 11, fontWeight: 700, color: C.muted, background: C.border, borderRadius: 10, padding: "1px 8px" }}>{central.parados.length}</span>
              <ChevronDown size={18} color={C.muted} style={{ marginLeft: "auto", transform: paradosAberto ? "rotate(180deg)" : "none", transition: "transform .2s ease" }} />
            </button>
          </div>
          <div style={{ fontSize: 11.5, color: C.faint, margin: "2px 0 6px" }}>Não entram na contagem de avisos. Conclua, adie ou apague quando puder.</div>
          {paradosAberto && <>
            <ProximosDiasCard central grupoUnico="Paradas" itens={central.parados} hidden={hidden}
              onSecundaria={(it) => onExcluirDemanda && onExcluirDemanda(it.rawId)}
              onAcao={async (it) => { if (onConcluirDemanda && await confirmar(`Marcar "${it.label}" como Concluída?`, { okLabel: "Concluir" })) onConcluirDemanda(it.rawId); }}
              onOpenItem={(it) => { onClose(); onNavigate && onNavigate(it.tab, it.rawId); }} />
            <button type="button" className="tap" onClick={() => { onClose(); onNavigate && onNavigate("demandas", null, { adiarParadas: true }); }}
              style={{ marginTop: 10, height: 34, borderRadius: 17, border: `1px solid ${C.border}`, background: "transparent", color: C.inkSoft, cursor: "pointer", fontSize: 12, fontWeight: 700, padding: "0 14px", fontFamily: "inherit" }}>
              Adiar todas de uma vez…
            </button>
          </>}
        </div>
      )}
      {nSug > 0 && (
        <div ref={sugRef} style={{ marginTop: 18, paddingTop: 12, borderTop: `1px solid ${C.border}`, paddingBottom: 6 }}>
          <button type="button" className="tap" onClick={() => setSugAberto(a => !a)} aria-expanded={sugAberto}
            style={{ width: "100%", display: "flex", alignItems: "center", gap: 8, border: "none", background: "transparent", color: C.ink, cursor: "pointer", fontFamily: "inherit", padding: "4px 0", textAlign: "left" }}>
            <span style={{ fontWeight: 700, fontSize: 12.5, textTransform: "uppercase", letterSpacing: 0.4 }}>Sugestões do app</span>
            <span style={{ fontSize: 11, fontWeight: 700, color: C.muted, background: C.border, borderRadius: 10, padding: "1px 8px" }}>{nSug}</span>
            <ChevronDown size={18} color={C.muted} style={{ marginLeft: "auto", transform: sugAberto ? "rotate(180deg)" : "none", transition: "transform .2s ease" }} />
          </button>
          <div style={{ fontSize: 11.5, color: C.faint, margin: "2px 0 16px" }}>O app só sugere, você decide. Não entram na contagem de avisos.</div>
          {sugAberto && <>
            {sugFora.length > 0 && (
              <ObsBloco titulo="Acima do habitual" nota="Lançamentos deste mês bem acima do que o mesmo item costuma custar (média dos últimos meses).">
                {sugFora.map(x => (
                  <ObsLinha key={x.key} nome={x.label} detalhe={`${hidden ? "•••" : fmtBRL(x.atual)} · média ${hidden ? "•••" : fmtBRL(x.media)} (+${x.pct}%)`} acao={btnIgn(x.key)} />
                ))}
              </ObsBloco>
            )}
            {sugRec.length > 0 && (
              <ObsBloco titulo="Parecem fixos" nota="Aparecem quase todo mês e não estão na sua lista de Fixos. Se for o caso, cadastre em Fixos para o app lembrar e estimar.">
                {sugRec.map(x => (
                  <ObsLinha key={x.key} nome={x.label} detalhe={`em ${x.n} dos últimos 4 meses · média ${hidden ? "•••" : fmtBRL(x.media)}`} acao={btnIgn(x.key)} />
                ))}
                <button type="button" className="tap" onClick={() => { onClose(); onNavigate && onNavigate("custos", null, { abrirFixos: true }); }}
                  style={{ marginTop: 8, height: 34, borderRadius: 17, border: `1px solid ${C.border}`, background: "transparent", color: C.inkSoft, cursor: "pointer", fontSize: 12, fontWeight: 700, padding: "0 14px", fontFamily: "inherit" }}>Abrir Fixos</button>
              </ObsBloco>
            )}
          </>}
        </div>
      )}
    </Modal>
  );
}

// Blocos do modal "Observações" da Projeção de fechamento.
function ObsBloco({ titulo, total = null, hidden = false, nota = null, acao = null, children }) {
  return (
    <div style={{ marginBottom: 18 }}>
      <div style={{ display: "flex", alignItems: "baseline", justifyContent: "space-between", gap: 10, marginBottom: 4 }}>
        <span style={{ fontWeight: 700, fontSize: 12.5, color: C.ink, textTransform: "uppercase", letterSpacing: 0.4 }}>{titulo}</span>
        {total !== null && <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontWeight: 700, fontSize: 13, color: C.ink }}>{hidden ? "R$ •••••" : fmtBRL(total)}</span>}
      </div>
      {nota && <div style={{ fontSize: 11.5, color: C.faint, lineHeight: 1.45, marginBottom: 6 }}>{nota}</div>}
      <div>{children}</div>
      {acao}
    </div>
  );
}
function ObsLinha({ nome, detalhe = null, valor = null, hidden = false, acao = null }) {
  return (
    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12, padding: "8px 0", borderTop: `1px solid ${C.border}` }}>
      <div style={{ minWidth: 0 }}>
        <div style={{ fontSize: 13.5, fontWeight: 600, color: C.ink, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{nome}</div>
        {detalhe && <div style={{ fontSize: 11.5, color: C.faint }}>{detalhe}</div>}
      </div>
      {valor !== null && <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 13, color: C.inkSoft, flexShrink: 0 }}>{hidden ? "R$ •••••" : fmtBRL(valor)}</span>}
      {acao}
    </div>
  );
}

// Janela "Fechamento do mês", aberta pelo link no card Projeção de fechamento. Mês já fechado = fechamento; mês em andamento = prévia.
// Só leitura: tudo é calculado dos próprios lançamentos (nada é criado nem alterado).
// Nome-base de um custo para comparar entre meses: sem acento/caixa e sem mês escrito no fim ("Unimed Outubro" = "Unimed").
const nomeBaseCusto = (d) => normDesc(d || "").replace(new RegExp("\\s+(" + MESES.map(x => normDesc(x)).join("|") + "|" + MESES.map(x => normDesc(x).slice(0, 3)).join("|") + ")(\\s*/?\\s*\\d{2,4})?$"), "").trim();
// Soma por nome-base em um mês (pagamento dividido soma); usa o pago, ou o previsto se ainda não pagou.
function somaPorNome(custos, mk, soPago = false) {
  const out = {};
  custos.filter(c => c.mes === mk).forEach(c => {
    const v = soPago ? (c.valorPago != null ? Number(c.valorPago) : 0) : Number(c.valorPago ?? c.valorPrevisto ?? 0);
    if (!(v > 0)) return;
    const k = nomeBaseCusto(c.descricao) || "sem nome";
    out[k] = { nome: tituloBonito(c.descricao || ""), v: ((out[k] && out[k].v) || 0) + v };
  });
  return out;
}
// Mês contra o anterior, por nome do custo (só o que foi pago): maior alta, maior queda e o que apareceu de novo.
function variacoesMes(custos, mes) {
  const a = somaPorNome(custos, shiftMonth(mes, -1), true), b = somaPorNome(custos, mes, true);
  const ks = Array.from(new Set([...Object.keys(a), ...Object.keys(b)]));
  const lista = ks.map(k => ({ nome: (b[k] || a[k]).nome, va: a[k] ? a[k].v : 0, vb: b[k] ? b[k].v : 0 }));
  const ambos = lista.filter(x => x.va > 0 && x.vb > 0).map(x => ({ ...x, dif: x.vb - x.va }));
  const alta = ambos.filter(x => x.dif >= 20).sort((x, y) => y.dif - x.dif)[0] || null;
  const queda = ambos.filter(x => x.dif <= -20).sort((x, y) => x.dif - y.dif)[0] || null;
  const novo = lista.filter(x => x.va === 0 && x.vb > 0).sort((x, y) => y.vb - x.vb)[0] || null;
  return { alta, queda, novo };
}

// Maior custo pago e fonte que mais pesou em um mês (usado nos Destaques do Fechamento aberto pela Central).
function destaquesMes(custos, mes) {
  const pagos = custos.filter(c => c.mes === mes && c.valorPago != null && Number(c.valorPago) > 0);
  let maior = null; const fontes = {};
  pagos.forEach(c => {
    const v = Number(c.valorPago);
    if (!maior || v > maior.valor) maior = { descricao: tituloBonito(c.descricao), valor: v };
    const f = contaDaFonte(c.fonte) || "Outras";
    fontes[f] = (fontes[f] || 0) + v;
  });
  const lista = Object.entries(fontes).map(([name, value]) => ({ name, value })).sort((a, b) => b.value - a.value);
  return { maior, fontePrincipal: lista[0] || null, totalFontes: lista.reduce((t, x) => t + x.value, 0) };
}

// Análises › Comparar: dois meses quaisquer lado a lado (só leitura, calculado na hora). Usa o que foi pago e recebido; nada é gravado.
function CompararMesesPane({ custos, receitas, mes, hidden }) {
  const [a, setA] = useState(() => shiftMonth(mes, -1));
  const [b, setB] = useState(mes);
  const m = (v) => hidden ? "R$ •••••" : fmtBRL(v);
  const dif = (v) => hidden ? "•••••" : `${v > 0.004 ? "+" : v < -0.004 ? "−" : ""}${fmtBRL(Math.abs(v))}`;
  const soma = (mk) => {
    const pagos = custos.filter(c => c.mes === mk && c.valorPago != null && Number(c.valorPago) > 0);
    const entrou = receitas.filter(r => r.mes === mk && r.valorRecebido != null).reduce((t, r) => t + Number(r.valorRecebido || 0), 0);
    const saiu = pagos.reduce((t, c) => t + Number(c.valorPago), 0);
    const fontes = {}; const nomes = {};
    pagos.forEach(c => {
      const v = Number(c.valorPago);
      const f = contaDaFonte(c.fonte) || "Outras";
      fontes[f] = (fontes[f] || 0) + v;
      const k = normDesc(c.descricao || "") || "sem nome";
      nomes[k] = { nome: tituloBonito(c.descricao || ""), v: ((nomes[k] && nomes[k].v) || 0) + v };
    });
    return { entrou, saiu, saldo: entrou - saiu, fontes, nomes, temDados: pagos.length > 0 || entrou > 0 };
  };
  const A = soma(a), B = soma(b);
  const hojeMes = currentMonth();
  const card = { background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: 20, display: "flex", flexDirection: "column" };
  const seta = { border: `1px solid ${C.border}`, background: C.page, color: C.muted, borderRadius: 12, width: 38, height: 38, fontSize: 16, lineHeight: 1, cursor: "pointer", display: "inline-flex", alignItems: "center", justifyContent: "center" };
  const seletor = (val, set, rot) => (
    <div style={{ flex: 1, minWidth: 0, display: "flex", flexDirection: "column", alignItems: "center", gap: 6 }}>
      <div style={{ fontSize: 10.5, fontWeight: 800, letterSpacing: 0.8, color: C.faint }}>{rot}</div>
      <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
        <button type="button" className="tap" style={seta} onClick={() => set(shiftMonth(val, -1))} aria-label="Mês anterior">‹</button>
        <span style={{ fontSize: 14, fontWeight: 800, color: C.ink, minWidth: 92, textAlign: "center" }}>{monthLabel(val)}</span>
        <button type="button" className="tap" style={seta} onClick={() => set(shiftMonth(val, 1))} aria-label="Próximo mês">›</button>
      </div>
      {val === hojeMes && <div style={{ fontSize: 10.5, color: C.amber, fontWeight: 700 }}>em andamento</div>}
    </div>
  );
  const corDif = (v, bom) => Math.abs(v) < 0.005 ? C.faint : ((v > 0) === bom ? C.emerald : C.coral);
  const linhaTot = (rot, va, vb, bomSobe) => (
    <div style={{ display: "grid", gridTemplateColumns: "1.1fr 1fr 1fr 1fr", gap: 8, alignItems: "baseline", padding: "14px 0", borderBottom: `1px solid ${C.border}` }}>
      <div style={{ fontSize: 12, fontWeight: 800, color: C.muted, textTransform: "uppercase", letterSpacing: 0.4 }}>{rot}</div>
      <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 12.5, color: C.ink, textAlign: "right" }}>{m(va)}</div>
      <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 12.5, color: C.ink, textAlign: "right" }}>{m(vb)}</div>
      <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 12.5, fontWeight: 700, color: corDif(vb - va, bomSobe), textAlign: "right" }}>{dif(vb - va)}</div>
    </div>
  );
  const chaves = (oa, ob) => Array.from(new Set([...Object.keys(oa), ...Object.keys(ob)]));
  const porFonte = chaves(A.fontes, B.fontes).map(k => ({ nome: k, va: A.fontes[k] || 0, vb: B.fontes[k] || 0 })).sort((x, y) => Math.abs(y.vb - y.va) - Math.abs(x.vb - x.va));
  const porNome = chaves(A.nomes, B.nomes).map(k => ({ nome: (B.nomes[k] || A.nomes[k]).nome, va: (A.nomes[k] || { v: 0 }).v, vb: (B.nomes[k] || { v: 0 }).v })).filter(x => Math.abs(x.vb - x.va) >= 0.005).sort((x, y) => Math.abs(y.vb - y.va) - Math.abs(x.vb - x.va)).slice(0, 6);
  const cab = (
    <div style={{ display: "grid", gridTemplateColumns: "1.1fr 1fr 1fr 1fr", gap: 8, padding: "4px 0 8px", borderBottom: `1px solid ${C.border}`, fontSize: 10.5, fontWeight: 800, letterSpacing: 0.6, color: C.faint, textTransform: "uppercase" }}>
      <div></div><div style={{ textAlign: "right" }}>{monthLabel(a).split(" ")[0].slice(0, 3)}</div><div style={{ textAlign: "right" }}>{monthLabel(b).split(" ")[0].slice(0, 3)}</div><div style={{ textAlign: "right" }}>Dif.</div>
    </div>
  );
  const linhaDet = (x, i) => (
    <div key={x.nome + i} style={{ display: "grid", gridTemplateColumns: "1.1fr 1fr 1fr 1fr", gap: 8, alignItems: "baseline", padding: "12px 0", borderBottom: `1px solid ${C.border}` }}>
      <div style={{ fontSize: 12.5, color: C.ink, fontWeight: 600, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{x.nome}</div>
      <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 12, color: C.muted, textAlign: "right" }}>{x.va ? m(x.va) : "—"}</div>
      <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 12, color: C.muted, textAlign: "right" }}>{x.vb ? m(x.vb) : "—"}</div>
      <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 12, fontWeight: 700, color: corDif(x.vb - x.va, false), textAlign: "right" }}>{dif(x.vb - x.va)}</div>
    </div>
  );
  return (
    <div style={{ marginBottom: 20, display: "flex", flexDirection: "column", gap: 20 }}>
      <div className="in" style={card}>
        <TituloCard Icone={IcoTroca} mb={14}>Comparar meses</TituloCard>
        <div style={{ display: "flex", gap: 12, alignItems: "flex-start", padding: "4px 0 18px" }}>
          {seletor(a, setA, "MÊS A")}
          {seletor(b, setB, "MÊS B")}
        </div>
        {!A.temDados && !B.temDados ? (
          <EstadoVazio card={false} compacto Icone={IcoTroca} titulo="Sem movimento nesses meses" texto="Escolha com as setas dois meses que tenham custos pagos ou receitas recebidas." />
        ) : (
          <>
            {cab}
            {linhaTot("Entrou", A.entrou, B.entrou, true)}
            {linhaTot("Saiu", A.saiu, B.saiu, false)}
            {linhaTot("Saldo", A.saldo, B.saldo, true)}
          </>
        )}
      </div>
      {(A.temDados || B.temDados) && porFonte.length > 0 && (
        <div className="in" style={card}>
          <TituloCard Icone={IcoDonut} mb={8}>Saídas por fonte</TituloCard>
          {cab}
          {porFonte.map(linhaDet)}
        </div>
      )}
      {porNome.length > 0 && (
        <div className="in" style={card}>
          <TituloCard Icone={IcoBarras} mb={8}>Maiores variações</TituloCard>
          {cab}
          {porNome.map(linhaDet)}
          <div style={{ fontSize: 11.5, color: C.faint, marginTop: 12, lineHeight: 1.5 }}>Compara pelo nome do custo; só entra o que foi pago.{(a === hojeMes || b === hojeMes) ? ` ${monthLabel(hojeMes)} ainda está em andamento: o que não aparece nele pode só não ter sido pago ainda.` : ""}</div>
        </div>
      )}
    </div>
  );
}

// Busca global: acha custos, receitas e tarefas pelo nome (e fonte/observação) e leva ao item. Só leitura; abrir um item apenas mostra o registro.
function BuscaGlobalModal({ custos, receitas, demandas, fixos = [], compromissos = [], hidden, onPick, onClose }) {
  const [q, setQ] = useState("");
  // Teclado aberto: a janela termina acima dele (o iPad não encolhe a página, só a área visível).
  const [tec, setTec] = useState(0);
  const [vh, setVh] = useState(0);
  useEffect(() => {
    const vv = typeof window !== "undefined" ? window.visualViewport : null;
    if (!vv) return undefined;
    const f = () => { setTec(Math.max(0, Math.round(window.innerHeight - vv.height - vv.offsetTop))); setVh(Math.round(vv.height)); };
    f(); vv.addEventListener("resize", f); vv.addEventListener("scroll", f);
    return () => { vv.removeEventListener("resize", f); vv.removeEventListener("scroll", f); };
  }, []);
  const [recentes, setRecentes] = useState(() => { try { const r = JSON.parse(localStorage.getItem("pt_buscas") || "[]"); return Array.isArray(r) ? r.slice(0, 6) : []; } catch (e) { return []; } });
  const guardar = () => {
    const t = q.trim(); if (t.length < 2) return;
    const novo = [t, ...recentes.filter(x => normDesc(x) !== normDesc(t))].slice(0, 6);
    setRecentes(novo); try { localStorage.setItem("pt_buscas", JSON.stringify(novo)); } catch (e) {}
  };
  const escolher = (...a) => { guardar(); onPick(...a); };
  const anoAtual = todayISO().slice(0, 4);
  const diaCurto = (iso) => { const t = String(iso || ""); if (t.length < 10) return ""; return `${t.slice(8, 10)}/${t.slice(5, 7)}${t.slice(0, 4) !== anoAtual ? `/${t.slice(2, 4)}` : ""}`; };
  const termos = normDesc(q).split(/\s+/).filter(Boolean);
  const casa = (...campos) => { const t = normDesc(campos.filter(Boolean).join(" ")); return termos.every(x => t.includes(x)); };
  const m = (v) => hidden ? "R$ •••••" : fmtBRL(v);
  const res = useMemo(() => {
    if (termos.length === 0) return null;
    const chave = (x) => String(x.dataPagamento || x.dataRecebimento || x.vencimento || x.prazo || x.mes || "");
    const porMesDesc = (x, y) => chave(y).localeCompare(chave(x));
    const c = custos.filter(x => casa(x.descricao, x.fonte, x.obs)).sort(porMesDesc);
    const r = receitas.filter(x => casa(x.descricao, x.contaDestino, x.categoria, x.obs)).sort(porMesDesc);
    const d = demandas.filter(x => casa(x.nome, x.obs, x.descricao)).sort(porMesDesc);
    const f = fixos.filter(x => casa(x.descricao, x.fonte));
    const k = compromissos.filter(x => casa(x.descricao));
    return { c, r, d, f, k };
  }, [q, custos, receitas, demandas, fixos, compromissos]);
  const [todos, setTodos] = useState({ c: false, r: false, d: false, f: false, k: false });
  const MAX = 8;
  const grupo = (k, titulo, Icone, lista, linha, soma = null, suf = "") => lista.length === 0 ? null : (
    <div key={k} style={{ marginBottom: 20 }}>
      <TituloCard Icone={Icone} direita={soma != null && soma > 0.005 ? `${lista.length} · ${m(soma)}${suf}` : `${lista.length}`} mb={8}>{titulo}</TituloCard>
      {(todos[k] ? lista : lista.slice(0, MAX)).map(linha)}
      {lista.length > MAX && !todos[k] && (
        <button type="button" className="tap" onClick={() => setTodos(t => ({ ...t, [k]: true }))} style={{ marginTop: 10, border: `1px solid ${C.border}`, background: C.page, color: C.muted, borderRadius: 999, padding: "8px 14px", fontSize: 12, fontWeight: 700, cursor: "pointer" }}>Ver mais {lista.length - MAX}</button>
      )}
    </div>
  );
  const rowSt = { display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12, width: "100%", textAlign: "left", background: "transparent", border: "none", borderBottom: `1px solid ${C.border}`, padding: "13px 0", cursor: "pointer", color: C.ink };
  const nome = { fontSize: 13.5, fontWeight: 600, color: C.ink, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" };
  const sub = { fontSize: 11.5, color: C.muted, marginTop: 5 };
  const val = { fontFamily: "'IBM Plex Mono', monospace", fontSize: 12.5, color: C.ink, flexShrink: 0 };
  const vazio = res && res.c.length + res.r.length + res.d.length + res.f.length + res.k.length === 0;
  return (
    <Modal title="Buscar" onClose={onClose} fixa compacto={tec > 80 && typeof window !== "undefined" && window.innerWidth < 700} bottomInset={tec > 80 ? tec : 0} maxAltura={tec > 80 && vh > 240 ? vh - 24 : 0}>
      <div style={{ position: "sticky", top: 0, zIndex: 3, background: C.card, paddingBottom: 12, marginBottom: 6 }}>
        <input autoFocus value={q} onChange={e => { setQ(e.target.value); setTodos({ c: false, r: false, d: false, f: false, k: false }); }} placeholder="Custo, receita ou tarefa…" aria-label="Buscar"
          style={{ width: "100%", boxSizing: "border-box", border: `1px solid ${C.border}`, background: C.page, color: C.ink, borderRadius: 14, padding: "14px 16px", fontSize: 16, outline: "none" }} />
        {res && !vazio && <div style={{ fontSize: 11.5, color: C.faint, marginTop: 8 }}>{res.c.length + res.r.length + res.d.length + res.f.length + res.k.length} resultados</div>}
      </div>
      {!res && recentes.length > 0 && (
        <div style={{ marginBottom: 14 }}>
          <div style={{ fontSize: 11, fontWeight: 700, letterSpacing: 0.5, textTransform: "uppercase", color: C.faint, marginBottom: 8 }}>Buscas recentes</div>
          <div style={{ display: "flex", flexWrap: "wrap", gap: 8 }}>
            {recentes.map(t => <button key={t} type="button" className="tap" onClick={() => { setQ(t); setTodos({ c: false, r: false, d: false, f: false, k: false }); }} style={{ border: `1px solid ${C.border}`, background: C.page, color: C.ink, borderRadius: 999, padding: "7px 13px", fontSize: 12.5, fontWeight: 600, cursor: "pointer" }}>{t}</button>)}
          </div>
        </div>
      )}
      {!res && <EstadoVazio card={false} compacto Icone={IcoLupa} titulo="Busque pelo nome" texto="Ex.: Unimed, Gibson, aluguel, ensaio. Também acha pela fonte (Cartão, PIX…). No PC: / ou Ctrl+K." />}
      {vazio && <EstadoVazio card={false} compacto Icone={IcoLupa} titulo="Nada encontrado" texto="Tente só o começo do nome, sem acento." />}
      {res && !vazio && (
        <div style={{ paddingBottom: 24 }}>
          {grupo("c", "Custos", Wallet, res.c, x => (
            <button key={x.id} type="button" className="tap" style={rowSt} onClick={() => escolher("custos", x.id)}>
              <div style={{ minWidth: 0 }}><div style={nome}>{tituloBonito(x.descricao)}</div><div style={sub}>{diaCurto(x.dataPagamento || x.vencimento) || mesCurto(x.mes)} · {statusEfetivo(x)}{x.fonte ? ` · ${x.fonte}` : ""}</div></div>
              <div style={val}>{m(Number(x.valorPago ?? x.valorPrevisto ?? 0))}</div>
            </button>
          ), res.c.reduce((t, x) => t + Number(x.valorPago || 0), 0), " pago")}
          {grupo("r", "Receitas", PiggyBank, res.r, x => (
            <button key={x.id} type="button" className="tap" style={rowSt} onClick={() => escolher("receitas", x.id)}>
              <div style={{ minWidth: 0 }}><div style={nome}>{tituloBonito(x.descricao)}</div><div style={sub}>{diaCurto(x.dataRecebimento) || mesCurto(x.mes)} · {x.status}{x.contaDestino ? ` · ${x.contaDestino}` : ""}</div></div>
              <div style={val}>{m(Number(x.valorRecebido ?? x.valorPrevisto ?? 0))}</div>
            </button>
          ), res.r.reduce((t, x) => t + Number(x.valorRecebido || 0), 0), " recebido")}
          {grupo("f", "Fixos", Calendar, res.f, x => (
            <button key={x.id} type="button" className="tap" style={rowSt} onClick={() => escolher("custos", null, { abrirFixos: true })}>
              <div style={{ minWidth: 0 }}><div style={nome}>{tituloBonito(x.descricao)}</div><div style={sub}>{x.dia ? `dia ${x.dia}` : "sem dia"}{x.fonte ? ` · ${x.fonte}` : ""}{x.ativo === false ? " · inativo" : ""}</div></div>
              <div style={val}>{Number(x.valor) > 0 ? m(Number(x.valor)) : "sem valor"}</div>
            </button>
          ))}
          {grupo("k", "Compromissos", IcoAlvo, res.k, x => (
            <button key={x.id} type="button" className="tap" style={rowSt} onClick={() => escolher("dashboard", null, { analise: "compromissos" })}>
              <div style={{ minWidth: 0 }}><div style={nome}>{tituloBonito(x.descricao)}</div><div style={sub}>{x.tipo === "parcelamento" ? `Parcela · ${x.total} no total` : x.tipo === "limite" ? "Limite do mês" : "Meta"}</div></div>
              <div style={val}>{m(Number(x.tipo === "meta" ? x.alvo : x.valor) || 0)}</div>
            </button>
          ))}
          {grupo("d", "Tarefas", ClipboardList, res.d, x => (
            <button key={x.id} type="button" className="tap" style={rowSt} onClick={() => escolher("demandas", x.id)}>
              <div style={{ minWidth: 0 }}><div style={nome}>{tituloBonito(x.nome)}</div><div style={sub}>{x.prazo ? fmtDate(x.prazo) : "sem prazo"} · {x.status}</div></div>
            </button>
          ))}
        </div>
      )}
    </Modal>
  );
}

// Fechamento › leitura por quinzenas ou por semanas (blocos de 7 dias). Só leitura, calculada na hora; o mês corrente mostra também o que ainda falta pagar em cada período.
function RitmoPeriodos({ custos, receitas, mes, fechado, hidden }) {
  const [modo, setModo] = useState("quinzena");
  const dias = daysInMonthOf(mes);
  const cortes = modo === "quinzena" ? [[1, 15], [16, dias]] : Array.from({ length: Math.ceil(dias / 7) }, (_, k) => [k * 7 + 1, Math.min(dias, (k + 1) * 7)]);
  const periodos = cortes.map(([a, b]) => ({ a, b, rec: 0, pago: 0, aPagar: 0 }));
  const diaDe = (iso) => { const t = String(iso || ""); return t.slice(0, 7) === mes ? Number(t.slice(8, 10)) : 0; };
  const acha = (d) => periodos.find(p => d >= p.a && d <= p.b);
  let semDia = 0;
  receitas.filter(r => r.mes === mes && r.valorRecebido != null).forEach(r => {
    const v = Number(r.valorRecebido || 0); const p = acha(diaDe(r.dataRecebimento));
    if (p) p.rec += v; else semDia += v;
  });
  custos.filter(c => c.mes === mes).forEach(c => {
    if (c.valorPago != null) { const v = Number(c.valorPago || 0); const p = acha(diaDe(c.dataPagamento || c.vencimento)); if (p) p.pago += v; else semDia += v; }
    else if (!fechado) { const p = acha(diaDe(c.vencimento)); if (p) p.aPagar += Number(c.valorPrevisto || 0); }
  });
  const hoje = todayISO();
  const diaHoje = hoje.slice(0, 7) === mes ? Number(hoje.slice(8, 10)) : 0;
  const maxV = Math.max(1, ...periodos.map(p => Math.max(p.rec, p.pago)));
  const money = (v) => hidden ? "R$ •••••" : fmtBRL(v);
  const mono = { fontFamily: "'IBM Plex Mono', monospace", color: C.ink, fontWeight: 600 };
  const seg = (k, t) => (
    <button type="button" className="tap" onClick={() => setModo(k)} style={{ border: "none", background: modo === k ? C.emeraldSoft : "transparent", color: modo === k ? C.emerald : C.muted, borderRadius: 999, padding: "6px 12px", fontSize: 11, fontWeight: 800, letterSpacing: 0.5, textTransform: "uppercase", cursor: "pointer" }}>{t}</button>
  );
  const barra = (valor, cor) => <div style={{ height: 6, borderRadius: 3, background: C.border, overflow: "hidden", flex: 1 }}><div style={{ width: `${valor > 0 ? Math.max(2, (valor / maxV) * 100) : 0}%`, height: "100%", background: cor, borderRadius: 3 }} /></div>;
  return (
    <div style={{ marginBottom: 30 }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 10, marginBottom: 14 }}>
        <div style={{ fontSize: 11, fontWeight: 800, letterSpacing: 0.7, textTransform: "uppercase", color: C.faint }}>Ritmo do mês</div>
        <div style={{ display: "flex", gap: 4, border: `1px solid ${C.border}`, borderRadius: 999, padding: 3 }}>{seg("quinzena", "Quinzenas")}{seg("semana", "Semanas")}</div>
      </div>
      {periodos.map((p, i) => {
        const saldo = p.rec - p.pago;
        const agora = diaHoje >= p.a && diaHoje <= p.b;
        const vazio = p.rec === 0 && p.pago === 0 && p.aPagar === 0;
        return (
          <div key={`${modo}-${i}`} style={{ padding: "14px 0", borderTop: `1px solid ${C.border}` }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 10 }}>
              <div style={{ fontSize: 13.5, fontWeight: 700, color: C.ink }}>
                {modo === "quinzena" ? `${i + 1}ª quinzena` : `Semana ${i + 1}`}
                <span style={{ fontWeight: 500, fontSize: 12, color: C.faint }}> · dias {p.a}–{p.b}</span>
                {agora && <span style={{ marginLeft: 8, fontSize: 10, fontWeight: 800, letterSpacing: 0.5, textTransform: "uppercase", color: C.emerald }}>agora</span>}
              </div>
              {!vazio && <div style={{ ...mono, fontSize: 13.5, color: saldo < 0 ? C.coral : C.emerald }}>{money(saldo)}</div>}
            </div>
            {vazio ? <div style={{ fontSize: 12, color: C.faint, marginTop: 8 }}>sem movimento</div> : (
              <div style={{ marginTop: 10, display: "flex", flexDirection: "column", gap: 8 }}>
                <div style={{ display: "flex", alignItems: "center", gap: 10 }}><span style={{ width: 44, fontSize: 11.5, color: C.muted }}>Entrou</span>{barra(p.rec, C.emerald)}<span style={{ ...mono, fontSize: 12, minWidth: 88, textAlign: "right" }}>{money(p.rec)}</span></div>
                <div style={{ display: "flex", alignItems: "center", gap: 10 }}><span style={{ width: 44, fontSize: 11.5, color: C.muted }}>Saiu</span>{barra(p.pago, C.lavender)}<span style={{ ...mono, fontSize: 12, minWidth: 88, textAlign: "right" }}>{money(p.pago)}</span></div>
                {p.aPagar > 0 && <div style={{ fontSize: 12, color: C.amber, paddingLeft: 54 }}>a pagar {money(p.aPagar)}</div>}
              </div>
            )}
          </div>
        );
      })}
      {Math.abs(semDia) > 0.005 && <div style={{ fontSize: 11.5, color: C.faint, borderTop: `1px solid ${C.border}`, paddingTop: 12 }}>Sem data dentro do mês: {money(semDia)}</div>}
    </div>
  );
}

function FechamentoMesModal({ custos, receitas, mes, hidden, maior = null, fontePrincipal = null, totalFontes = 0, saldoEstimado = null, projQuitado = true, onClose }) {
  const hojeMes = currentMonth();
  // Meses navegáveis: os que têm algo pago ou recebido (até o mês corrente). Tudo é calculado na hora a partir dos lançamentos.
  const meses = useMemo(() => {
    const s = new Set([hojeMes, mes]);
    custos.forEach(c => { if (c.mes && c.valorPago != null && c.mes <= hojeMes) s.add(c.mes); });
    receitas.forEach(r => { if (r.mes && r.valorRecebido != null && r.mes <= hojeMes) s.add(r.mes); });
    return Array.from(s).sort();
  }, [custos, receitas, mes, hojeMes]);
  const [atual, setAtual] = useState(mes);
  const idx = meses.indexOf(atual);
  const fechado = atual < hojeMes;
  const nomeMes = (mk) => MESES[Number(mk.slice(5, 7)) - 1];
  const pagoDe = (mk) => custos.filter(c => c.mes === mk).reduce((t, c) => t + Number(c.valorPago || 0), 0);
  const recDe = (mk) => receitas.filter(r => r.mes === mk).reduce((t, r) => t + Number(r.valorRecebido || 0), 0);
  const pago = pagoDe(atual), rec = recDe(atual);
  const saldo = rec - pago;
  const ant = shiftMonth(atual, -1);
  const pagoAnt = pagoDe(ant), recAnt = recDe(ant);
  const temAnt = fechado && (pagoAnt > 0 || recAnt > 0);
  const dest = atual === mes && (maior || fontePrincipal) ? { maior, fontePrincipal, totalFontes } : destaquesMes(custos, atual);
  const estimativa = atual === mes && !fechado && !projQuitado && saldoEstimado !== null;
  const money = (v) => hidden ? "R$ •••••" : fmtBRL(v);
  const mono = { fontFamily: "'IBM Plex Mono', monospace", color: C.ink, fontWeight: 600 };
  const dPago = pago - pagoAnt, dRec = rec - recAnt;
  const pct = (d, base) => base > 0 ? Math.abs(Math.round((d / base) * 100)) : null;
  const corSaldo = saldo >= 0 ? C.emerald : C.coral;
  const rotulo = { fontSize: 11, fontWeight: 800, letterSpacing: 0.7, textTransform: "uppercase", color: C.faint, marginBottom: 14 };
  const cartao = { background: C.page, border: `1px solid ${C.border}`, borderRadius: 14, padding: "16px 16px", minWidth: 0 };
  const seta = { width: 38, height: 38, borderRadius: 12, border: `1px solid ${C.border}`, background: "transparent", color: C.ink, fontSize: 20, lineHeight: 1, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" };
  const frases = (() => {
    if (!temAnt) return [];
    const out = []; const mAnt = nomeMes(ant).toLowerCase();
    const dSaldo = saldo - (recAnt - pagoAnt);
    if (Math.abs(dSaldo) >= 0.005) out.push(`O saldo ficou ${money(Math.abs(dSaldo))} ${dSaldo > 0 ? "acima" : "abaixo"} do de ${mAnt}.`);
    const v = variacoesMes(custos, atual);
    if (v.alta) out.push(`Maior alta: ${v.alta.nome}, ${money(v.alta.dif)} a mais (de ${money(v.alta.va)} para ${money(v.alta.vb)}).`);
    if (v.queda) out.push(`Maior queda: ${v.queda.nome}, ${money(Math.abs(v.queda.dif))} a menos (de ${money(v.queda.va)} para ${money(v.queda.vb)}).`);
    if (v.novo) out.push(`Novo em relação a ${mAnt}: ${v.novo.nome}, ${money(v.novo.vb)}.`);
    return out;
  })();
  const maxV = Math.max(rec, pago, 1);
  const barra = (nome, valor, cor) => (
    <div style={{ marginBottom: 18 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 8, fontSize: 14 }}>
        <span style={{ color: C.muted }}>{nome}</span><span style={mono}>{money(valor)}</span>
      </div>
      <div style={{ height: 8, borderRadius: 4, background: C.border, overflow: "hidden" }}>
        <div style={{ width: `${Math.max(valor > 0 ? 2 : 0, (valor / maxV) * 100)}%`, height: "100%", background: cor, borderRadius: 4 }} />
      </div>
    </div>
  );
  const delta = (titulo, d, base, cor, anterior) => {
    const p = pct(d, base);
    return (
      <div style={cartao}>
        <div style={{ fontSize: 11, fontWeight: 700, letterSpacing: 0.5, textTransform: "uppercase", color: C.faint }}>{titulo}</div>
        <div style={{ display: "flex", alignItems: "center", gap: 8, marginTop: 10 }}>
          <span style={{ fontSize: 18, color: cor, fontWeight: 800 }}>{d >= 0 ? "↑" : "↓"}</span>
          <span style={{ ...mono, fontSize: 16 }}>{p !== null ? `${p}%` : "—"}</span>
        </div>
        <div style={{ fontSize: 12, color: C.muted, marginTop: 8, lineHeight: 1.5 }}>{money(Math.abs(d))} {d >= 0 ? "a mais" : "a menos"} que {anterior}</div>
      </div>
    );
  };
  return (
    <Modal title={fechado ? `Fechamento de ${nomeMes(atual)}` : `Prévia de ${nomeMes(atual)}`} onClose={onClose}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12, marginBottom: 24 }}>
        <button type="button" className="tap" aria-label="Mês anterior" disabled={idx <= 0} onClick={() => setAtual(meses[idx - 1])} style={{ ...seta, opacity: idx <= 0 ? 0.3 : 1 }}>‹</button>
        <div style={{ fontSize: 12, fontWeight: 800, letterSpacing: 0.8, textTransform: "uppercase", color: C.muted }}>{nomeMes(atual)} {atual.slice(0, 4)}</div>
        <button type="button" className="tap" aria-label="Próximo mês" disabled={idx < 0 || idx >= meses.length - 1} onClick={() => setAtual(meses[idx + 1])} style={{ ...seta, opacity: idx < 0 || idx >= meses.length - 1 ? 0.3 : 1 }}>›</button>
      </div>

      <div style={{ textAlign: "center", padding: "4px 0 32px" }}>
        <span style={{ display: "inline-block", fontSize: 11.5, fontWeight: 800, letterSpacing: 0.7, textTransform: "uppercase", color: corSaldo, border: `1px solid ${corSaldo}`, borderRadius: 999, padding: "5px 14px" }}>
          {fechado ? (saldo >= 0 ? "Fechou no azul" : "Fechou no vermelho") : (saldo >= 0 ? "Até agora no azul" : "Até agora no vermelho")}
        </span>
        <div style={{ ...mono, color: corSaldo, fontSize: 34, fontWeight: 700, marginTop: 18 }}>{money(saldo)}</div>
        <div style={{ fontSize: 12, color: C.faint, marginTop: 8 }}>{fechado ? "saldo do mês" : "saldo realizado até hoje"}</div>
      </div>

      <div style={{ marginBottom: 30 }}>
        <div style={rotulo}>Resultado</div>
        {barra("Entrou", rec, C.emerald)}
        {barra("Saiu", pago, C.lavender)}
        {estimativa && (
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", fontSize: 13, color: C.muted, paddingTop: 4 }}>
            <span>Fecha em (estimativa)</span><span style={{ ...mono, color: saldoEstimado < 0 ? C.coral : C.emerald }}>{money(saldoEstimado)}</span>
          </div>
        )}
      </div>

      <RitmoPeriodos key={atual} custos={custos} receitas={receitas} mes={atual} fechado={fechado} hidden={hidden} />

      {temAnt && (
        <div style={{ marginBottom: 30 }}>
          <div style={rotulo}>Comparado a {nomeMes(ant).toLowerCase()}</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 12 }}>
            {delta("Pagou", dPago, pagoAnt, C.muted, nomeMes(ant).toLowerCase())}
            {delta("Recebeu", dRec, recAnt, dRec >= 0 ? C.emerald : C.amber, nomeMes(ant).toLowerCase())}
          </div>
        </div>
      )}

      {temAnt && (frases.length > 0) && (
        <div style={{ marginBottom: 30 }}>
          <div style={rotulo}>Em poucas palavras</div>
          <div style={{ ...cartao, display: "flex", flexDirection: "column", gap: 12 }}>
            {frases.map((f, i) => <div key={i} style={{ fontSize: 13.5, lineHeight: 1.55, color: C.ink }}>{f}</div>)}
          </div>
        </div>
      )}

      {(dest.maior || dest.fontePrincipal) && (
        <div style={{ marginBottom: 6 }}>
          <div style={rotulo}>Destaques</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px, 1fr))", gap: 12 }}>
            {dest.maior && (
              <div style={cartao}>
                <div style={{ fontSize: 11, fontWeight: 700, letterSpacing: 0.5, textTransform: "uppercase", color: C.faint }}>Maior custo</div>
                <div style={{ fontWeight: 700, fontSize: 14.5, marginTop: 10, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{dest.maior.descricao}</div>
                <div style={{ ...mono, fontSize: 13.5, color: C.muted, marginTop: 6 }}>{money(dest.maior.valor)}</div>
              </div>
            )}
            {dest.fontePrincipal && (
              <div style={cartao}>
                <div style={{ fontSize: 11, fontWeight: 700, letterSpacing: 0.5, textTransform: "uppercase", color: C.faint }}>Maior fonte</div>
                <div style={{ fontWeight: 700, fontSize: 14.5, marginTop: 10, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{dest.fontePrincipal.name}</div>
                <div style={{ ...mono, fontSize: 13.5, color: C.muted, marginTop: 6 }}>{dest.totalFontes > 0 ? `${Math.round((dest.fontePrincipal.value / dest.totalFontes) * 100)}% dos pagos` : money(dest.fontePrincipal.value)}</div>
              </div>
            )}
          </div>
        </div>
      )}
      {!fechado && <p style={{ fontSize: 12.5, color: C.faint, lineHeight: 1.7, marginTop: 24, marginBottom: 0 }}>Este mês ainda está em andamento. Quando ele fechar, a comparação com o mês anterior aparece aqui.</p>}
      <div style={{ height: 32 }} />
    </Modal>
  );
}

// Início › Evolução: calendário do mês. Cada dia é um quadradinho: mais lavanda = mais pago naquele dia; contorno tracejado âmbar = vence e ainda não foi pago; contorno coral = atrasado; ponto verde = hoje.
function CalendarioMesCard({ custos, mes, mesLabel, hidden, onAbrir = null }) {
  const [y, m] = mes.split("-").map(Number);
  const dias = daysInMonthOf(mes);
  const primeiroDow = new Date(y, m - 1, 1).getDay();
  const hoje = todayISO();
  const pagoDia = {}; const pendDia = {};
  custos.filter(c => c.mes === mes).forEach(c => {
    if (c.valorPago != null) {
      const dt = String(c.dataPagamento || c.vencimento || "");
      if (dt.slice(0, 7) === mes) { const d = Number(dt.slice(8, 10)); pagoDia[d] = (pagoDia[d] || 0) + Number(c.valorPago || 0); }
    } else {
      const dt = String(c.vencimento || "");
      if (dt.slice(0, 7) === mes) { const d = Number(dt.slice(8, 10)); (pendDia[d] = pendDia[d] || []).push(dt); }
    }
  });
  const maxPago = Math.max(0, ...Object.values(pagoDia));
  const diaMax = maxPago > 0 ? Number(Object.keys(pagoDia).find(k => pagoDia[k] === maxPago)) : null;
  const cel = [];
  for (let i = 0; i < primeiroDow; i++) cel.push(null);
  for (let d = 1; d <= dias; d++) cel.push(d);
  const iso = (d) => `${mes}-${String(d).padStart(2, "0")}`;
  return (
    <div className="in" style={{ background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: 20, display: "flex", flexDirection: "column" }}>
      <TituloCard Icone={Calendar} direita={mesLabel} mb={24}>Calendário do mês</TituloCard>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(7, 1fr)", gridTemplateRows: `auto repeat(${Math.ceil(cel.length / 7)}, minmax(38px, 1fr))`, gap: 8, flex: 1 }}>
        {["D", "S", "T", "Q", "Q", "S", "S"].map((l, i) => <div key={i} style={{ textAlign: "center", fontSize: 10, fontWeight: 700, color: C.faint, letterSpacing: 0.4 }}>{l}</div>)}
        {cel.map((d, i) => {
          if (d === null) return <div key={`v${i}`} />;
          const pago = pagoDia[d] || 0;
          const pend = pendDia[d];
          const atrasado = pend && iso(d) < hoje;
          const borda = pend ? (atrasado ? "1.5px solid #FF8A76" : "1.5px dashed #FFC53D") : "1.5px solid transparent";
          const fundo = pago > 0 ? `rgba(154,165,209,${(0.16 + 0.5 * Math.sqrt(pago / (maxPago || 1))).toFixed(2)})` : C.border;
          const dica = hidden ? `Dia ${d}` : `Dia ${d}${pago > 0 ? ` · pago ${fmtBRL(pago)}` : ""}${pend ? ` · ${pend.length} a pagar` : ""}`;
          return (
            <div key={d} title={dica} style={{ position: "relative", minHeight: 38, borderRadius: 10, background: fundo, border: borda, boxSizing: "border-box", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 12, fontWeight: 700, color: pago > 0 ? C.ink : C.muted }}>
              {d}
              {iso(d) === hoje && <span style={{ position: "absolute", bottom: 4, left: "50%", marginLeft: -2, width: 4, height: 4, borderRadius: 2, background: C.emerald }} />}
            </div>
          );
        })}
      </div>
      <div style={{ display: "flex", flexWrap: "wrap", alignItems: "center", gap: "8px 16px", marginTop: 20, fontSize: 10.5, color: C.faint, fontWeight: 600 }}>
        <span style={{ display: "flex", alignItems: "center", gap: 5 }}>menos<span style={{ display: "flex", gap: 2 }}>{[0.2, 0.4, 0.65].map(a => <span key={a} style={{ width: 11, height: 11, borderRadius: 3, background: `rgba(154,165,209,${a})` }} />)}</span>mais pago</span>
        <span style={{ display: "flex", alignItems: "center", gap: 5 }}><span style={{ width: 11, height: 11, borderRadius: 3, border: "1.5px dashed #FFC53D", boxSizing: "border-box" }} />a pagar</span>
        <span style={{ display: "flex", alignItems: "center", gap: 5 }}><span style={{ width: 11, height: 11, borderRadius: 3, border: "1.5px solid #FF8A76", boxSizing: "border-box" }} />atrasado</span>
      </div>
      {(onAbrir || diaMax !== null) && (
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: "4px 12px", marginTop: 18 }}>
          <div style={{ fontSize: 12, color: C.muted }}>{diaMax !== null ? <>Dia mais pesado: <strong style={{ color: C.ink }}>{String(diaMax).padStart(2, "0")}/{mes.slice(5, 7)}</strong>{hidden ? "" : <> · <span style={{ fontFamily: "'IBM Plex Mono', monospace" }}>{fmtBRL(maxPago)}</span></>}</> : null}</div>
          {onAbrir && <button type="button" className="tap" onClick={onAbrir} style={{ border: "none", background: "transparent", color: C.emerald, fontSize: 11, fontWeight: 800, letterSpacing: 0.6, textTransform: "uppercase", cursor: "pointer", padding: "6px 0" }}>Abrir calendário ›</button>}
        </div>
      )}
    </div>
  );
}

// Início › Evolução: quanto do mês já está comprometido com os Fixos e quanto é gasto variável (mesma conta do card "Custos por fonte": pago + a pagar).
function FixosVariaveisCard({ custos, fixos, mes, mesLabel, hidden }) {
  const ativos = (fixos || []).filter(f => f.ativo !== false);
  const ehFixo = (c) => (c.fixoId && ativos.some(f => f.id === c.fixoId)) || ativos.some(f => casaFixo(normDesc(c.descricao), normDesc(f.descricao), mes));
  const acc = { Fixos: { value: 0, pend: 0 }, "Variáveis": { value: 0, pend: 0 } };
  custos.filter(c => c.mes === mes).forEach(c => {
    const v = Number(c.valorPago ?? c.valorPrevisto ?? 0);
    const k = ehFixo(c) ? "Fixos" : "Variáveis";
    acc[k].value += v;
    if (c.valorPago == null) acc[k].pend += v;
  });
  const dados = Object.entries(acc).map(([name, a]) => ({ name, value: a.value, pend: a.pend })).filter(d => d.value > 0);
  const corDe = (n) => n === "Fixos" ? "#9AA5D1" : "#22D3EE";
  return (
    <div className="in" style={{ background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: 20, display: "flex", flexDirection: "column" }}>
      <TituloCard Icone={IcoBarras} direita={mesLabel} mb={4}>Fixos x variáveis</TituloCard>
      <div style={{ fontSize: 11.5, color: C.faint, marginBottom: 12 }}>Compromissos x gasto livre</div>
      {dados.length === 0 ? (
        <div style={{ color: C.muted, fontSize: 13, padding: "16px 0", textAlign: "center" }}>Sem custos lançados neste mês.</div>
      ) : (
        <div style={{ flex: 1, display: "flex", flexDirection: "column", justifyContent: "center" }}>
          <BarraEmpilhada rosca tamanho={300} espaco={14} dados={dados} corDe={corDe} hidden={hidden} totalLabel="Lançado (pago + a pagar)" nota={ativos.length > 0 ? "Fixos = os da sua lista de Fixos (por vínculo ou nome)." : "Cadastre seus Fixos para separar os compromissos do gasto livre."} />
        </div>
      )}
    </div>
  );
}

const mesDiff = (a, b) => (Number(b.slice(0, 4)) - Number(a.slice(0, 4))) * 12 + Number(b.slice(5, 7)) - Number(a.slice(5, 7));
const mesSomar = (mes, n) => { const [y, m] = mes.split("-").map(Number); const t = y * 12 + (m - 1) + n; return `${Math.floor(t / 12)}-${String(t % 12 + 1).padStart(2, "0")}`; };
const mesCurto = (mes) => `${MESES[Number(mes.slice(5, 7)) - 1].slice(0, 3).toLowerCase()}/${mes.slice(2, 4)}`;
function infoParcela(p, mes) {
  const total = Number(p.total) || 0;
  const atual = p.inicio ? mesDiff(p.inicio, mes) + 1 : 1;
  return { total, atual, faltam: Math.max(0, total - Math.max(atual, 0)), fim: p.inicio ? mesSomar(p.inicio, total - 1) : mes, status: atual < 1 ? "futura" : atual > total ? "quitada" : "ativa" };
}
function gastoDoLimite(l, custos, mes) {
  const n = normDesc(l.descricao || "");
  if (!n) return 0;
  return custos.filter(c => c.mes === mes && (normDesc(c.categoria || "") === n || normDesc(c.descricao || "").includes(n)))
    .reduce((s, c) => s + (Number(c.valorPago ?? c.valorPrevisto) || 0), 0);
}
function resumoCompromissos(comp, custos, mes) {
  const parc = comp.filter(x => x.tipo === "parcelamento").map(p => ({ p, i: infoParcela(p, mes) })).filter(x => x.i.status === "ativa");
  const lims = comp.filter(x => x.tipo === "limite").map(l => ({ l, gasto: gastoDoLimite(l, custos, mes) }));
  return {
    nParc: parc.length,
    doMes: parc.reduce((s, x) => s + (Number(x.p.valor) || 0), 0),
    depois: parc.reduce((s, x) => s + x.i.faltam * (Number(x.p.valor) || 0), 0),
    alerta: lims.filter(x => Number(x.l.valor) > 0 && x.gasto / Number(x.l.valor) >= 0.8).length,
    nLim: lims.length,
    nMetas: comp.filter(x => x.tipo === "meta").length,
    guardado: comp.filter(x => x.tipo === "meta").reduce((t, x) => t + (Number(x.guardado) || 0), 0)
  };
}

function EstadoVazio({ Icone = IcoLista, titulo, texto, acaoLabel, onAcao, compacto = false, card = true }) {
  return (
    <div style={{ display: "flex", flexDirection: "column", alignItems: "center", textAlign: "center", gap: 10, padding: compacto ? "14px 12px 6px" : "36px 20px", ...(card ? { border: `1px dashed ${C.border}`, borderRadius: 14, background: C.card } : {}) }}>
      <div style={{ width: compacto ? 38 : 46, height: compacto ? 38 : 46, borderRadius: 14, background: C.emeraldSoft, color: C.emerald, display: "flex", alignItems: "center", justifyContent: "center" }}><Icone size={22} color={C.emerald} /></div>
      <div style={{ fontSize: 15, fontWeight: 700, color: C.ink }}>{titulo}</div>
      {texto && <div style={{ fontSize: 13, lineHeight: 1.55, color: C.muted, maxWidth: 320 }}>{texto}</div>}
      {acaoLabel && onAcao && (
        <button type="button" className="tap" onClick={onAcao} style={{ marginTop: 6, border: `1px solid ${C.emerald}`, background: C.emeraldSoft, color: C.emerald, borderRadius: 999, padding: "10px 18px", fontSize: 12.5, fontWeight: 800, letterSpacing: 0.4, cursor: "pointer" }}>{acaoLabel}</button>
      )}
    </div>
  );
}

function CompromissosPane({ comp, custos, mes, mesLabel, hidden, onAdd, onUpdate, onRemove }) {
  const m = (v) => hidden ? "R$ •••••" : fmtBRL(v);
  const hojeMes = currentMonth();
  const parcelas = comp.filter(x => x.tipo === "parcelamento").map(p => ({ p, i: infoParcela(p, mes) }))
    .sort((a, b) => (a.i.faltam - b.i.faltam) || String(a.p.descricao).localeCompare(String(b.p.descricao)));
  const limites = comp.filter(x => x.tipo === "limite").map(l => ({ l, gasto: gastoDoLimite(l, custos, mes) }))
    .sort((a, b) => (b.gasto / (Number(b.l.valor) || 1)) - (a.gasto / (Number(a.l.valor) || 1)));
  const vazioP = { id: null, descricao: "", valor: "", atual: "1", total: "" };
  const vazioL = { id: null, descricao: "", valor: "" };
  const [fp, setFp] = useState(null);
  const [fl, setFl] = useState(null);
  const [fm, setFm] = useState(null);
  const metas = comp.filter(x => x.tipo === "meta").sort((a, b) => String(a.descricao).localeCompare(String(b.descricao)));
  const [busy, setBusy] = useState(false);
  const mini = { border: `1px solid ${C.border}`, background: C.page, color: C.muted, borderRadius: 9, padding: "6px 10px", fontSize: 12, fontWeight: 700, cursor: "pointer" };
  const salvarP = async (e) => {
    e.preventDefault();
    if (busy) return;
    const valor = parseValorBR(fp.valor);
    const total = parseInt(fp.total, 10);
    const atual = parseInt(fp.atual, 10);
    if (!fp.descricao.trim() || !isValorValido(valor) || !(total >= 1) || !(atual >= 1 && atual <= total)) { alert("Informe a descrição, o valor da parcela, o total e a parcela deste mês (de 1 até o total)."); return; }
    const payload = { tipo: "parcelamento", descricao: fp.descricao.trim(), valor, total, inicio: mesSomar(hojeMes, -(atual - 1)) };
    setBusy(true);
    try { if (fp.id) await onUpdate(fp.id, payload); else await onAdd(payload); setFp(null); } finally { setBusy(false); }
  };
  const salvarL = async (e) => {
    e.preventDefault();
    if (busy) return;
    const valor = parseValorBR(fl.valor);
    if (!fl.descricao.trim() || !isValorValido(valor)) { alert("Informe a categoria (ou nome) e o limite mensal."); return; }
    const payload = { tipo: "limite", descricao: fl.descricao.trim(), valor };
    setBusy(true);
    try { if (fl.id) await onUpdate(fl.id, payload); else await onAdd(payload); setFl(null); } finally { setBusy(false); }
  };
  const salvarM = async (e) => {
    e.preventDefault();
    if (busy) return;
    const alvo = parseValorBR(fm.alvo);
    const guardado = String(fm.guardado).trim() === "" ? 0 : parseValorBR(fm.guardado);
    if (!fm.descricao.trim() || !isValorValido(alvo) || !(guardado >= 0)) { alert("Informe o nome da meta e o valor alvo (maior que zero). O valor guardado pode ficar em branco."); return; }
    const payload = { tipo: "meta", descricao: fm.descricao.trim(), alvo, guardado, prazo: fm.prazo || "" };
    setBusy(true);
    try { if (fm.id) await onUpdate(fm.id, payload); else await onAdd(payload); setFm(null); } finally { setBusy(false); }
  };
  const remover = async (id, nome) => { if (await confirmar(`Remover "${nome}"?`, { okLabel: "Remover" })) await onRemove(id); };
  const card = { background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: 20, display: "flex", flexDirection: "column" };
  const linha = { padding: "16px 0", borderBottom: `1px solid ${C.border}` };
  return (
    <>
    <div className="grid2c" style={{ marginBottom: 20 }}>
      <div className="in" style={card}>
        <TituloCard Icone={IcoBarras} direita={parcelas.length ? `${parcelas.length} ${parcelas.length === 1 ? "parcela" : "parcelas"}` : null} mb={8}>Parcelas em andamento</TituloCard>
        {parcelas.length === 0 && !fp && <EstadoVazio card={false} compacto Icone={IcoBarras} titulo="Nenhuma parcela ainda" texto="Use para a Gibson, a Polo e o que mais estiver parcelado." acaoLabel="+ Nova parcela" onAcao={() => setFp(vazioP)} />}
        {parcelas.map(({ p, i }) => {
          const quit = i.status !== "ativa";
          const ultima = i.status === "ativa" && i.faltam === 0;
          // Liga a parcela ao custo do mês pelo nome (só leitura): paga, a pagar ou sem custo lançado.
          const nomeP = normDesc(p.descricao || "");
          const lanc = quit || !nomeP ? null : custos.find(c => c.mes === mes && normDesc(c.descricao || "").includes(nomeP));
          const sit = quit ? null : !lanc ? { t: "sem custo lançado", cor: C.faint } : lanc.valorPago != null ? { t: "paga neste mês", cor: C.emerald } : { t: "a pagar", cor: C.amber };
          return (
            <div key={p.id} style={linha}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 12 }}>
                <div style={{ fontWeight: 700, fontSize: 14.5, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{tituloBonito(p.descricao)}</div>
                <div style={{ fontFamily: "'Fraunces', serif", fontWeight: 700, fontSize: 16, flexShrink: 0 }}>{m(p.valor)}</div>
              </div>
              <div style={{ display: "flex", gap: 3, marginTop: 12, flexWrap: "nowrap" }}>
                {i.total <= 24 ? Array.from({ length: i.total }).map((_, k) => (
                  <div key={k} style={{ flex: 1, height: 8, borderRadius: 3, background: k < Math.min(i.atual, i.total) ? C.emerald : C.border }} />
                )) : (
                  <div style={{ flex: 1, height: 8, borderRadius: 4, background: C.border, overflow: "hidden" }}>
                    <div style={{ width: `${Math.min(100, Math.max(0, i.atual / i.total * 100))}%`, height: "100%", background: C.emerald }} />
                  </div>
                )}
              </div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, marginTop: 10, flexWrap: "wrap" }}>
                <div style={{ fontSize: 12, color: C.muted, lineHeight: 1.5 }}>
                  {quit ? (i.status === "futura" ? `começa em ${mesCurto(p.inicio)}` : `quitada em ${mesCurto(i.fim)}`) : `${i.atual} de ${i.total} · até ${mesCurto(i.fim)}`}
                  {!quit && !ultima && ` · faltam ${i.faltam}`}
                </div>
                <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                  {sit && <span style={{ fontSize: 10.5, fontWeight: 800, letterSpacing: 0.5, textTransform: "uppercase", color: sit.cor, border: `1px solid ${sit.cor}`, borderRadius: 999, padding: "3px 9px" }}>{sit.t}</span>}
                  {ultima && <span style={{ fontSize: 10.5, fontWeight: 800, letterSpacing: 0.5, textTransform: "uppercase", color: C.emerald, background: C.emeraldSoft, borderRadius: 999, padding: "4px 10px" }}>Última parcela</span>}
                  <button type="button" style={mini} onClick={() => setFp({ id: p.id, descricao: p.descricao, valor: fmtValorInput(p.valor), atual: String(Math.min(Math.max(infoParcela(p, hojeMes).atual, 1), i.total)), total: String(i.total) })}>Editar</button>
                  <button type="button" style={mini} onClick={() => remover(p.id, p.descricao)}>Remover</button>
                </div>
              </div>
            </div>
          );
        })}
        {fp ? (
          <form onSubmit={salvarP} style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginTop: 20 }}>
            <Field label="Descrição" span={2}><TextInput value={fp.descricao} onChange={e => setFp({ ...fp, descricao: e.target.value })} placeholder="Ex.: Gibson" /></Field>
            <Field label="Valor da parcela"><TextInput inputMode="decimal" value={fp.valor} onChange={e => setFp({ ...fp, valor: e.target.value })} placeholder="0,00" /></Field>
            <Field label="Total de parcelas"><TextInput inputMode="numeric" value={fp.total} onChange={e => setFp({ ...fp, total: e.target.value })} placeholder="12" /></Field>
            <Field label="Parcela deste mês" span={2}><TextInput inputMode="numeric" value={fp.atual} onChange={e => setFp({ ...fp, atual: e.target.value })} placeholder="1" /></Field>
            <div style={{ gridColumn: "span 2", display: "flex", gap: 10, justifyContent: "flex-end" }}>
              <button type="button" style={mini} onClick={() => setFp(null)}>Cancelar</button>
              <button type="submit" disabled={busy} style={{ ...addBtnStyle, padding: "10px 18px", fontSize: 13.5, boxShadow: "none" }}>{fp.id ? "Salvar" : "Adicionar"}</button>
            </div>
          </form>
        ) : parcelas.length > 0 && (
          <button type="button" className="tap" style={{ ...mini, marginTop: 20, alignSelf: "flex-start", padding: "10px 14px", fontSize: 13 }} onClick={() => setFp(vazioP)}>+ Nova parcela</button>
        )}
      </div>

      <div className="in" style={card}>
        <TituloCard Icone={IcoAlvo} direita={mesLabel} mb={8}>Limites do mês</TituloCard>
        {limites.length === 0 && !fl && <EstadoVazio card={false} compacto Icone={IcoAlvo} titulo="Nenhum limite definido" texto="Crie um por categoria (ex.: Gasolina, Mercado) e acompanhe o gasto do mês." acaoLabel="+ Novo limite" onAcao={() => setFl(vazioL)} />}
        {limites.map(({ l, gasto }) => {
          const lim = Number(l.valor) || 0;
          const pct = lim > 0 ? gasto / lim : 0;
          const cor = pct > 1 ? C.coral : pct >= 0.8 ? C.amber : C.emerald;
          return (
            <div key={l.id} style={linha}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 12 }}>
                <div style={{ fontWeight: 700, fontSize: 14.5, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{tituloBonito(l.descricao)}</div>
                <div style={{ fontSize: 12.5, color: C.muted, flexShrink: 0 }}><span style={{ fontFamily: "'Fraunces', serif", fontWeight: 700, fontSize: 16, color: pct > 1 ? C.coral : C.ink }}>{m(gasto)}</span> de {m(lim)}</div>
              </div>
              <div style={{ position: "relative", height: 8, borderRadius: 4, background: C.border, marginTop: 12 }}>
                <div style={{ width: `${Math.min(100, pct * 100)}%`, height: "100%", borderRadius: 4, background: cor }} />
                <div style={{ position: "absolute", left: "80%", top: -3, bottom: -3, width: 2, background: C.faint, opacity: 0.6, borderRadius: 1 }} />
              </div>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, marginTop: 10, flexWrap: "wrap" }}>
                <div style={{ fontSize: 12, color: pct > 1 ? C.coral : C.muted }}>{hidden ? "•••" : pct > 1 ? `passou ${fmtBRL(gasto - lim)}` : `${Math.round(pct * 100)}% usado · resta ${fmtBRL(lim - gasto)}`}</div>
                <div style={{ display: "flex", gap: 8 }}>
                  <button type="button" style={mini} onClick={() => setFl({ id: l.id, descricao: l.descricao, valor: fmtValorInput(l.valor) })}>Editar</button>
                  <button type="button" style={mini} onClick={() => remover(l.id, l.descricao)}>Remover</button>
                </div>
              </div>
            </div>
          );
        })}
        {fl ? (
          <form onSubmit={salvarL} style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginTop: 20 }}>
            <Field label="Categoria ou nome"><TextInput value={fl.descricao} onChange={e => setFl({ ...fl, descricao: e.target.value })} placeholder="Ex.: Gasolina" /></Field>
            <Field label="Limite mensal"><TextInput inputMode="decimal" value={fl.valor} onChange={e => setFl({ ...fl, valor: e.target.value })} placeholder="0,00" /></Field>
            <div style={{ gridColumn: "span 2", display: "flex", gap: 10, justifyContent: "flex-end" }}>
              <button type="button" style={mini} onClick={() => setFl(null)}>Cancelar</button>
              <button type="submit" disabled={busy} style={{ ...addBtnStyle, padding: "10px 18px", fontSize: 13.5, boxShadow: "none" }}>{fl.id ? "Salvar" : "Adicionar"}</button>
            </div>
          </form>
        ) : limites.length > 0 && (
          <button type="button" className="tap" style={{ ...mini, marginTop: 20, alignSelf: "flex-start", padding: "10px 14px", fontSize: 13 }} onClick={() => setFl(vazioL)}>+ Novo limite</button>
        )}
      </div>
    </div>
    <div className="in" style={{ ...card, marginBottom: 20 }}>
      <TituloCard Icone={IcoAlvo} direita={metas.length ? `${metas.length} ${metas.length === 1 ? "meta" : "metas"}` : null} mb={8}>Metas</TituloCard>
      {metas.length === 0 && !fm && <EstadoVazio card={false} compacto Icone={IcoAlvo} titulo="Nenhuma meta ainda" texto="Crie uma para juntar um valor até certo mês (equipamento, viagem, reserva) e acompanhe quanto falta." acaoLabel="+ Nova meta" onAcao={() => setFm({ id: null, descricao: "", alvo: "", guardado: "", prazo: "" })} />}
      {metas.map(x => {
        const alvo = Number(x.alvo) || 0, gu = Number(x.guardado) || 0;
        const pct = alvo > 0 ? Math.min(1, gu / alvo) : 0;
        const falta = Math.max(0, alvo - gu);
        const n = x.prazo ? mesDiff(hojeMes, x.prazo) + 1 : 0;
        return (
          <div key={x.id} style={linha}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 12 }}>
              <div style={{ fontWeight: 700, fontSize: 14.5, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{tituloBonito(x.descricao)}</div>
              <div style={{ fontSize: 12.5, color: C.muted, flexShrink: 0 }}><span style={{ fontFamily: "'Fraunces', serif", fontWeight: 700, fontSize: 16, color: C.ink }}>{m(gu)}</span> de {m(alvo)}</div>
            </div>
            <div style={{ height: 8, borderRadius: 4, background: C.border, marginTop: 12, overflow: "hidden" }}><div style={{ width: `${pct * 100}%`, height: "100%", background: C.emerald, borderRadius: 4 }} /></div>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 10, marginTop: 10, flexWrap: "wrap" }}>
              <div style={{ fontSize: 12, color: C.muted, lineHeight: 1.5 }}>
                {falta <= 0 ? "Meta alcançada" : `${Math.round(pct * 100)}% · faltam ${hidden ? "•••" : fmtBRL(falta)}`}
                {falta > 0 && x.prazo && (n >= 1 ? ` · até ${mesCurto(x.prazo)}${hidden ? "" : ` · ${fmtBRL(falta / n)} por mês`}` : ` · prazo ${mesCurto(x.prazo)} já passou`)}
              </div>
              <div style={{ display: "flex", gap: 8 }}>
                <button type="button" style={mini} onClick={() => setFm({ id: x.id, descricao: x.descricao, alvo: fmtValorInput(x.alvo), guardado: gu ? fmtValorInput(gu) : "", prazo: x.prazo || "" })}>Editar</button>
                <button type="button" style={mini} onClick={() => remover(x.id, x.descricao)}>Remover</button>
              </div>
            </div>
          </div>
        );
      })}
      {fm ? (
        <form onSubmit={salvarM} style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14, marginTop: 20 }}>
          <Field label="Nome da meta" span={2}><TextInput value={fm.descricao} onChange={e => setFm({ ...fm, descricao: e.target.value })} placeholder="Ex.: Pedaleira" /></Field>
          <Field label="Valor alvo"><TextInput inputMode="decimal" value={fm.alvo} onChange={e => setFm({ ...fm, alvo: e.target.value })} placeholder="0,00" /></Field>
          <Field label="Já guardado"><TextInput inputMode="decimal" value={fm.guardado} onChange={e => setFm({ ...fm, guardado: e.target.value })} placeholder="0,00" /></Field>
          <Field label="Prazo (opcional)" span={2}><TextInput type="month" value={fm.prazo} onChange={e => setFm({ ...fm, prazo: e.target.value })} /></Field>
          <div style={{ gridColumn: "span 2", display: "flex", gap: 10, justifyContent: "flex-end" }}>
            <button type="button" style={mini} onClick={() => setFm(null)}>Cancelar</button>
            <button type="submit" disabled={busy} style={{ ...addBtnStyle, padding: "10px 18px", fontSize: 13.5, boxShadow: "none" }}>{fm.id ? "Salvar" : "Adicionar"}</button>
          </div>
        </form>
      ) : metas.length > 0 && (
        <button type="button" className="tap" style={{ ...mini, marginTop: 20, alignSelf: "flex-start", padding: "10px 14px", fontSize: 13 }} onClick={() => setFm({ id: null, descricao: "", alvo: "", guardado: "", prazo: "" })}>+ Nova meta</button>
      )}
    </div>
    </>
  );
}

// Sobra em Dinheiro dos meses anteriores (dinheiro vivo é físico: o que sobra passa para o mês seguinte).
// Conta a partir de "Contar a partir de" (ou do 1º mês com dados); a sobra negativa vale zero (foi coberta por outra fonte).
// Só informativo: não entra no saldo do mês, nos totais, na Projeção nem no Anual.
function sobraDinheiro(custos, receitas, depositos, mesAtual, inicio) {
  const meses = [...custos, ...receitas, ...depositos].map(x => x.mes).filter(Boolean);
  if (!meses.length) return 0;
  let m = (inicio && /^\d{4}-\d{2}$/.test(inicio)) ? inicio : meses.reduce((a, b) => (a < b ? a : b));
  let carry = 0, guarda = 0;
  while (m < mesAtual && guarda++ < 240) {
    let mov = 0;
    custos.forEach(c => { if (c.mes === m && c.status === "Pago" && contaDaFonte(c.fonte || "—") === "Dinheiro") mov -= Number(c.valorPago || 0); });
    receitas.forEach(r => { if (r.mes === m && contaDaFonte(r.contaDestino || "—") === "Dinheiro") mov += Number(r.valorRecebido || 0); });
    depositos.forEach(r => {
      if (r.mes !== m || r.status !== "Recebido") return;
      const v = Number(r.valorRecebido || 0);
      if (contaDaFonte(r.contaDestino || "—") === "Dinheiro") mov += v;
      mov -= v;
    });
    carry = Math.max(0, carry + mov);
    const [y, mo] = m.split("-").map(Number);
    m = mo === 12 ? `${y + 1}-01` : `${y}-${String(mo + 1).padStart(2, "0")}`;
  }
  return Math.round(carry * 100) / 100;
}

function DashboardTab({ jumpTarget = null, onConsumeJump = () => {}, custos, depositos = [], receitas, demandas, onNavigate, onConcluirDemanda, onExcluirDemanda, dispVer = 0, inicioContagem, fixos = [], recRec = [], compromissos = [], onAddComp = () => {}, onUpdateComp = () => {}, onRemoveComp = () => {}, topo = null, onAbrirCentral, central = { itens: [], parados: [], nUrgentes: 0 }, agenda = { hoje: [], amanha: [] } }) {
  const [hidden, setHiddenRaw] = useState(() => valoresOcultos);
  const setHidden = (fn) => setHiddenRaw(h => { const v = typeof fn === "function" ? fn(h) : fn; valoresOcultos = v; return v; });
  const [saldoAberto, setSaldoAberto] = useState(false);
  const [analise, setAnalise] = useState(() => (jumpTarget && jumpTarget.analise) || "evolucao");
  useEffect(() => { try { const p = document.getElementById("pt-analises"); const el = p && p.querySelector('[aria-selected="true"]'); if (p && el && p.scrollWidth > p.clientWidth) p.scrollLeft = Math.max(0, el.offsetLeft - 40); } catch (e) { /* sem rolagem */ } }, [analise]);
  useEffect(() => {
    if (!jumpTarget) return;
    onConsumeJump();
    if (jumpTarget.analise) setTimeout(() => { const el = document.getElementById("pt-analises"); if (el && el.scrollIntoView) el.scrollIntoView({ behavior: "smooth", block: "start" }); }, 120);
  }, []);
  const [obsAberto, setObsAberto] = useState(false);
  const [fechamentoAberto, setFechamentoAberto] = useState(false);
  const [pulsarAtencao, setPulsarAtencao] = useState(false);
  const qtdAtencaoAnt = useRef(null);
  // Mês exibido nos cartões do Início (padrão: o mês corrente). "Precisa de atenção" e "Agenda" continuam sendo de hoje.
  // null = acompanha o mês corrente (se o app ficar aberto na virada do mês, ele muda sozinho).
  const [mesEscolhido, setMesEscolhido] = useState(null);
  const mesAtual = mesEscolhido || currentMonth();
  const ehMesCorrente = !mesEscolhido;
  const escolherMes = (m) => setMesEscolhido(m === currentMonth() ? null : m);
  const [showSeletorMes, setShowSeletorMes] = useState(false);
  // Fixos que vencem em até 7 dias (ou já venceram) e ainda não foram lançados neste mês. Só exibição: nada é gravado.
  const fixosAVencer = useMemo(() => {
    if (!ehMesCorrente || fixos.length === 0) return [];
    const limite = new Date().getDate() + 7;
    return fixosPendentes(fixos, custos, mesAtual).faltam.filter(f => (f.dia || 0) <= limite);
  }, [fixos, custos, mesAtual, ehMesCorrente, dispVer]);
  const semLancamentos = ehMesCorrente && !custos.some(c => c.mes === mesAtual) && !receitas.some(r => r.mes === mesAtual);
  const ano = parseInt(mesAtual.split("-")[0], 10);
  const mesNumVisto = parseInt(mesAtual.split("-")[1], 10);
  const mesAnterior = shiftMonth(mesAtual, -1);
  const proximos30Todos = useAtencao(custos, demandas, 30);
  // "Precisa de atenção" = só o que já passou do prazo. "Agenda" = tudo que vem pela frente
  // (consultas, demandas e custos a vencer) em ordem de data, sem repetir itens entre os dois cartões.
  const atencao = useMemo(() => proximos30Todos.filter(i => i.atrasado), [proximos30Todos]);
  const proximos30 = useMemo(() => proximos30Todos.filter(i => !i.atrasado), [proximos30Todos]);
  const ritmo = useRitmoMes(custos, mesAtual);
  useEffect(() => {
    if (qtdAtencaoAnt.current !== null && central.nUrgentes > qtdAtencaoAnt.current) { setPulsarAtencao(true); const t = setTimeout(() => setPulsarAtencao(false), 1600); qtdAtencaoAnt.current = central.nUrgentes; return () => clearTimeout(t); }
    qtdAtencaoAnt.current = central.nUrgentes;
  }, [central.nUrgentes]);

  const receitasComparativo = useMemo(() => {
    // Grouped by título (like the donut next to it): two "BC" records become one "BC" bar.
    const map = new Map();
    receitas.filter(r => r.mes === mesAtual).forEach(r => {
      const nome = (r.descricao || "Outras").toUpperCase();
      const g = map.get(nome) || { nome, Previsto: 0, Recebido: 0, Pendente: false };
      g.Previsto += Number(r.valorPrevisto || 0);
      g.Recebido += Number(r.valorRecebido || 0);
      if (r.status !== "Recebido") g.Pendente = true;
      map.set(nome, g);
    });
    return [...map.values()].sort((a, b) => b.Previsto - a.Previsto).slice(0, 6);
  }, [receitas, mesAtual]);

  const saldosPorMes = useMemo(() => MESES.map((_, idx) => {
    const mesKey = `${ano}-${String(idx + 1).padStart(2, "0")}`;
    const pago = custos.filter(c => c.mes === mesKey).reduce((s, c) => s + Number(c.valorPago || 0), 0);
    const recebido = receitas.filter(r => r.mes === mesKey).reduce((s, r) => s + Number(r.valorRecebido || 0), 0);
    return recebido - pago;
  }), [custos, receitas, ano]);

  const kpis = useMemo(() => {
    const cs = custos.filter(c => c.mes === mesAtual);
    const rs = receitas.filter(r => r.mes === mesAtual);
    const totalPrevisto = cs.reduce((s, c) => s + Number(c.valorPrevisto || 0), 0);
    const totalPago = cs.reduce((s, c) => s + Number(c.valorPago || 0), 0);
    const totalRecebido = rs.reduce((s, r) => s + Number(r.valorRecebido || 0), 0);
    return { totalPrevisto, totalPago, totalRecebido, saldo: totalRecebido - totalPago, pctUsado: totalPrevisto > 0 ? (totalPago / totalPrevisto) * 100 : 0 };
  }, [custos, receitas, mesAtual]);

  // Trend comparisons use "até o mesmo dia do mês" on both sides — comparing
  // this month's running total (partial, since the month isn't over) against
  // a FULL previous month always makes the current month look artificially
  // better early on and worse near the end. Same fix as Ritmo do mês, applied
  // to the Pago/Recebido/Saldo trend indicators.
  const diaCorte = ritmo.diaRef;
  const diaCorteAnterior = Math.min(diaCorte, daysInMonthOf(mesAnterior));
  const pagoAteDiaAtual = useMemo(() => pagoAteDia(custos, mesAtual, diaCorte), [custos, mesAtual, diaCorte]);
  const pagoAteDiaAnterior = useMemo(() => pagoAteDia(custos, mesAnterior, diaCorteAnterior), [custos, mesAnterior, diaCorteAnterior]);
  const recebidoAteDiaAtual = useMemo(() => recebidoAteDia(receitas, mesAtual, diaCorte), [receitas, mesAtual, diaCorte]);
  const recebidoAteDiaAnterior = useMemo(() => recebidoAteDia(receitas, mesAnterior, diaCorteAnterior), [receitas, mesAnterior, diaCorteAnterior]);
  const pctChange = (atual, anterior) => (anterior > 0 ? ((atual - anterior) / anterior) * 100 : null);
  const pagoTrendPct = pctChange(pagoAteDiaAtual, pagoAteDiaAnterior);
  const recebidoTrendPct = pctChange(recebidoAteDiaAtual, recebidoAteDiaAnterior);
  const saldoAteDiaAtual = recebidoAteDiaAtual - pagoAteDiaAtual;
  const saldoAteDiaAnterior = recebidoAteDiaAnterior - pagoAteDiaAnterior;

  // Saldo por fonte: current month's net movement per payment source (custos'
  // "fonte" field, receitas' "contaDestino" field), only fontes that actually
  // had movement this month. The warning sums ALL pending custos tied to a
  // fonte (not just the next one), so a fonte with several upcoming bills
  // doesn't under-warn.
  const pixMes = useMemo(() => resumoPix(custos, mesAtual), [custos, mesAtual]);
  const saldoPorFonte = useMemo(() => {
    const map = {};
    const get = (f) => (map[f] || (map[f] = { recebido: 0, pago: 0, pendente: 0, itensPendentes: [], meios: {}, depositoSaida: 0, depositoEntrada: 0 }));
    custos.filter(c => c.mes === mesAtual).forEach(c => {
      const f = get(contaDaFonte(c.fonte || "—"));
      if (c.status === "Pago") {
        f.pago += Number(c.valorPago || 0);
        if (c.fonte !== contaDaFonte(c.fonte)) f.meios[c.fonte] = (f.meios[c.fonte] || 0) + Number(c.valorPago || 0);
      } else {
        const v = Number(c.valorPrevisto || 0);
        f.pendente += v;
        f.itensPendentes.push({ descricao: c.descricao, valor: v, vencimento: c.vencimento });
      }
    });
    receitas.filter(r => r.mes === mesAtual).forEach(r => {
      get(contaDaFonte(r.contaDestino || "—")).recebido += Number(r.valorRecebido || 0);
    });
    // Received "Depósito …": leaves Dinheiro and enters the receita's conta (net zero overall).
    depositos.filter(r => r.mes === mesAtual && r.status === "Recebido").forEach(r => {
      const v = Number(r.valorRecebido || 0);
      const dest = get(contaDaFonte(r.contaDestino || "—"));
      dest.recebido += v; dest.depositoEntrada += v;
      const din = get("Dinheiro");
      din.pago += v; din.depositoSaida += v;
    });
    const sobraDin = fase(5) ? sobraDinheiro(custos, receitas, depositos, mesAtual, inicioContagem) : 0;
    if (sobraDin > 0) get("Dinheiro").sobra = sobraDin;
    return Object.entries(map)
      .map(([fonte, v]) => {
        const saldo = v.recebido - v.pago + (v.sobra || 0);
        const saldoProjetado = saldo - v.pendente;
        return { fonte, ...v, saldo, saldoProjetado, vaiNegativar: v.pendente > 0 && saldoProjetado < 0 };
      })
      .filter(f => f.recebido > 0 || f.pago > 0 || f.pendente > 0 || f.sobra > 0)
      .sort((a, b) => (a.vaiNegativar !== b.vaiNegativar ? (a.vaiNegativar ? -1 : 1) : b.saldo - a.saldo));
  }, [custos, depositos, receitas, mesAtual, inicioContagem]);

  const porFonte = useMemo(() => {
    const map = {};
    custos.filter(c => c.mes === mesAtual).forEach(c => {
      const v = Number(c.valorPago ?? c.valorPrevisto ?? 0);
      const k = contaDaFonte(c.fonte);
      const m = map[k] || (map[k] = { value: 0, pend: 0 });
      m.value += v;
      if (c.valorPago == null) m.pend += v;
    });
    return Object.entries(map).map(([name, m]) => ({ name, value: m.value, pend: m.pend })).filter(x => x.value > 0).sort((a, b) => b.value - a.value);
  }, [custos, mesAtual]);
  const meiosMes = useMemo(() => notasMeios(custos.filter(c => c.mes === mesAtual)), [custos, mesAtual]);

  const porCategoria = useMemo(() => {
    const map = {};
    receitas.filter(r => r.mes === mesAtual).forEach(r => {
      const v = Number(r.valorRecebido ?? r.valorPrevisto ?? 0);
      const key = (r.descricao || "Outras").toUpperCase();
      map[key] = (map[key] || 0) + v;
    });
    return Object.entries(map).map(([name, value]) => ({ name, value })).sort((a, b) => b.value - a.value);
  }, [receitas, mesAtual]);

  // Rosca: com mais de 7 títulos, os menores viram "Demais" (a paleta só tem 8 cores).
  const porCategoriaRosca = useMemo(() => {
    if (porCategoria.length <= 7) return porCategoria;
    const resto = porCategoria.slice(6).reduce((t, d) => t + d.value, 0);
    return [...porCategoria.slice(0, 6), { name: "Demais", value: resto }];
  }, [porCategoria]);

  const catColor = useMemo(() => {
    // Cor do título = cor da conta de destino (a mesma da aba Receitas); com mais de uma conta, vale a de maior valor.
    const porConta = {};
    receitas.filter(r => r.mes === mesAtual).forEach(r => {
      const t = (r.descricao || "Outras").toUpperCase();
      const v = Number(r.valorRecebido ?? r.valorPrevisto ?? 0);
      porConta[t] = porConta[t] || {};
      porConta[t][r.contaDestino] = (porConta[t][r.contaDestino] || 0) + v;
    });
    // Dois títulos na mesma conta não podem ficar com a mesma cor (a legenda ficaria ambígua): o de menor valor ganha uma cor livre
    // da paleta que não seja de nenhuma conta em uso (assim as outras seguem iguais às da aba Receitas).
    const total = (t) => Object.values(porConta[t] || {}).reduce((x, v) => x + v, 0);
    const ordem = Object.keys(porConta).sort((x, y) => total(y) - total(x));
    const pref = {};
    ordem.forEach(t => { const contas = Object.entries(porConta[t]).sort((x, y) => y[1] - x[1]); pref[t] = fonteColorIn(contas.length ? contas[0][0] : undefined); });
    const reservadas = new Set(Object.values(pref));
    const mapa = {}; const usadas = new Set();
    ordem.forEach(t => {
      let cor = pref[t];
      if (usadas.has(cor)) cor = PALETTE_IN.find(c => !usadas.has(c) && !reservadas.has(c)) || PALETTE_IN.find(c => !usadas.has(c)) || cor;
      usadas.add(cor); mapa[t] = cor;
    });
    return (name) => mapa[name] || fonteColorIn(undefined);
  }, [receitas, mesAtual]);

  const tendencia = useMemo(() => {
    const out = [];
    for (let i = 5; i >= 0; i--) {
      const d = new Date(ano, mesNumVisto - 1 - i, 1);
      const mesKey = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
      const pago = custos.filter(c => c.mes === mesKey).reduce((s, c) => s + Number(c.valorPago || 0), 0);
      const recebido = receitas.filter(r => r.mes === mesKey).reduce((s, r) => s + Number(r.valorRecebido || 0), 0);
      out.push({ mes: MESES_ABR[d.getMonth()], mesKey, sel: mesKey === mesAtual, Pago: pago, Recebido: recebido, fora: !!inicioContagem && mesKey < inicioContagem });
    }
    // Meses anteriores ao início da contagem não entram quando já há 3 ou mais meses válidos (sem faixas vazias).
    const dentro = out.filter(d => !d.fora);
    return dentro.length >= 3 ? dentro : out;
  }, [custos, receitas, inicioContagem, ano, mesNumVisto]);

  // Ranked by descrição, not by record: a cost split across fontes (one record
  // per fonte, same descrição) counts as ONE cost with its combined value.
  const topCustos = useMemo(() => {
    const grupos = new Map();
    for (const c of custos.filter(c => c.mes === mesAtual)) {
      const key = (c.descricao || "").trim().toLowerCase();
      const v = Number(c.valorPago ?? c.valorPrevisto ?? 0);
      const g = grupos.get(key) || { id: key, descricao: c.descricao, valor: 0, fontes: [] };
      g.valor += v;
      const fc = contaDaFonte(c.fonte);
      if (fc && !g.fontes.includes(fc)) g.fontes.push(fc);
      grupos.set(key, g);
    }
    return [...grupos.values()].sort((a, b) => b.valor - a.valor).slice(0, 7);
  }, [custos, mesAtual]);
  const topMax = Math.max(1, ...topCustos.map(c => c.valor));
  // "vs habitual": item bem acima do que ele mesmo costuma custar (média dos 3 meses anteriores ao mês visto). Só leitura.
  const habitualDe = useMemo(() => {
    const out = {};
    const [a0, m0] = mesAtual.split("-").map(Number);
    const prev = [1, 2, 3].map(i => { const d = new Date(a0, m0 - 1 - i, 1); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`; });
    topCustos.forEach(t => {
      const n = normDesc(t.descricao);
      const vals = prev.map(m => custos.filter(c => c.mes === m && normDesc(c.descricao) === n).reduce((sum, c) => sum + Number(c.valorPago ?? c.valorPrevisto ?? 0), 0)).filter(v => v > 0);
      if (vals.length < 2) return;
      const media = vals.reduce((x, y) => x + y, 0) / vals.length;
      if (t.valor > media * 1.25 && t.valor - media >= 50) out[t.id] = Math.round((t.valor / media - 1) * 100);
    });
    return out;
  }, [custos, mesAtual, topCustos]);

  const projecao = useMemo(() => {
    const cs = custos.filter(c => c.mes === mesAtual);
    const rs = receitas.filter(r => r.mes === mesAtual);
    const pago = cs.reduce((t, c) => t + Number(c.valorPago || 0), 0);
    const aPagar = cs.filter(c => c.status !== "Pago").reduce((t, c) => t + (Number(c.valorPrevisto || 0) > 0 ? Number(c.valorPrevisto) : estimativaSemValor(c, custos, mesAnterior)), 0);
    const recebido = rs.reduce((t, r) => t + Number(r.valorRecebido || 0), 0);
    const aReceber = rs.filter(r => r.status !== "Recebido").reduce((t, r) => t + Math.max(0, Number(r.valorPrevisto || 0) - Number(r.valorRecebido || 0)), 0);
    const previstoRec = rs.reduce((t, r) => t + Number(r.valorPrevisto || 0), 0);
    const estimados = cs.filter(c => c.status !== "Pago" && !(Number(c.valorPrevisto || 0) > 0)).map(c => ({ id: c.id, descricao: c.descricao, valor: estimativaSemValor(c, custos, mesAnterior) })).filter(x => x.valor > 0);
    return { pago, aPagar, recebido, aReceber, previstoRec, estimados, saldoProjetado: (recebido + aReceber) - (pago + aPagar) };
  }, [custos, receitas, mesAtual, mesAnterior]);
  // Fixos ainda não lançados neste mês entram na projeção como ESTIMATIVA (usa o valor pago esperado, se houver).
  // Fixos sem valor (ex.: Unimed, Gibson) ficam de fora e são avisados.
  const fixosFaltam = useMemo(() => ehMesCorrente ? fixosPendentes(fixos, custos, mesAtual).faltam : [], [fixos, custos, mesAtual, ehMesCorrente, dispVer]);
  // Sem valor cadastrado, a estimativa usa o lançamento do mês anterior com o mesmo nome (é o mesmo valor que o "Lançar" sugere).
  const valorAnteriorFixo = (f) => { const a = custos.find(c => c.mes === mesAnterior && normDesc(c.descricao) === normDesc(f.descricao)); return a ? Number(a.valorPrevisto || a.valorPago || 0) : 0; };
  const valorFixoCad = (f) => Number(f.valorPago || f.valor || 0);
  const valorFixo = (f) => valorFixoCad(f) > 0 ? valorFixoCad(f) : valorAnteriorFixo(f);
  const fixosEst = fixosFaltam.reduce((t, f) => t + valorFixo(f), 0);
  const fixosSemValor = fixosFaltam.filter(f => !(valorFixo(f) > 0));
  const fixosPeloAnterior = fixosFaltam.filter(f => !(valorFixoCad(f) > 0) && valorAnteriorFixo(f) > 0);
  // Receitas habituais (mesmo título do mês anterior) ainda não lançadas neste mês entram como ESTIMATIVA de entrada.
  const receitasEst = useMemo(() => {
    if (!ehMesCorrente) return { total: 0, itens: [] };
    const itens = esperadasReceitas(receitas, recRec, mesAtual).map(g => ({ titulo: g.titulo, valor: g.valor,
      detalhe: g.faltam ? `faltam ${g.faltam} de ${BC_REGRA.vezes} × ${fmtBRL(g.unidade)}` : fase(5) && (recRec || []).some(x => x.ativo !== false) ? "valor da lista de recorrentes" : "valor do mês anterior" }));
    return { total: itens.reduce((a, i) => a + i.valor, 0), itens };
  }, [receitas, recRec, mesAtual, ehMesCorrente, dispVer]);
  const receitasEstTotal = receitasEst.total;
  const saldoEstimado = projecao.saldoProjetado + receitasEstTotal - fixosEst;
  const projMax = Math.max(1, projecao.recebido + projecao.aReceber + receitasEstTotal, projecao.pago + projecao.aPagar + fixosEst);
  const projQuitado = projecao.aPagar === 0 && fixosEst === 0 && receitasEstTotal === 0 && projecao.aReceber === 0 && (projecao.pago + projecao.recebido) > 0;
  const projEstimada = fixosEst > 0 || receitasEstTotal > 0 || projecao.estimados.length > 0;
  // Notas da projeção (abrem no modal "Observações"): receitas esperadas, fixos estimados e fixos sem valor.
  const nObs = [receitasEstTotal > 0, fixosEst > 0, projecao.estimados.length > 0, fixosSemValor.length > 0].filter(Boolean).length;
  const projTemDados = (projecao.pago + projecao.recebido + projecao.aPagar + projecao.aReceber + fixosEst + receitasEstTotal) > 0;

  // "Próximos dias": fixos a lançar + custos e tarefas que vêm pela frente, tudo em ordem de data.
  const proximosDias = useMemo(() => {
    const lista = proximos30.map(i => ({
      id: i.id, tipo: i.tab === "demandas" ? "Tarefa" : "Custo", label: i.label, data: i.data,
      sub: rotuloAgenda(i), tab: i.tab, rawId: i.rawId, valor: i.tab === "custos" ? i.valor : undefined
    }));
    fixosFaltam.forEach(f => {
      const data = vencimentoDoFixo(f, mesAtual);
      const d = diasAteVenc(data);
      lista.push({
        id: `f-${f.id || f.descricao}`, tipo: "Fixo", label: f.descricao, data, fixo: true, fixoRef: f, valor: valorFixo(f) > 0 ? valorFixo(f) : null, estimado: !(valorFixoCad(f) > 0) && valorFixo(f) > 0,
        sub: d < 0 ? `a lançar · venceu há ${-d} ${-d === 1 ? "dia" : "dias"}` : d === 0 ? "a lançar · vence hoje" : d === 1 ? "a lançar · vence amanhã" : `a lançar · vence em ${d} dias`
      });
    });
    // Mesmo dia: maior valor primeiro (tarefa e item sem valor vêm depois), depois nome.
    return lista.sort((a, b) => String(a.data).localeCompare(String(b.data)) || (Number(b.valor || 0) - Number(a.valor || 0)) || String(a.label).localeCompare(String(b.label)));
  }, [proximos30, fixosFaltam, mesAtual]);

  // No mês corrente, compara até o MESMO DIA dos dois meses (mês anterior inteiro x mês atual parcial enganava: "−67%" era só mês incompleto).
  const diaCorteComp = ehMesCorrente ? Number(todayISO().slice(8, 10)) : null;
  const comparativo = useMemo(() => {
    const diaDe = (c) => Number(String(c.dataPagamento || c.vencimento || "").slice(8, 10)) || 0;
    const soma = (mes, fonte) => custos.filter(c => c.mes === mes && contaDaFonte(c.fonte) === fonte && (diaCorteComp === null || diaDe(c) <= diaCorteComp)).reduce((t, c) => t + Number(c.valorPago ?? c.valorPrevisto ?? 0), 0);
    return FONTES.map(f => ({ fonte: f, Atual: soma(mesAtual, f), Anterior: soma(mesAnterior, f) })).filter(r => r.Atual > 0 || r.Anterior > 0);
  }, [custos, mesAtual, mesAnterior, diaCorteComp]);
  // Ranked by the change in R$ (a % on a tiny base, like R$ 299, is just noise).
  const variacoes = comparativo
    .map(r => ({ fonte: r.fonte, delta: r.Atual - r.Anterior, pct: r.Anterior > 0 ? ((r.Atual - r.Anterior) / r.Anterior) * 100 : null }))
    .filter(r => Math.abs(r.delta) > 0.005)
    .sort((a, b) => Math.abs(b.delta) - Math.abs(a.delta));

  // Months before the chosen "contar a partir de" month don't enter the sum
  // (and aren't drawn), so months with incomplete history can't distort it.
  const inicioIdx = inicioIdxDoAno(inicioContagem, ano);
  const acumulado = useMemo(() => {
    let cum = 0;
    const mesIdx = mesNumVisto - 1;
    return MESES_ABR.map((m, i) => {
      if (i < inicioIdx) return { mes: m, Acumulado: null };
      cum += saldosPorMes[i];
      return { mes: m, Acumulado: i <= mesIdx ? cum : null };
    });
  }, [saldosPorMes, inicioIdx, mesNumVisto]);
  const acumAtual = [...acumulado].reverse().find(d => d.Acumulado !== null)?.Acumulado ?? 0;
  const acumColor = acumAtual < 0 ? C.coral : C.emerald;

  // Curva do saldo dia a dia (recebido − pago até cada dia): este mês contra o mês anterior.
  const curva = useMemo(() => {
    const nA = daysInMonthOf(mesAtual), nB = daysInMonthOf(mesAnterior);
    const hojeDia = ehMesCorrente ? Math.min(new Date().getDate(), nA) : nA;
    const rows = [];
    for (let d = 1; d <= Math.max(nA, nB); d++) {
      rows.push({
        dia: d,
        atual: d <= hojeDia ? recebidoAteDia(receitas, mesAtual, d) - pagoAteDia(custos, mesAtual, d) : null,
        anterior: d <= nB ? recebidoAteDia(receitas, mesAnterior, d) - pagoAteDia(custos, mesAnterior, d) : null
      });
    }
    return { rows, hojeDia };
  }, [custos, receitas, mesAtual, mesAnterior, ehMesCorrente]);

  // Movimento acumulado por conta (entradas − saídas pagas, mês a mês desde "contar a partir de").
  // É movimento, não saldo bancário: não há saldo inicial cadastrado.
  const movConta = useMemo(() => {
    const cum = { "Conta Salário": 0, "Conta Corrente": 0, "Dinheiro": 0 };
    const usadas = new Set();
    const rows = [];
    for (let i = inicioIdx; i < mesNumVisto; i++) {
      const mk = `${ano}-${String(i + 1).padStart(2, "0")}`;
      custos.filter(c => c.mes === mk && c.status === "Pago").forEach(c => { const k = contaDaFonte(c.fonte); if (k in cum) { cum[k] -= Number(c.valorPago || 0); usadas.add(k); } });
      receitas.filter(r => r.mes === mk).forEach(r => { const k = contaDaFonte(r.contaDestino); if (k in cum) { cum[k] += Number(r.valorRecebido || 0); usadas.add(k); } });
      depositos.filter(r => r.mes === mk && r.status === "Recebido").forEach(r => {
        const v = Number(r.valorRecebido || 0); const k = contaDaFonte(r.contaDestino);
        if (k in cum) { cum[k] += v; usadas.add(k); }
        cum["Dinheiro"] -= v; usadas.add("Dinheiro");
      });
      rows.push({ mes: MESES_ABR[i], ...cum });
    }
    return { rows, contas: ["Conta Salário", "Conta Corrente", "Dinheiro"].filter(k => usadas.has(k)) };
  }, [custos, receitas, depositos, inicioIdx, mesNumVisto, ano]);

  const mesLabel = monthLabel(mesAtual);

  // Números-chave de cada aba das Análises.
  const tilesAnalise = (() => {
    if (analise === "compromissos") {
      const r = resumoCompromissos(compromissos, custos, mesAtual);
      return [
        { rotulo: "Parcelas ativas", valor: String(r.nParc), sub: r.nParc ? `${fmtBRL(r.doMes)} neste mês` : "nada parcelado", mask: true },
        { rotulo: "Após este mês", valor: fmtBRL(r.depois), sub: "ainda a pagar nas parcelas", mask: true },
        { rotulo: "Metas", valor: String(r.nMetas), sub: r.nMetas ? `${fmtBRL(r.guardado)} guardados` : "nenhuma meta", mask: true },
        { rotulo: "Limites em alerta", valor: String(r.alerta), sub: r.nLim ? `de ${r.nLim} ${r.nLim === 1 ? "limite" : "limites"}` : "nenhum limite", cor: r.alerta ? C.amber : undefined }
      ];
    }
    if (analise === "evolucao") {
      let melhor = null;
      // Só meses fechados: o mês em andamento ainda não disputa.
      for (let i = inicioIdx; i < mesNumVisto; i++) if (`${mesAtual.slice(0, 4)}-${String(i + 1).padStart(2, "0")}` < currentMonth() && (melhor === null || saldosPorMes[i] > saldosPorMes[melhor])) melhor = i;
      return [
        { rotulo: "Saldo acumulado", valor: fmtBRL(acumAtual), sub: `desde ${MESES[inicioIdx].toLowerCase()}`, cor: acumAtual < 0 ? C.coral : C.emerald, mask: true },
        { rotulo: "Média paga por mês", valor: ritmo.disponivel ? fmtBRL(ritmo.mediaMensal) : "—", sub: ritmo.disponivel ? (() => { const n = ritmo.meses.map(mk => MESES[Number(mk.slice(5, 7)) - 1].slice(0, 3)); return `${n.length > 1 ? `${n[0]}–${n[n.length - 1]}` : n[0]} · meses fechados`; })() : "sem histórico", mask: true },
        ...(melhor !== null ? [{ rotulo: "Melhor mês", valor: MESES[melhor], sub: `saldo ${fmtBRL(saldosPorMes[melhor])} · mês fechado`, mask: true }] : [])
      ];
    }
    if (analise === "custos") {
      const top = topCustos[0];
      return [
        { rotulo: "Falta pagar", valor: fmtBRL(projecao.aPagar), sub: `${projecao.aPagar > 0 ? "ainda previsto" : fixosEst > 0 || fixosSemValor.length > 0 ? "nada pendente" : "tudo pago"}${projecao.estimados.length > 0 ? ` · inclui ${fmtBRL(projecao.estimados.reduce((t, x) => t + x.valor, 0))} estimados` : ""}${fixosFaltam.length > 0 ? ` · ${fixosFaltam.length} ${fixosFaltam.length === 1 ? "fixo" : "fixos"} a lançar` : ""}`, cor: projecao.aPagar > 0 ? C.amber : C.emerald, mask: true },
        ...(top ? [{ rotulo: "Maior custo", valor: top.descricao, sub: `${fmtBRL(top.valor)}${kpis.totalPago > 0 ? ` · ${((top.valor / kpis.totalPago) * 100).toFixed(0)}% do pago` : ""}`, mask: true }] : []),
        ...(porFonte[0] ? [{ rotulo: "Fonte principal", valor: porFonte[0].name, sub: `${pctDe(porFonte[0].value, porFonte)} dos custos` }] : [])
      ];
    }
    const abaixo = Math.max(0, projecao.previstoRec - projecao.recebido - projecao.aReceber);
    return [
      { rotulo: "Previsto no mês", valor: fmtBRL(projecao.previstoRec), sub: `${fmtBRL(kpis.totalRecebido)} já recebidos`, mask: true },
      { rotulo: "Falta entrar", valor: fmtBRL(projecao.aReceber), sub: `${projecao.aReceber > 0 ? "ainda previsto" : abaixo > 0.005 ? `nada pendente · ${fmtBRL(abaixo)} abaixo do previsto` : "tudo recebido"}${receitasEstTotal > 0 ? `\n${fmtBRL(receitasEstTotal)} recorrentes a lançar` : ""}`, mask: true },
      ...(porCategoria[0] ? [{ rotulo: "Maior receita", valor: porCategoria[0].name, sub: `${fmtBRL(porCategoria[0].value)} · ${pctDe(porCategoria[0].value, porCategoria)}`, mask: true }] : [])
    ];
  })();

  return (
    <div>
      {fechamentoAberto && (
        <FechamentoMesModal custos={custos} receitas={receitas} mes={mesAtual} hidden={hidden} maior={topCustos[0] || null} fontePrincipal={porFonte[0] || null}
          totalFontes={porFonte.reduce((t, f) => t + f.value, 0)} saldoEstimado={saldoEstimado} projQuitado={projQuitado} onClose={() => setFechamentoAberto(false)} />
      )}
      {obsAberto && (
        <Modal title="Observações da projeção" onClose={() => setObsAberto(false)}>
          <div style={{ fontSize: 11.5, color: C.faint, marginBottom: 14, lineHeight: 1.45 }}>O que entrou como estimativa no saldo de {mesLabel}, além do que já está lançado. Ao lançar cada item, ele deixa de ser estimativa e passa a contar como previsto ou pago.</div>
          {receitasEstTotal > 0 && (
            <ObsBloco titulo="Receitas esperadas" total={receitasEstTotal} hidden={hidden} nota="Receitas habituais (sua lista de recorrentes ou, sem lista, as do mês anterior) que ainda não foram lançadas neste mês, contadas como entrada.">
              {receitasEst.itens.map(i => (
                <ObsLinha key={i.titulo} hidden={hidden} nome={tituloCaso(i.titulo)} detalhe={i.detalhe} valor={i.valor} />
              ))}
            </ObsBloco>
          )}
          {fixosEst > 0 && (
            <ObsBloco titulo="Fixos ainda não lançados" total={fixosEst} hidden={hidden} nota="Entram como saída pelo valor cadastrado no fixo ou, sem ele, pelo lançamento do mês anterior.">
              {fixosFaltam.filter(f => valorFixo(f) > 0).map(f => (
                <ObsLinha key={f.id || f.descricao} hidden={hidden} nome={f.descricao} detalhe={`${f.dia ? `dia ${f.dia} · ` : ""}${valorFixoCad(f) > 0 ? "valor cadastrado" : "pelo valor do mês anterior"}`} valor={valorFixo(f)} />
              ))}
            </ObsBloco>
          )}
          {projecao.estimados.length > 0 && (
            <ObsBloco titulo="Custos sem valor, estimados" total={projecao.estimados.reduce((t, x) => t + x.valor, 0)} hidden={hidden} nota="Lançados como Pendente sem valor. Entram como saída pelo último pagamento com o mesmo nome. Ao informar o valor, deixam de ser estimativa.">
              {projecao.estimados.map(x => (
                <ObsLinha key={x.id} hidden={hidden} nome={x.descricao} detalhe="pelo último pago" valor={x.valor} />
              ))}
            </ObsBloco>
          )}
          {fixosSemValor.length > 0 && (
            <ObsBloco titulo="Fora da estimativa" nota="Sem valor cadastrado e sem lançamento no mês anterior, esses fixos não pesam nos números. Cadastre o valor no fixo para eles entrarem."
              acao={(
                <button type="button" className="tap" onClick={() => { setObsAberto(false); onNavigate && onNavigate("custos", null, { abrirFixos: true }); }}
                  style={{ marginTop: 10, height: 34, borderRadius: 17, border: `1px solid ${C.border}`, background: "transparent", color: C.inkSoft, cursor: "pointer", fontSize: 12, fontWeight: 700, padding: "0 14px", fontFamily: "inherit" }}>
                  Cadastrar valor nos Fixos ›
                </button>
              )}>
              {fixosSemValor.map(f => (
                <ObsLinha key={f.id || f.descricao} nome={f.descricao} detalhe={`${f.dia ? `dia ${f.dia} · ` : ""}sem valor cadastrado`} />
              ))}
            </ObsBloco>
          )}
          <div style={{ height: 8 }} />
        </Modal>
      )}

      <BalanceHero
        pix={pixMes}
        saldo={kpis.saldo}
        trendAtual={saldoAteDiaAtual}
        trendAnterior={semLancamentos ? null : saldoAteDiaAnterior}
        mesLabel={mesLabel}
        hidden={hidden}
        onToggle={() => setHidden(h => !h)}
        saldosPorMes={saldosPorMes}
        inicioIdx={inicioIdx}
        mesIdxVisto={mesNumVisto - 1}
        ehMesCorrente={ehMesCorrente}
        onPickMes={(i) => escolherMes(`${ano}-${String(i + 1).padStart(2, "0")}`)}
        onAbrirSeletor={() => setShowSeletorMes(true)}
        semLancamentos={semLancamentos}
        mesAnteriorLabel={monthLabel(mesAnterior)}
        onVerAnterior={() => escolherMes(mesAnterior)}
        topo={topo}
        curva={curva}
        agenda={agenda}
        atencao={{ n: central.nUrgentes, parados: (central.parados || []).length, onOpen: () => onAbrirCentral && onAbrirCentral(hidden), pulsar: pulsarAtencao }}
        situacao={!ehMesCorrente ? [] : [
          ...(ritmo.disponivel ? [{ t: `Ritmo ${ritmo.pct.toFixed(0)}% do normal ›`, onClick: () => { try { const el = document.getElementById("ritmo-card"); if (el) el.scrollIntoView({ behavior: "smooth", block: "center" }); } catch (e) { /* sem rolagem */ } }, cor: Math.round(ritmo.pct) > 150 ? "#FF8A76" : Math.round(ritmo.pct) > 100 ? "#FFC53D" : "#4FE8BE" }] : []),
          ...(fixosEst > 0 ? [{ t: `Faltam ${fmtBRL(fixosEst)} em fixos${fixosSemValor.length > 0 ? ` · ${fixosSemValor.length} sem valor` : ""} ›`, cor: "#B8BFDB", onClick: () => onNavigate && onNavigate("custos", null, { abrirFixos: true }) }] : []),
          ...(projQuitado || !projTemDados ? [] : [{ t: `Fecha em ${fmtBRL(saldoEstimado)} (estimativa)`, cor: saldoEstimado < 0 ? "#FF8A76" : "#4FE8BE" }])
        ]}
        porFonte={saldoPorFonte}
        contasLinha={saldoPorFonte.filter(f => f.fonte !== "—").slice().sort((a, b) => FONTES.indexOf(a.fonte) - FONTES.indexOf(b.fonte))}
        expanded={saldoAberto}
        onToggleExpanded={() => setSaldoAberto(a => !a)}
      />
      {showSeletorMes && <SeletorMes mes={mesAtual} onPick={escolherMes} onClose={() => setShowSeletorMes(false)} />}

      <StatRow stats={[
        { icon: <Wallet size={12} />, label: "Previsto", value: hidden ? "•••" : fmtBRL(kpis.totalPrevisto) },
        {
          icon: <Check size={12} />, label: "Pago", value: hidden ? "•••" : fmtBRL(kpis.totalPago),
          trend: !semLancamentos && pagoTrendPct !== null ? { pct: pagoTrendPct, good: pagoTrendPct <= 0 } : null
        },
        {
          icon: <PiggyBank size={12} />, label: "Recebido", value: hidden ? "•••" : fmtBRL(kpis.totalRecebido),
          trend: !semLancamentos && recebidoTrendPct !== null ? { pct: recebidoTrendPct, good: recebidoTrendPct >= 0 } : null
        },
      ]} />

      {ehMesCorrente && <ProximosDiasCard itens={proximosDias} hidden={hidden}
        onSecundaria={(it) => it.tipo === "Fixo" ? dispensarFixo(it.fixoRef, mesAtual) : (onExcluirDemanda && onExcluirDemanda(it.rawId))}
        onAcao={async (it) => {
          if (it.tipo === "Fixo") onNavigate && onNavigate("custos", null, { lancarFixo: it.label, mes: mesAtual });
          else if (it.tipo === "Custo") onNavigate && onNavigate("custos", it.rawId, { pagar: true });
          else if (onConcluirDemanda && await confirmar(`Marcar "${it.label}" como Concluída?`, { okLabel: "Concluir" })) onConcluirDemanda(it.rawId);
        }}
        onOpenItem={(it) => it.fixo ? (onNavigate && onNavigate("custos", null, { abrirFixos: true })) : (onNavigate && onNavigate(it.tab, it.rawId))} />}

      <div className="in" style={{ background: C.card, boxShadow: shadowSm, borderRadius: 18, padding: "20px 22px", marginBottom: 20 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", flexWrap: "wrap", gap: 12, marginBottom: 16 }}>
          <div>
            <TituloCard Icone={TrendingUp} mb={0}>Projeção de fechamento</TituloCard>
            <div style={{ fontSize: 11.5, color: C.faint, marginTop: 5 }}>{mesLabel} · {projQuitado ? "Tudo o que foi lançado já foi pago e recebido" : projEstimada ? ((fixosEst > 0 || receitasEstTotal > 0) ? "Estimativa: o previsto mais fixos e receitas habituais ainda não lançados" : "Estimativa: o previsto, com custos sem valor estimados pelo último pago") : "Se tudo o que está previsto for pago e recebido"}</div>
          </div>
          <div className="projVal" style={{ textAlign: "right" }}>
            <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 24, fontWeight: 700, color: saldoEstimado < 0 ? C.coral : C.emerald }}>
              {hidden ? "R$ •••••" : fmtBRL(saldoEstimado)}
            </div>
            <div style={{ fontSize: 11, color: C.faint }}>{projQuitado ? "saldo do mês" : projEstimada ? "saldo estimado no fim do mês" : "saldo previsto no fim do mês"}</div>
          </div>
        </div>
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          <ProjBar label="Entradas" done={projecao.recebido} pending={projecao.aReceber + receitasEstTotal} color={C.emerald} max={projMax} hidden={hidden} />
          <ProjBar label="Saídas" done={projecao.pago} pending={projecao.aPagar + fixosEst} color={C.coral} max={projMax} hidden={hidden} />
        </div>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12, flexWrap: "wrap", marginTop: 12 }}>
          {!projQuitado ? (
            <div style={{ display: "flex", gap: 16, fontSize: 11, color: C.faint, flexWrap: "wrap" }}>
              <span style={{ display: "flex", alignItems: "center", gap: 6 }}><span style={{ width: 10, height: 10, borderRadius: 3, background: C.muted }} />já realizado</span>
              <span style={{ display: "flex", alignItems: "center", gap: 6 }}><span style={{ width: 10, height: 10, borderRadius: 3, background: `repeating-linear-gradient(135deg, ${C.muted}88 0 3px, ${C.muted}33 3px 6px)` }} />ainda previsto</span>
              {fixosEst > 0 && <span>Saídas incluem {hidden ? "•••" : fmtBRL(fixosEst)} de fixos a lançar</span>}
            </div>
          ) : <span />}
          {nObs > 0 && (
            <button type="button" className="tap" onClick={() => setObsAberto(true)} aria-label={`Observações sobre a projeção (${nObs})`}
              style={{ marginLeft: "auto", border: "none", background: "transparent", color: C.inkSoft, cursor: "pointer", fontFamily: "inherit", fontSize: 11, fontWeight: 800, letterSpacing: 0.6, textTransform: "uppercase", padding: "4px 0" }}>
              Observações ({nObs}) ›
            </button>
          )}
        </div>
        <div id="ritmo-card" style={{ marginTop: 18 }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", marginBottom: 6 }}>
            <span style={{ fontWeight: 700, fontSize: 12.5, color: C.ink }}>Ritmo do mês</span>
            {ritmo.disponivel && (
              <span style={{ fontSize: 12.5, fontWeight: 700, color: Math.round(ritmo.pct) > 150 ? C.coral : Math.round(ritmo.pct) > 100 ? C.amber : C.emerald }}>
                {ritmo.pct.toFixed(0)}% do ritmo normal
              </span>
            )}
          </div>
          {ritmo.disponivel ? (
            <>
              <div style={{ fontSize: 11, color: C.faint, marginBottom: 8 }}>
                Comparado ao que você normalmente já tinha pago até o dia {ritmo.diaRef}, nos últimos {ritmo.nMeses === 1 ? "mês" : `${ritmo.nMeses} meses`} — não à média do mês inteiro
              </div>
              <div style={{ position: "relative", height: 22, borderRadius: 11, background: C.border, margin: "6px 0 28px" }}>
                <div style={{ height: "100%", width: `${Math.min(ritmo.pct, 200) / 2}%`, borderRadius: 11, background: Math.round(ritmo.pct) > 150 ? "linear-gradient(90deg,#FFB929,#FF5A68)" : Math.round(ritmo.pct) > 100 ? "linear-gradient(90deg,#FFC53D,#FFB929)" : "linear-gradient(90deg,#00E0A8,#22D3EE)" }} />
                <div style={{ position: "absolute", left: "50%", top: -5, bottom: -5, width: 2, borderRadius: 1, background: C.ink, opacity: 0.55 }} />
                <span style={{ position: "absolute", left: "50%", top: 29, transform: "translateX(-50%)", fontSize: 10, color: C.faint }}>normal</span>
              </div>
              <div style={{ fontSize: 11, color: C.faint, marginTop: 8 }}>
                {ehMesCorrente ? "Pago até agora" : "Pago no mês"}: <strong style={{ color: C.ink }}>{hidden ? "•••" : fmtBRL(ritmo.pagoAteAgora)}</strong>
                {" · "}Normal até o dia {ritmo.diaRef}: <strong style={{ color: C.ink }}>{hidden ? "•••" : fmtBRL(ritmo.mediaAteODia)}</strong>
              </div>
            </>
          ) : (
            <div style={{ fontSize: 12, color: C.muted, padding: "6px 0" }}>
              Ainda não há meses anteriores com custos pagos suficientes para comparar o ritmo deste mês.
            </div>
          )}
        </div>
        {fase(3) && <div style={{ display: "flex", justifyContent: "flex-end", marginTop: 22 }}>
          <button type="button" className="tap" onClick={() => setFechamentoAberto(true)} aria-label={ehMesCorrente ? "Abrir a prévia do mês" : "Abrir o fechamento do mês"}
            style={{ border: "none", background: "transparent", color: C.inkSoft, cursor: "pointer", fontFamily: "inherit", fontSize: 11, fontWeight: 800, letterSpacing: 0.6, textTransform: "uppercase", padding: "4px 0" }}>
            {ehMesCorrente ? "Prévia do mês" : "Fechamento do mês"} ›
          </button>
        </div>}
      </div>

      <div id="pt-analises" role="tablist" aria-label="Análises" style={{ display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap", marginBottom: 14 }}>
        <span style={{ display: "inline-flex", alignItems: "center", gap: 8, fontWeight: 700, fontSize: 13, color: C.ink, textTransform: "uppercase", letterSpacing: 0.4, marginRight: 8 }}><IcoDonut size={16} color={C.emerald} />Análises</span>
        {[["evolucao", "Evolução", IcoLinha], ["custos", "Custos", Wallet], ["receitas", "Receitas", PiggyBank], ["compromissos", "Compromissos", IcoPilha], ["comparar", "Comparar", IcoTroca]].filter(([k]) => (k !== "comparar" || fase(3)) && (k !== "compromissos" || fase(4))).map(([k, t, Ic]) => (
          <button key={k} type="button" role="tab" aria-selected={analise === k} onClick={() => setAnalise(k)}
            style={{ display: "inline-flex", alignItems: "center", gap: 6, border: `1px solid ${analise === k ? C.emerald : C.border}`, background: analise === k ? C.emeraldSoft : "transparent", color: analise === k ? C.emerald : C.muted, borderRadius: 999, padding: "8px 14px", fontSize: 11.5, fontWeight: 800, letterSpacing: 0.6, textTransform: "uppercase", cursor: "pointer" }}><Ic size={14} />{t}</button>
        ))}
      </div>

      {analise !== "comparar" && <TilesAnalise itens={tilesAnalise} hidden={hidden} />}

      {analise !== "compromissos" && analise !== "comparar" && (
      <div className={analise === "custos" ? "grid2 igual" : "grid2"} style={{ marginBottom: 20 }}>
        {/* Orçamento agora vive dentro do card de projeção */}

                {analise === "custos" && porFonte.length > 0 && (
        <div className="in cardAn" style={{ background: C.card, boxShadow: sombraAn(), borderRadius: 16, padding: 20, marginBottom: 20, animationDelay: "40ms", display: "flex", flexDirection: "column" }}>
          <TituloCard Icone={IcoDonut} direita={mesLabel}>Custos por fonte</TituloCard>
          <div style={{ flex: 1, display: "flex", flexDirection: "column", justifyContent: "center" }}>
            <BarraEmpilhada rosca tamanho={300} espaco={14} dados={porFonte} corDe={fonteColor} hidden={hidden} nota={meiosMes.join(" · ")} totalLabel="Lançado (pago + a pagar)" />
          </div>
        </div>
        )}

                {analise === "receitas" && porCategoria.length > 0 && (
        <div className="in cardAn" style={{ background: C.card, boxShadow: sombraAn(), borderRadius: 16, padding: 20, marginBottom: 20, animationDelay: "120ms", display: "flex", flexDirection: "column" }}>
          <TituloCard Icone={IcoDonut} direita={mesLabel}>Receitas por título</TituloCard>
          <div style={{ flex: 1, display: "flex", flexDirection: "column", justifyContent: "center" }}>
            <BarraEmpilhada rosca tamanho={300} espaco={14} dados={porCategoriaRosca} corDe={(n) => n === "Demais" ? "#6B7394" : catColor(n)} hidden={hidden} />
          </div>
        </div>
        )}

        {analise === "evolucao" && (
        <div className="in cardAn" style={{ background: C.card, boxShadow: sombraAn(), borderRadius: 16, padding: 20, marginBottom: 20, animationDelay: "160ms", display: "flex", flexDirection: "column", alignSelf: "stretch" }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 8, flexWrap: "wrap", marginBottom: 10 }}>
            <TituloCard Icone={IcoBarras} sub="· toque num mês para abri-lo" mb={0}>Pago x Recebido</TituloCard>
            <span style={{ display: "flex", gap: 10, fontSize: 11, color: C.muted, fontWeight: 600 }}>
              <span style={{ display: "flex", alignItems: "center", gap: 4 }}><span style={{ width: 8, height: 8, borderRadius: 2, background: "#E8434F" }} />Pago</span>
              <span style={{ display: "flex", alignItems: "center", gap: 4 }}><span style={{ width: 8, height: 8, borderRadius: 2, background: "#00B98A" }} />Recebido</span>
            </span>
          </div>
          {tendencia.some(d => d.fora) && (
            <div style={{ fontSize: 11, color: C.faint, marginBottom: 6 }}>Meses esmaecidos são anteriores ao início da contagem (lançamentos incompletos).</div>
          )}
          <div style={{ width: "100%", flex: 1, minHeight: 300 }}>
            <ResponsiveContainer width="100%" height="100%" minHeight={300}>
              <BarChart data={tendencia} barGap={4} barCategoryGap="9%" margin={{ top: 18 }}>
                <defs>
                  <linearGradient id="gPago" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="0%" stopColor={C.gradOut[0]} /><stop offset="100%" stopColor={C.gradOut[1]} />
                  </linearGradient>
                  <linearGradient id="gRecebido" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="0%" stopColor={C.gradIn[0]} /><stop offset="100%" stopColor={C.gradIn[1]} />
                  </linearGradient>
                </defs>
                <CartesianGrid vertical={false} stroke={C.border} strokeDasharray="3 4" />
                <XAxis dataKey="mes" tick={{ fontSize: 11, fill: C.faint }} axisLine={{ stroke: C.border }} tickLine={false} />
                <YAxis hide />
                <Tooltip content={<RichTooltip modo="saldo" colorMap={{ Pago: "#E8434F", Recebido: "#00B98A" }} />} />
                <Bar dataKey="Pago" fill="url(#gPago)" radius={[4, 4, 0, 0]} onClick={(d) => { const k = d && (d.mesKey || (d.payload && d.payload.mesKey)); if (k) escolherMes(k); }} cursor="pointer">
                  {tendencia.map((d, i) => <Cell key={i} fillOpacity={d.fora ? 0.3 : d.sel ? 1 : 0.72} />)}
                  <LabelList dataKey="Pago" position="top" dx={-4} formatter={rotuloK} style={{ fontSize: 10, fill: C.muted }} />
                </Bar>
                <Bar dataKey="Recebido" fill="url(#gRecebido)" radius={[4, 4, 0, 0]} onClick={(d) => { const k = d && (d.mesKey || (d.payload && d.payload.mesKey)); if (k) escolherMes(k); }} cursor="pointer">
                  {tendencia.map((d, i) => <Cell key={i} fillOpacity={d.fora ? 0.3 : d.sel ? 1 : 0.72} />)}
                  <LabelList dataKey="Recebido" position="top" dx={4} formatter={rotuloK} style={{ fontSize: 10, fill: C.muted }} />
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>
        )}

        {analise === "custos" && (
        <div className="in cardAn" style={{ background: C.card, boxShadow: sombraAn(), borderRadius: 16, padding: 20, marginBottom: 20, animationDelay: "200ms" }}>
          <TituloCard Icone={IcoLista} direita={mesLabel} mb={18}>Maiores custos</TituloCard>
          {topCustos.length === 0 ? (
            <div style={{ color: C.muted, fontSize: 13, padding: "16px 0", textAlign: "center" }}>Sem custos lançados neste mês.</div>
          ) : (
            <div style={{ display: "flex", flexDirection: "column", gap: 18 }}>
              {topCustos.map((c, i) => (
                <div key={c.id}>
                  <div style={{ display: "flex", alignItems: "baseline", gap: 8, marginBottom: 10 }}>
                    <span style={{ width: 16, fontSize: 11, fontWeight: 700, color: C.faint }}>{i + 1}</span>
                    <span style={{ flex: 1, minWidth: 0, fontSize: 13, fontWeight: 600, color: C.ink, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>
                      {c.descricao}
                      {c.fontes.length > 1 && <span style={{ color: C.faint, fontWeight: 500, fontSize: 11 }}> · {c.fontes.length} fontes</span>}
                      {habitualDe[c.id] != null && <span style={{ color: C.amber, fontWeight: 700, fontSize: 11 }}> · +{habitualDe[c.id]}% vs habitual</span>}
                    </span>
                    <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 12.5, color: i === 0 ? C.ink : C.muted, fontWeight: i === 0 ? 700 : 500 }}>{hidden ? "•••" : fmtBRL(c.valor)}</span>
                  </div>
                  <div style={{ height: 16, borderRadius: 8, background: C.border, marginLeft: 24, overflow: "hidden" }}>
                    <div style={{ width: `${(c.valor / topMax) * 100}%`, height: "100%", borderRadius: 8, background: c.fontes.length === 1 ? fonteColor(c.fontes[0]) : C.lavender, opacity: i === 0 ? 1 : 0.8 }} />
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
        )}

        {analise === "custos" && (
        <div className="in cardAn" style={{ background: C.card, boxShadow: sombraAn(), borderRadius: 16, padding: 20, marginBottom: 20, animationDelay: "240ms", display: "flex", flexDirection: "column" }}>
          <TituloCard Icone={IcoTroca} mb={8}>Este mês x anterior</TituloCard>
          <div style={{ fontSize: 11.5, color: C.faint, lineHeight: 1.5, marginBottom: 22 }}>Por fonte · {diaCorteComp !== null ? `${monthLabel(mesAnterior)} até o dia ${diaCorteComp} (cinza) x ${mesLabel} até hoje` : `${monthLabel(mesAnterior)} (cinza) x ${mesLabel}`}</div>
          {comparativo.length === 0 ? (
            <div style={{ color: C.muted, fontSize: 13, padding: "16px 0", textAlign: "center" }}>Sem custos nos dois meses para comparar.</div>
          ) : (
            <>
              <div style={{ display: "flex", flexDirection: "column", gap: 26 }}>
                {comparativo.map(r => {
                  const mx = Math.max(1, ...comparativo.map(x => Math.max(x.Atual, x.Anterior)));
                  const d = r.Atual - r.Anterior;
                  return (
                    <div key={r.fonte}>
                      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 8, marginBottom: 10 }}>
                        <span style={{ fontSize: 13, fontWeight: 600, color: C.ink }}>{r.fonte}</span>
                        {Math.abs(d) > 0.005 && <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 11.5, fontWeight: 700, color: d > 0 ? C.coral : C.emerald }}>{d > 0 ? "+" : "−"}{hidden ? "•••" : fmtBRL(Math.abs(d))}</span>}
                      </div>
                      <div style={{ height: 14, borderRadius: 7, background: C.border, overflow: "hidden", marginBottom: 8 }}>
                        <div style={{ width: `${(r.Anterior / mx) * 100}%`, height: "100%", borderRadius: 7, background: C.barCinza }} />
                      </div>
                      <div style={{ height: 20, borderRadius: 10, background: C.border, overflow: "hidden" }}>
                        <div style={{ width: `${(r.Atual / mx) * 100}%`, height: "100%", borderRadius: 10, background: fonteColor(r.fonte) }} />
                      </div>
                      <div style={{ display: "flex", justifyContent: "space-between", fontFamily: "'IBM Plex Mono', monospace", fontSize: 10.5, color: C.faint, marginTop: 8 }}>
                        <span>{hidden ? "•••" : fmtBRL(r.Anterior)}</span><span style={{ color: C.muted }}>{hidden ? "•••" : fmtBRL(r.Atual)}</span>
                      </div>
                    </div>
                  );
                })}
              </div>
              {variacoes[0] && ehMesCorrente && new Date().getDate() < 15 && (
                <div style={{ fontSize: 12, color: C.faint, lineHeight: 1.5, marginTop: 16 }}>
                  Mês em andamento: a comparação ainda é parcial (até o dia {new Date().getDate()}).
                </div>
              )}
              {variacoes[0] && !(ehMesCorrente && new Date().getDate() < 15) && (
                <div style={{ fontSize: 12, color: C.muted, lineHeight: 1.5, marginTop: 16 }}>
                  Maior variação: <strong style={{ color: C.ink }}>{variacoes[0].fonte}</strong>{" "}
                  <strong style={{ color: variacoes[0].delta > 0 ? C.coral : C.emerald }}>
                    {variacoes[0].delta > 0 ? "+" : "−"}{hidden ? "•••" : fmtBRL(Math.abs(variacoes[0].delta))}
                  </strong>
                  {variacoes[0].pct !== null && <span style={{ color: C.faint }}> ({fmtPct(variacoes[0].pct)})</span>}
                </div>
              )}
            </>
          )}
        </div>
        )}

        {analise === "evolucao" && movConta.rows.length >= 2 && movConta.contas.length > 0 && (
        <div className="in cardAn" style={{ background: C.card, boxShadow: sombraAn(), borderRadius: 16, padding: 20, marginBottom: 20, animationDelay: "280ms", display: "flex", flexDirection: "column", alignSelf: "stretch" }}>
          <TituloCard Icone={IcoLinha} mb={8}>Movimento por conta</TituloCard>
          <div style={{ fontSize: 11.5, color: C.faint, marginBottom: 10 }}>Acumulado: entradas menos saídas de cada conta desde {MESES[inicioIdx].toLowerCase()} (movimento, sem saldo inicial)</div>
          <div style={{ display: "flex", gap: 12, flexWrap: "wrap", fontSize: 11.5, fontWeight: 600, color: C.muted, marginBottom: 6 }}>
            {movConta.contas.map(k => {
              const ult = movConta.rows[movConta.rows.length - 1][k];
              return (
                <span key={k} style={{ display: "flex", alignItems: "center", gap: 5 }}>
                  <span style={{ width: 9, height: 9, borderRadius: 3, background: fonteColor(k) }} />
                  {k === "Conta Salário" ? "CS" : k === "Conta Corrente" ? "CC" : k}{" "}
                  <strong style={{ color: ult < 0 ? C.coral : C.ink, fontVariantNumeric: "tabular-nums" }}>{hidden ? "•••" : `${ult > 0.005 ? "+" : ""}${fmtBRL(ult)}`}</strong>
                </span>
              );
            })}
          </div>
          <div style={{ width: "100%", flex: 1, minHeight: 300 }}>
            <ResponsiveContainer width="100%" height="100%" minHeight={300}>
              <AreaChart data={movConta.rows} margin={{ top: 8, right: 10, left: 10 }}>
                <defs>
                  {movConta.contas.map((k, mi) => (
                    <linearGradient key={k} id={`gMov${mi}`} x1="0" y1="0" x2="0" y2="1">
                      <stop offset="0%" stopColor={fonteColor(k)} stopOpacity={0.2} /><stop offset="100%" stopColor={fonteColor(k)} stopOpacity={0.02} />
                    </linearGradient>
                  ))}
                </defs>
                <CartesianGrid vertical={false} stroke={C.border} strokeDasharray="3 4" />
                <XAxis dataKey="mes" tick={{ fontSize: 11, fill: C.faint }} axisLine={{ stroke: C.border }} tickLine={false} />
                <YAxis hide />
                <ReferenceLine y={0} stroke={C.border} strokeDasharray="3 3" />
                <Tooltip content={<TooltipPT />} cursor={{ stroke: C.border, strokeWidth: 1 }} />
                {movConta.contas.map((k, mi) => (
                  <Area key={k} type="monotone" dataKey={k} stroke={fonteColor(k)} strokeWidth={2.5} fill={`url(#gMov${mi})`} isAnimationActive={false}
                    dot={(p) => p.index === movConta.rows.length - 1 && p.cx != null
                      ? <circle key={"d" + p.index} cx={p.cx} cy={p.cy} r={4.5} fill={fonteColor(k)} stroke={C.card} strokeWidth={2} />
                      : <g key={"d" + p.index} />}
                    activeDot={{ r: 5 }} />
                ))}
              </AreaChart>
            </ResponsiveContainer>
          </div>
        </div>
        )}
        {analise === "receitas" && (
        <div className="in cardAn" style={{ background: C.card, boxShadow: sombraAn(), borderRadius: 16, padding: 20, marginBottom: 20, animationDelay: "320ms", display: "flex", flexDirection: "column" }}>
          <TituloCard Icone={IcoAlvo} direita={mesLabel} mb={8}>Previsto x recebido</TituloCard>
          <div style={{ fontSize: 11.5, color: C.faint, lineHeight: 1.5, marginBottom: 16 }}>O que já entrou, sobre o que estava previsto (− = abaixo do previsto)</div>
          {receitasComparativo.length === 0 ? (
            <div style={{ color: C.muted, fontSize: 13, padding: "16px 0", textAlign: "center" }}>Sem receitas lançadas neste mês.</div>
          ) : (
            <div style={{ flex: 1, display: "flex", flexDirection: "column", justifyContent: "space-evenly", gap: 16 }}>
              {receitasComparativo.map(r => {
                const pct = r.Previsto > 0 ? Math.min(100, (r.Recebido / r.Previsto) * 100) : (r.Recebido > 0 ? 100 : 0);
                const falta = r.Previsto - r.Recebido;
                return (
                  <div key={r.nome}>
                    <div style={{ display: "flex", justifyContent: "space-between", alignItems: "baseline", gap: 8, marginBottom: 7 }}>
                      <span style={{ fontSize: 13, fontWeight: 600, color: C.ink, minWidth: 0, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{tituloBonito(r.nome)}</span>
                      <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 12, color: C.muted, flexShrink: 0 }}>
                        <strong style={{ color: r.Recebido > 0 ? C.emerald : C.faint }}>{hidden ? "•••" : fmtBRL(r.Recebido)}</strong>
                        <span style={{ color: C.faint }}> de {hidden ? "•••" : fmtBRL(r.Previsto)}</span>
                      </span>
                    </div>
                    <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
                      <div style={{ flex: 1, height: 20, borderRadius: 10, background: C.border, overflow: "hidden" }}>
                        <div style={{ width: `${pct}%`, height: "100%", borderRadius: 10, background: "linear-gradient(90deg, #00E0A8, #22D3EE)" }} />
                      </div>
                      <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 11, color: falta > 0.005 ? C.faint : C.emerald, minWidth: 92, textAlign: "right", flexShrink: 0 }}>
                        {falta > 0.005 ? (hidden ? "•••" : `${r.Pendente ? "falta " : "−"}${fmtBRL(falta)}`) : "✓"}
                      </span>
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </div>
        )}

        {/* O card de PIX acompanha a altura do vizinho (a grade estica; o card preenche). */}
        {analise === "custos" && (
        <div style={{ display: "flex", flexDirection: "column", gap: 20 }}>
          <PixMesCard pix={pixMes} mesLabel={mesLabel} hidden={hidden} onVerTodos={() => onNavigate && onNavigate("custos", null, { fonte: "PIX", mes: mesAtual })} />
        </div>
        )}
      </div>
      )}
      {analise === "comparar" && <CompararMesesPane custos={custos} receitas={receitas} mes={mesAtual} hidden={hidden} />}
      {analise === "compromissos" && <CompromissosPane comp={compromissos} custos={custos} mes={mesAtual} mesLabel={mesLabel} hidden={hidden} onAdd={onAddComp} onUpdate={onUpdateComp} onRemove={onRemoveComp} />}
      {analise === "evolucao" && (
        <div className="grid2c" style={{ marginBottom: 20 }}>
          <CalendarioMesCard custos={custos} mes={mesAtual} mesLabel={mesLabel} hidden={hidden} onAbrir={fase(4) ? () => onNavigate && onNavigate("calendario", null, { mes: mesAtual }) : null} />
          <FixosVariaveisCard custos={custos} fixos={fixos} mes={mesAtual} mesLabel={mesLabel} hidden={hidden} />
        </div>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Custos Mensais                                                     */
/* ------------------------------------------------------------------ */

function CardList({ rows, onRemove, onEdit, empty, render, cols }) {
  if (rows.length === 0) {
    return (
      <div style={{
        border: `1px dashed ${C.border}`, borderRadius: 14, padding: "32px 16px",
        textAlign: "center", color: C.muted, fontSize: 13.5, background: C.card
      }}>{empty}</div>
    );
  }
  return (
    <div className={cols ? "listaCols" : undefined} style={{ display: "flex", flexDirection: "column", gap: 10 }}>
      {rows.map((row, i) => (
        <div key={row.id} className="tap in" onClick={() => onEdit && onEdit(row)} style={{
          display: "flex", alignItems: "center", gap: 10, background: C.card,
          boxShadow: shadowSm, borderRadius: 16, padding: "14px 14px",
          cursor: onEdit ? "pointer" : "default", position: "relative",
          animationDelay: `${Math.min(i, 8) * 40}ms`
        }}>
          <div style={{ position: "absolute", left: 0, top: 12, bottom: 12, width: 3, borderRadius: 3, background: STATUS_ACCENT[row.status] || C.border }} />
          {render(row)}
          <button onClick={async (e) => { e.stopPropagation(); if (await confirmar("Remover este item?", { perigo: true, okLabel: "Remover" })) onRemove(row.id); }} title="Remover" style={{
            border: "none", background: "transparent", color: C.faint, cursor: "pointer",
            padding: 4, display: "flex", alignItems: "center", flexShrink: 0, marginRight: cols ? 0 : 30
          }}>
            <Trash2 size={16} />
          </button>
        </div>
      ))}
    </div>
  );
}

// Costs paid across several fontes are stored as one record per fonte with the same
// descrição. Inside a status group they are gathered into one block (first-appearance
// order) so the list can draw an outline around them. Single costs stay as they are.
function agruparDivididos(items) {
  const chave = (c) => `${(c.descricao || "").trim().toLowerCase()}|${c.mes}|${String(c.dataPagamento || c.vencimento || "").slice(0, 10)}`;
  const mapa = new Map();
  for (const c of items) {
    const k = chave(c);
    if (!mapa.has(k)) mapa.set(k, []);
    mapa.get(k).push(c);
  }
  const somar = (l) => l.reduce((t, c) => t + Number(c.valorPago ?? c.valorPrevisto ?? 0), 0);
  // Pagamento dividido de verdade = mesma descrição, MESMO DIA, em fontes DIFERENTES. Mesma fonte repetida (ex.: várias corridas de Uber no Pix) fica em linhas separadas.
  return [...mapa.entries()].flatMap(([k, lista]) => {
    const dividido = lista.length > 1 && new Set(lista.map(c => c.fonte)).size === lista.length;
    if (lista.length > 1 && !dividido) return lista.map(c => ({ key: `${k}|${c.id}`, itens: [c], dividido: false, total: somar([c]) }));
    return [{ key: k, itens: lista, dividido, total: somar(lista) }];
  });
}

/* ------------------------------------------------------------------ */
/*  Painel "Pagar": janela curta para marcar um custo como pago        */
/* ------------------------------------------------------------------ */
function PagarModal({ custo, outros = [], onClose, onConfirm, onEditarTudo }) {
  const hoje = todayISO();
  const ontem = (() => { const d = new Date(); d.setDate(d.getDate() - 1); return localISO(d); })();
  const [valor, setValor] = useState(Number(custo.valorPago) > 0 ? fmtValorInput(custo.valorPago) : (Number(custo.valorPrevisto) > 0 ? fmtValorInput(custo.valorPrevisto) : ""));
  const [data, setData] = useState(hoje);
  const [outra, setOutra] = useState(false);
  const [fonte, setFonte] = useState(custo.fonte);
  const [venc, setVenc] = useState(custo.vencimento || "");
  const [prev, setPrev] = useState(Number(custo.valorPrevisto) > 0 ? fmtValorInput(custo.valorPrevisto) : "");
  const [edVenc, setEdVenc] = useState(false);
  const [edPrev, setEdPrev] = useState(false);
  const [busy, setBusy] = useState(false);
  const valorRef = useRef(null);
  useEffect(() => {
    const onKey = (e) => { if (e.key === "Escape") onClose(); };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, []);
  useEffect(() => { if (!valor && valorRef.current) { try { valorRef.current.focus(); } catch (e) {} } }, []);

  const valorNum = valor === "" ? 0 : parseValorBR(valor);
  const prevNum = prev === "" ? 0 : parseValorBR(prev);
  const dif = valorNum - prevNum;
  const pode = valorNum > 0 && !!data && !busy;
  const d = diasAteVenc(custo.vencimento);
  const situacao = d === null ? "" : d < 0 ? fmtAtraso(-d) : d === 0 ? "Vence hoje" : `Vence em ${d} ${d === 1 ? "dia" : "dias"}`;
  const corSit = d !== null && d < 0 ? C.coral : C.amber;
  const fontes = FONTES_FORM.includes(custo.fonte) ? FONTES_FORM : [custo.fonte, ...FONTES_FORM];
  const dataCustom = outra || (data !== hoje && data !== ontem);
  const txtBtn = C.page === "#0A0E1C" ? "#0A0E1C" : "#fff";
  const rotulo = { fontSize: 10.5, fontWeight: 700, color: C.muted, letterSpacing: 0.6, textTransform: "uppercase", marginBottom: 6 };
  const campo = { border: `1px solid ${C.border}`, borderRadius: 11, padding: "9px 11px", fontSize: 14, fontWeight: 700, color: C.ink, background: "transparent", fontFamily: "inherit", width: "100%", boxSizing: "border-box" };
  const chip = (ativo) => ({ border: `1px solid ${ativo ? C.emerald : C.border}`, background: ativo ? C.emeraldSoft : "transparent", color: ativo ? C.emerald : C.inkSoft, cursor: "pointer", fontFamily: "inherit" });
  const dados = () => ({ valorPago: valorNum, dataPagamento: data, fonte, vencimento: venc, valorPrevisto: prevNum });
  const confirmarClick = async () => {
    if (!pode) return;
    setBusy(true);
    try { await onConfirm(dados()); } finally { setBusy(false); }
  };
  return (
    <div onClick={onClose} style={{ position: "fixed", inset: 0, zIndex: 600, background: "#0A0E1Cb8", display: "flex", alignItems: "center", justifyContent: "center", padding: 16, overflowY: "auto" }}>
      <div onClick={e => e.stopPropagation()} role="dialog" aria-label={`Pagar ${custo.descricao}`}
        style={{ background: C.card, border: `1px solid ${C.border}`, borderRadius: 22, width: "100%", maxWidth: 400, maxHeight: "calc(100vh - 32px)", overflowY: "auto", padding: "20px 20px 16px", boxShadow: "0 24px 60px #000a", animation: "slideUp .2s ease-out", margin: "auto" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 10 }}>
          <div style={{ minWidth: 0 }}>
            <div style={{ fontSize: 11, fontWeight: 700, color: C.emerald, letterSpacing: 0.6, textTransform: "uppercase" }}>Pagar</div>
            <div style={{ fontSize: 23, fontWeight: 800, color: C.ink, marginTop: 4, overflow: "hidden", textOverflow: "ellipsis" }}>{custo.descricao}</div>
            {situacao && <div style={{ fontSize: 12.5, fontWeight: 700, color: corSit, marginTop: 5 }}>{situacao}</div>}
          </div>
          <button type="button" onClick={onClose} aria-label="Fechar" style={{ width: 32, height: 32, borderRadius: "50%", border: "none", background: C.border, color: C.inkSoft, cursor: "pointer", flexShrink: 0, fontSize: 15, fontFamily: "inherit" }}>✕</button>
        </div>
        <div style={{ height: 1, background: C.border, margin: "14px 0" }} />

        <div style={{ display: "flex", gap: 10, marginBottom: 14 }}>
          <div style={{ flex: 1, minWidth: 0 }}>
            <div style={rotulo}>Vencimento</div>
            {edVenc
              ? <input type="date" value={venc} onChange={e => setVenc(e.target.value)} style={campo} />
              : <button type="button" onClick={() => setEdVenc(true)} style={{ ...campo, display: "flex", justifyContent: "space-between", alignItems: "center", cursor: "pointer", textAlign: "left" }}>{venc ? fmtDate(venc) : "—"}<span style={{ fontSize: 10.5, color: C.emerald }}>editar</span></button>}
          </div>
          <div style={{ flex: 1, minWidth: 0 }}>
            <div style={rotulo}>Previsto</div>
            {edPrev
              ? <input type="text" inputMode="decimal" value={prev} onChange={e => setPrev(e.target.value)} placeholder="0,00" style={campo} />
              : <button type="button" onClick={() => setEdPrev(true)} style={{ ...campo, display: "flex", justifyContent: "space-between", alignItems: "center", cursor: "pointer", textAlign: "left", color: prevNum > 0 ? C.ink : C.faint }}>{prevNum > 0 ? fmtBRL(prevNum) : "sem valor"}<span style={{ fontSize: 10.5, color: C.emerald }}>editar</span></button>}
          </div>
        </div>

        <div style={rotulo}>Valor pago</div>
        <div style={{ border: `2px solid ${!valor ? C.emerald : C.border}`, borderRadius: 13, padding: "10px 14px", display: "flex", alignItems: "center", gap: 8 }}>
          <span style={{ color: C.faint, fontSize: 16, fontFamily: "'IBM Plex Mono', monospace" }}>R$</span>
          <input ref={valorRef} type="text" inputMode="decimal" value={valor} onChange={e => setValor(e.target.value)} placeholder="0,00"
            style={{ flex: 1, minWidth: 0, border: "none", outline: "none", background: "transparent", color: C.ink, fontFamily: "'IBM Plex Mono', monospace", fontSize: 28, fontWeight: 700 }} />
        </div>
        <div style={{ fontSize: 11.5, marginTop: 5, fontWeight: 600, color: !(valorNum > 0) ? C.muted : Math.abs(dif) > 0.005 && prevNum > 0 ? (dif > 0 ? C.amber : C.muted) : C.faint }}>
          {!(valorNum > 0) ? (prevNum > 0 ? "Digite o valor pago." : "Sem previsto. Digite o valor pago.")
            : prevNum > 0 && Math.abs(dif) > 0.005 ? `${dif > 0 ? "+" : "−"} ${fmtBRL(Math.abs(dif))} ${dif > 0 ? "acima" : "abaixo"} do previsto`
            : prevNum > 0 ? "Igual ao previsto" : ""}
        </div>

        <div style={{ marginTop: 14 }}>
          <div style={rotulo}>Data do pagamento</div>
          <div style={{ display: "flex", gap: 7 }}>
            {[["Hoje", hoje], ["Ontem", ontem]].map(([t, v]) => (
              <button key={t} type="button" onClick={() => { setData(v); setOutra(false); }} style={{ ...chip(!dataCustom && data === v), flex: 1, padding: "9px 0", borderRadius: 999, fontSize: 13, fontWeight: 700 }}>{t}</button>
            ))}
            <button type="button" onClick={() => setOutra(true)} style={{ ...chip(dataCustom), flex: 1, padding: "9px 0", borderRadius: 999, fontSize: 13, fontWeight: 700 }}>{dataCustom && data !== hoje && data !== ontem ? fmtDate(data).slice(0, 5) : "Outra…"}</button>
          </div>
          {dataCustom && <input type="date" value={data} onChange={e => setData(e.target.value)} style={{ ...campo, marginTop: 8 }} />}
        </div>

        <div style={{ marginTop: 14 }}>
          <div style={rotulo}>Fonte</div>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 7 }}>
            {fontes.map(f => (
              <button key={f} type="button" onClick={() => setFonte(f)} style={{ ...chip(fonte === f), display: "flex", alignItems: "center", gap: 7, padding: "9px 11px", borderRadius: 11, fontSize: 12.5, fontWeight: 700, textAlign: "left", color: fonte === f ? C.ink : C.inkSoft }}>
                <i style={{ width: 9, height: 9, borderRadius: 3, background: fonteColor(f), flexShrink: 0 }} />{String(f).replace("Transferência", "Transf.")}
              </button>
            ))}
          </div>
        </div>

        {outros.length > 0 && (
          <div style={{ marginTop: 12, fontSize: 11.5, lineHeight: 1.4, color: C.amberDeep, background: C.amberSoft, borderRadius: 10, padding: "8px 11px" }}>
            Pagamento dividido: há outra fonte neste custo ({outros.map(o => `${o.fonte} · ${fmtBRL(o.valorPrevisto)}`).join(", ")}). O painel mexe só neste.
          </div>
        )}

        <div style={{ marginTop: 14, fontSize: 11.5, color: C.muted, textAlign: "center" }}>
          {custo.descricao} · {valorNum > 0 ? fmtBRL(valorNum) : "valor a informar"} · {data === hoje ? "hoje" : data === ontem ? "ontem" : fmtDate(data)} · {fonte}
        </div>
        <button type="button" disabled={!pode} onClick={confirmarClick}
          style={{ marginTop: 8, width: "100%", height: 50, borderRadius: 14, border: "none", fontSize: 16, fontWeight: 800, fontFamily: "inherit", cursor: pode ? "pointer" : "not-allowed", background: pode ? C.emerald : C.border, color: pode ? txtBtn : C.faint }}>
          {busy ? "Gravando…" : "Confirmar pagamento"}
        </button>
        <button type="button" className="tap" onClick={() => onEditarTudo(dados())} style={{ display: "block", margin: "10px auto 0", border: "none", background: "transparent", color: C.inkSoft, fontSize: 12.5, fontWeight: 700, cursor: "pointer", fontFamily: "inherit", padding: "4px 10px" }}>Editar tudo</button>
      </div>
    </div>
  );
}

// Aba Calendário: mês grande; toque num dia abre o que aconteceu (ou vence) nele. Só leitura.
const DIAS_SEMANA = ["domingo", "segunda", "terça", "quarta", "quinta", "sexta", "sábado"];
function IcoAnual(p) { return <IcoBase {...p}><path d="M4 20h16M7 20v-7M12 20V6M17 20v-10" /></IcoBase>; }
function IcoAgenda(p) { return <IcoBase {...p}><rect x="3" y="5" width="18" height="16" rx="3" /><path d="M8 3v4M16 3v4M3 10h18M8 15h.01M12 15h.01M16 15h.01" /></IcoBase>; }
const horaDaTarefa = (d) => horaDeTexto(d.detalhes);

function DiaModal({ iso, ev, hidden, onClose }) {
  const hoje = todayISO();
  const [y, m, d] = iso.split("-").map(Number);
  const dow = DIAS_SEMANA[new Date(y, m - 1, d).getDay()];
  const money = (v) => hidden ? "R$ •••••" : fmtBRL(v);
  const mono = { fontFamily: "'IBM Plex Mono', monospace", color: C.ink, fontWeight: 600 };
  const entrou = ev.rec.filter(r => r.valorRecebido != null).reduce((t, r) => t + Number(r.valorRecebido || 0), 0);
  const saiu = ev.pagos.reduce((t, c) => t + Number(c.valorPago || 0), 0);
  const temMov = ev.rec.some(r => r.valorRecebido != null) || ev.pagos.length > 0;
  const vazio = ev.rec.length + ev.pagos.length + ev.pend.length + ev.tarefas.length === 0;
  // Dentro do dia: maior valor primeiro.
  const porValor = (f) => (a, b) => Number(f(b) || 0) - Number(f(a) || 0);
  const rotulo = { fontSize: 11, fontWeight: 800, letterSpacing: 0.7, textTransform: "uppercase", color: C.faint, marginBottom: 6 };
  const linha = (key, nome, sub, subCor, direita) => (
    <div key={key} style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 14, padding: "13px 0", borderBottom: `1px solid ${C.border}` }}>
      <div style={{ minWidth: 0 }}>
        <div style={{ fontWeight: 700, fontSize: 14, overflowWrap: "anywhere" }}>{nome}</div>
        {sub && <div style={{ fontSize: 11.5, color: subCor || C.muted, marginTop: 6 }}>{sub}</div>}
      </div>
      {direita !== null && <div style={{ ...mono, fontSize: 13.5, flexShrink: 0 }}>{direita}</div>}
    </div>
  );
  const bloco = (titulo, itens) => itens.length === 0 ? null : (
    <div style={{ marginBottom: 26 }}>
      <div style={rotulo}>{titulo}</div>
      {itens}
    </div>
  );
  return (
    <Modal title={`${dow.charAt(0).toUpperCase()}${dow.slice(1)}, ${String(d).padStart(2, "0")}/${String(m).padStart(2, "0")}`} onClose={onClose}>
      {temMov && (
        <div style={{ display: "flex", gap: "16px 20px", flexWrap: "wrap", padding: "4px 0 26px" }}>
          <div><div style={{ fontSize: 11, color: C.faint, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.5 }}>Entrou</div><div style={{ ...mono, color: C.emerald, fontSize: 15, marginTop: 6 }}>{money(entrou)}</div></div>
          <div><div style={{ fontSize: 11, color: C.faint, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.5 }}>Saiu</div><div style={{ ...mono, fontSize: 15, marginTop: 6 }}>{money(saiu)}</div></div>
          <div><div style={{ fontSize: 11, color: C.faint, fontWeight: 700, textTransform: "uppercase", letterSpacing: 0.5 }}>Saldo do dia</div><div style={{ ...mono, color: entrou - saiu < 0 ? C.coral : C.emerald, fontSize: 15, marginTop: 6 }}>{money(entrou - saiu)}</div></div>
        </div>
      )}
      {vazio && <div style={{ color: C.faint, fontSize: 13.5, lineHeight: 1.6, padding: "8px 0 4px" }}>Nada neste dia.</div>}
      {bloco("Entradas", [...ev.rec].sort(porValor(r => r.valorRecebido ?? r.valorPrevisto)).map(r => linha(`r${r.id}`, tituloBonito(r.descricao), r.valorRecebido != null ? "recebido" : "a receber", r.valorRecebido != null ? C.emerald : C.amber, Number(r.valorRecebido ?? r.valorPrevisto ?? 0) > 0 ? money(Number(r.valorRecebido ?? r.valorPrevisto)) : "sem valor")))}
      {bloco("Custos", [
        ...[...ev.pagos].sort(porValor(c => c.valorPago)).map(c => linha(`p${c.id}`, tituloBonito(c.descricao), `pago${c.fonte ? ` · ${c.fonte}` : ""}`, C.muted, money(Number(c.valorPago || 0)))),
        ...[...ev.pend].sort(porValor(c => c.valorPrevisto)).map(c => { const atr = iso < hoje; return linha(`n${c.id}`, tituloBonito(c.descricao), atr ? "atrasado" : "a pagar", atr ? C.coral : C.amber, Number(c.valorPrevisto) > 0 ? money(Number(c.valorPrevisto)) : "sem valor"); })
      ])}
      {bloco("Tarefas", [...ev.tarefas].sort((a, b) => (a.status === "Concluída") - (b.status === "Concluída") || String(horaDaTarefa(a)).localeCompare(String(horaDaTarefa(b)))).map(t => {
        const feita = t.status === "Concluída";
        const atr = !feita && iso < hoje;
        return linha(`t${t.id}`, tituloBonito(t.nome), `${feita ? "concluída" : atr ? "atrasada" : "pendente"}${horaDaTarefa(t) ? ` · ${horaDaTarefa(t)}` : ""}`, feita ? C.emerald : atr ? C.coral : C.amber, null);
      }))}
    </Modal>
  );
}

// Clima de onde a pessoa está (geolocalização do aparelho; sem permissão, Cuiabá). Só leitura: nada é gravado no Firebase.
// Qualquer falha (sem internet, API fora do ar, permissão negada) apenas esconde o clima; o app segue normal.
const CLIMA_FALLBACK = { lat: -15.601, lon: -56.097, nome: "Cuiabá" };
const climaDe = (code) => {
  if (code === 0) return { Ic: Sun, txt: "Céu limpo" };
  if (code <= 2) return { Ic: CloudSun, txt: "Poucas nuvens" };
  if (code === 3) return { Ic: Cloud, txt: "Nublado" };
  if (code === 45 || code === 48) return { Ic: CloudFog, txt: "Neblina" };
  if (code >= 51 && code <= 67) return { Ic: CloudRain, txt: "Chuva" };
  if (code >= 71 && code <= 77) return { Ic: Snowflake, txt: "Frio intenso" };
  if (code >= 80 && code <= 82) return { Ic: CloudRain, txt: "Pancadas de chuva" };
  if (code >= 95) return { Ic: CloudLightning, txt: "Tempestade" };
  return { Ic: Cloud, txt: "Nublado" };
};
function useClima() {
  const [clima, setClima] = useState(() => {
    try { const c = JSON.parse(localStorage.getItem("pt_clima") || "null"); if (c && Date.now() - c.t < 30 * 60 * 1000) return c.d; } catch (e) {}
    return null;
  });
  const [falhou, setFalhou] = useState(false);
  const [tentativa, setTentativa] = useState(0);
  useEffect(() => {
    if (clima) return;
    let vivo = true, temPos = false;
    setFalhou(false);
    const buscar = async (pos) => {
      try {
        const ctl = new AbortController(); const to = setTimeout(() => ctl.abort(), 9000);
        const r = await fetch(`https://api.open-meteo.com/v1/forecast?latitude=${pos.lat.toFixed(3)}&longitude=${pos.lon.toFixed(3)}&current=temperature_2m,weather_code&daily=temperature_2m_max,temperature_2m_min,precipitation_probability_max&timezone=auto&forecast_days=1`, { signal: ctl.signal });
        const j = await r.json();
        let nome = pos.nome || null;
        if (!nome) {
          try {
            const g = await (await fetch(`https://api.bigdatacloud.net/data/reverse-geocode-client?latitude=${pos.lat.toFixed(3)}&longitude=${pos.lon.toFixed(3)}&localityLanguage=pt`, { signal: ctl.signal })).json();
            nome = g.city || g.locality || null;
          } catch (e) {}
        }
        clearTimeout(to);
        const d = { temp: Math.round(j.current.temperature_2m), code: j.current.weather_code, max: Math.round(j.daily.temperature_2m_max[0]), min: Math.round(j.daily.temperature_2m_min[0]), chuva: j.daily.precipitation_probability_max ? j.daily.precipitation_probability_max[0] : null, nome };
        if (!vivo || !(d.temp === d.temp)) return;
        if (pos !== CLIMA_FALLBACK || !temPos) {
          try { if (pos !== CLIMA_FALLBACK) localStorage.setItem("pt_clima", JSON.stringify({ t: Date.now(), d })); } catch (e) {}
          setClima(d);
        }
      } catch (e) { if (vivo && !temPos) setFalhou(true); }
    };
    // Espera a localização por até 3,5 s; se demorar (ou o iPad pedir permissão), mostra Cuiabá já e troca quando a posição chegar.
    const t = setTimeout(() => { if (!temPos) buscar(CLIMA_FALLBACK); }, 3500);
    if (typeof navigator !== "undefined" && navigator.geolocation) {
      navigator.geolocation.getCurrentPosition(
        (p) => { temPos = true; buscar({ lat: p.coords.latitude, lon: p.coords.longitude, nome: null }); },
        () => { if (!temPos) buscar(CLIMA_FALLBACK); },
        { timeout: 12000, maximumAge: 30 * 60 * 1000 }
      );
    } else buscar(CLIMA_FALLBACK);
    return () => { vivo = false; clearTimeout(t); };
  }, [tentativa]);
  return { clima, falhou, tentar: () => { setFalhou(false); setTentativa(n => n + 1); } };
}
const DIAS_SEMANA_LONGO = ["domingo", "segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado"];
function HojeCard({ hoje, resumo }) {
  const { clima, falhou, tentar } = useClima();
  const [yy, mm, dd] = hoje.split("-").map(Number);
  const dt = new Date(yy, mm - 1, dd);
  const cl = clima ? climaDe(clima.code) : null;
  return (
    <div style={{ borderRadius: 16, padding: "14px 16px", background: "rgba(255,255,255,0.05)", border: "1px solid rgba(255,255,255,0.12)", display: "flex", flexDirection: "column", justifyContent: "space-between", gap: 10, boxSizing: "border-box" }}>
      <div>
        <div style={{ fontSize: 11, fontWeight: 800, letterSpacing: 0.7, textTransform: "uppercase", color: "#4FE8BE" }}>Hoje</div>
        <div style={{ display: "flex", alignItems: "baseline", gap: 10, marginTop: 4 }}>
          <span style={{ fontFamily: "'Fraunces', serif", fontWeight: 700, fontSize: 44, lineHeight: 1, letterSpacing: -1, color: "#F3F5FA" }}>{dd}</span>
          <span style={{ fontSize: 13, color: "#B8C2E8", fontWeight: 600, lineHeight: 1.25 }}>{DIAS_SEMANA_LONGO[dt.getDay()]}<br />{MESES[mm - 1].toLowerCase()}</span>
        </div>
      </div>
      {cl ? (
        <div style={{ display: "flex", alignItems: "center", gap: 10, paddingTop: 12, borderTop: "1px solid rgba(255,255,255,0.1)" }}>
          <cl.Ic size={26} style={{ color: "#FFC53D", flexShrink: 0 }} />
          <div style={{ minWidth: 0 }}>
            <div style={{ display: "flex", alignItems: "baseline", gap: 8 }}>
              <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 18, fontWeight: 700, color: "#F3F5FA" }}>{clima.temp}°</span>
              <span style={{ fontSize: 11.5, color: "#8B93B5", fontFamily: "'IBM Plex Mono', monospace" }}>{clima.min}° / {clima.max}°</span>
            </div>
            <div style={{ fontSize: 11.5, color: "#8B93B5", lineHeight: 1.35 }}>{cl.txt}{clima.chuva != null && clima.chuva >= 20 ? (/chuva/i.test(cl.txt) ? ` · ${clima.chuva}%` : ` · chuva ${clima.chuva}%`) : ""}</div>
            {clima.nome && <div style={{ fontSize: 11.5, color: "#8B93B5", lineHeight: 1.35, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{clima.nome}</div>}
          </div>
        </div>
      ) : (
        <div style={{ paddingTop: 12, borderTop: "1px solid rgba(255,255,255,0.1)", fontSize: 11.5, color: "#8B93B5" }}>
          {falhou
            ? <button type="button" className="tap" onClick={tentar} style={{ border: "none", background: "transparent", color: "#8B93B5", fontFamily: "inherit", fontSize: 11.5, padding: 0, cursor: "pointer", textAlign: "left" }}>Clima indisponível · tocar para tentar</button>
            : "Buscando o clima…"}
        </div>
      )}
      {resumo && <div style={{ fontSize: 12, color: "#D5DBF5", lineHeight: 1.35, display: "-webkit-box", WebkitLineClamp: 3, WebkitBoxOrient: "vertical", overflow: "hidden" }}>{resumo}</div>}
    </div>
  );
}

function CalendarioTab({ custos, receitas, demandas, fixos = [], jumpTarget, onConsumeJump }) {
  const [mes, setMes] = useState(() => (jumpTarget && jumpTarget.mes) || currentMonth());
  const [dia, setDia] = useState(null);
  const [seletor, setSeletor] = useState(false);
  const [hidden, setHiddenRaw] = useState(() => valoresOcultos);
  const setHidden = (fn) => setHiddenRaw(h => { const v = typeof fn === "function" ? fn(h) : fn; valoresOcultos = v; return v; });
  useEffect(() => { if (jumpTarget && onConsumeJump) onConsumeJump(); }, []);
  const hoje = todayISO();
  const porDia = useMemo(() => {
    const m = {};
    const get = (iso) => (m[iso] = m[iso] || { rec: [], pagos: [], pend: [], tarefas: [] });
    receitas.forEach(r => { const dt = String(r.dataRecebimento || ""); if (dt.length >= 10) get(dt.slice(0, 10)).rec.push(r); });
    custos.forEach(c => {
      if (c.valorPago != null) { const dt = String(c.dataPagamento || c.vencimento || ""); if (dt.length >= 10) get(dt.slice(0, 10)).pagos.push(c); }
      else { const dt = String(c.vencimento || ""); if (dt.length >= 10) get(dt.slice(0, 10)).pend.push(c); }
    });
    demandas.forEach(d => { const dt = String(d.prazo || ""); if (dt.length >= 10) get(dt.slice(0, 10)).tarefas.push(d); });
    return m;
  }, [custos, receitas, demandas]);
  const [y, m] = mes.split("-").map(Number);
  const dias = daysInMonthOf(mes);
  const primeiroDow = new Date(y, m - 1, 1).getDay();
  const iso = (d) => `${mes}-${String(d).padStart(2, "0")}`;
  let nPagos = 0, nPend = 0, nTar = 0, nRec = 0;
  for (let d = 1; d <= dias; d++) { const e = porDia[iso(d)]; if (e) { nPagos += e.pagos.length; nPend += e.pend.length; nTar += e.tarefas.length; nRec += e.rec.length; } }
  const total = nPagos + nPend + nTar + nRec;
  const nFixosFaltam = mes === currentMonth() ? fixosPendentes(fixos, custos, mes).faltam.length : 0;
  // Texto do herói: o que pede atenção (nomes e datas; os números já estão nos chips).
  const linhasHero = (() => {
    const ev = [];
    for (let d = 1; d <= dias; d++) {
      const e = porDia[iso(d)]; if (!e) continue;
      e.tarefas.filter(t => t.status !== "Concluída").forEach(t => ev.push({ iso: iso(d), nome: tituloBonito(t.nome) }));
      e.pend.forEach(c => ev.push({ iso: iso(d), nome: tituloBonito(c.descricao) }));
    }
    const dm = (x) => `${x.slice(8, 10)}/${x.slice(5, 7)}`;
    const lista = (arr) => arr.slice(0, 2).map(x => x.nome).join(", ") + (arr.length > 2 ? ` +${arr.length - 2}` : "");
    const out = [];
    {
      const eh = porDia[hoje] || { pagos: [], rec: [], pend: [], tarefas: [] };
      const hj = [
        ...eh.tarefas.filter(t => t.status !== "Concluída").map(t => ({ nome: tituloBonito(t.nome) })),
        ...eh.pend.map(c => ({ nome: tituloBonito(c.descricao) }))
      ];
      const np = eh.pagos.length, nr = eh.rec.length;
      const partes = [np ? `${np} ${np === 1 ? "pago" : "pagos"}` : "", nr ? `${nr} ${nr === 1 ? "entrada" : "entradas"}` : ""].filter(Boolean);
      out.hojeTxt = hj.length
        ? `${hj.length} ${hj.length === 1 ? "compromisso" : "compromissos"}: ${lista(hj)}`
        : (partes.length ? `Nada a vencer · ${partes.join(" e ")} hoje` : "Nada marcado para hoje");
    }
    if (mes === currentMonth()) {
      const atr = ev.filter(x => x.iso < hoje), prox = ev.filter(x => x.iso > hoje);
      if (atr.length) out.push({ cor: "#FF8A76", r: "Atrasado", t: lista(atr) });
      if (prox.length) out.push({ cor: "#FFC53D", r: "Próximo", t: `${dm(prox[0].iso)} · ${prox[0].nome}${prox.length > 1 ? ` (+${prox.length - 1})` : ""}` });
    } else if (ev.length) {
      out.push({ cor: "#B8C2E8", r: "Primeiro", t: `${dm(ev[0].iso)} · ${ev[0].nome}` });
      if (ev.length > 1) out.push({ cor: "#B8C2E8", r: "Último", t: `${dm(ev[ev.length - 1].iso)} · ${ev[ev.length - 1].nome}` });
    }
    return out;
  })();
  const cel = [];
  for (let i = 0; i < primeiroDow; i++) cel.push(null);
  for (let d = 1; d <= dias; d++) cel.push(d);
  const ponto = (key, cor, forma, cheio = true) => <span key={key} style={{ width: 8, height: 8, borderRadius: forma === "q" ? 2 : 4, background: cheio ? cor : "transparent", border: cheio ? "none" : `1.5px solid ${cor}`, boxSizing: "border-box" }} />;
  return (
    <div>
      <TabHero titulo="Calendário" mesLabel={monthLabel(mes)} onLabelClick={() => setSeletor(true)}
        destaque={{ rotulo: "Eventos no mês", valor: String(total), sub: nPend === 0 && nFixosFaltam > 0 ? "fixos a lançar não entram nesta conta" : null }}
        chips={[{ t: `${nPagos} ${nPagos === 1 ? "pago" : "pagos"}`, cor: "#B8C2E8" }, ...(nPend > 0 ? [{ t: `${nPend} a pagar`, cor: "#FFC53D" }] : nFixosFaltam > 0 ? [{ t: `${nFixosFaltam} ${nFixosFaltam === 1 ? "fixo" : "fixos"} a lançar`, cor: "#FFC53D" }] : nPagos > 0 ? [{ t: "tudo pago", cor: "#4FE8BE" }] : []), { t: `${nRec} ${nRec === 1 ? "entrada" : "entradas"}`, cor: "#4FE8BE" }, { t: `${nTar} ${nTar === 1 ? "tarefa" : "tarefas"}` }]}
        lateral={<HojeCard hoje={hoje} resumo={linhasHero.hojeTxt} />}
        aposChips={linhasHero.length ? <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>{linhasHero.map((l, i) => <div key={i} style={{ fontSize: 13.5, lineHeight: 1.4, color: "#D5DBF5" }}><span style={{ color: l.cor, fontWeight: 800, textTransform: "uppercase", letterSpacing: 0.5, fontSize: 11, marginRight: 10 }}>{l.r}</span>{l.t}</div>)}</div> : null}
        onPrev={() => setMes(shiftMonth(mes, -1))} onNext={() => setMes(shiftMonth(mes, 1))} />
      <div className="in" style={{ background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: 20, marginBottom: 20 }}>
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12, marginBottom: 20 }}>
          <div style={{ fontSize: 12, color: C.faint, lineHeight: 1.5 }}>Toque num dia para ver tudo o que aconteceu ou vence nele.</div>
          <button type="button" className="tap" onClick={() => setHidden(h => !h)} aria-label={hidden ? "Mostrar valores" : "Ocultar valores"} style={{ border: `1px solid ${C.border}`, background: "transparent", color: C.muted, borderRadius: 10, width: 34, height: 34, flexShrink: 0, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>{hidden ? <EyeOff size={16} /> : <Eye size={16} />}</button>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(7, 1fr)", gap: 6 }}>
          {["D", "S", "T", "Q", "Q", "S", "S"].map((l, i) => <div key={i} style={{ textAlign: "center", fontSize: 10.5, fontWeight: 700, color: C.faint, letterSpacing: 0.4, paddingBottom: 4 }}>{l}</div>)}
          {cel.map((d, i) => {
            if (d === null) return <div key={`v${i}`} />;
            const e = porDia[iso(d)] || { rec: [], pagos: [], pend: [], tarefas: [] };
            const ehHoje = iso(d) === hoje;
            const passou = iso(d) < hoje;
            const pontos = [];
            if (e.rec.length) pontos.push(ponto("r", C.emerald, "o", e.rec.some(r => r.valorRecebido != null)));
            if (e.pagos.length) pontos.push(ponto("p", C.lavender, "o"));
            if (e.pend.length) pontos.push(ponto("n", passou ? C.coral : C.amber, "o"));
            const tp = e.tarefas.filter(t => t.status !== "Concluída");
            if (e.tarefas.length) pontos.push(ponto("t", tp.length && passou ? C.coral : tp.length ? C.amber : C.faint, "q"));
            return (
              <button key={d} type="button" className="tap" onClick={() => setDia(iso(d))} aria-label={`Dia ${d}`}
                style={{ height: 64, borderRadius: 12, background: C.border, border: ehHoje ? `1.5px solid ${C.emerald}` : "1.5px solid transparent", boxSizing: "border-box", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", gap: 8, cursor: "pointer", color: C.ink, fontFamily: "inherit", padding: 0 }}>
                <span style={{ fontSize: 14, fontWeight: ehHoje ? 800 : 600, color: ehHoje ? C.emerald : C.ink }}>{d}</span>
                <span style={{ display: "flex", gap: 4, height: 8, alignItems: "center" }}>{pontos}</span>
              </button>
            );
          })}
        </div>
        <div style={{ display: "flex", flexWrap: "wrap", alignItems: "center", gap: "10px 18px", marginTop: 24, fontSize: 11, color: C.faint, fontWeight: 600 }}>
          <span style={{ display: "flex", alignItems: "center", gap: 6 }}>{ponto("a", C.emerald, "o")}entrada</span>
          <span style={{ display: "flex", alignItems: "center", gap: 6 }}>{ponto("b", C.lavender, "o")}pago</span>
          <span style={{ display: "flex", alignItems: "center", gap: 6 }}>{ponto("c", C.amber, "o")}a pagar</span>
          <span style={{ display: "flex", alignItems: "center", gap: 6 }}>{ponto("d", C.coral, "o")}atrasado</span>
          <span style={{ display: "flex", alignItems: "center", gap: 6 }}>{ponto("e", C.amber, "q")}tarefa</span>
        </div>
      </div>
      <div style={{ height: 28 }} />
      {dia && <DiaModal iso={dia} ev={porDia[dia] || { rec: [], pagos: [], pend: [], tarefas: [] }} hidden={hidden} onClose={() => setDia(null)} />}
      {seletor && <SeletorMes mes={mes} onPick={setMes} onClose={() => setSeletor(false)} />}
    </div>
  );
}

function CustosTab({ custos, onAdd, onRemove, onUpdate, jumpTarget, onConsumeJump, fixos = [], fixosErro = false, onAddFixo, onUpdateFixo, onRemoveFixo }) {
  const [showFixos, setShowFixos] = useState(false);
  const [mesFiltro, setMesFiltro] = useState(currentMonth());
  const [showSeletorMesC, setShowSeletorMesC] = useState(false);
  const [showFontes, setShowFontes] = useState(false);
  useMesCorrenteAuto(setMesFiltro);
  const [fonteFiltro, setFonteFiltro] = useState("Todas");
  // Old records may still carry a fonte that is no longer offered (BB, plain "Transferência"); keep them filterable.
  const fontesLegadas = useMemo(() => [...new Set(custos.map(c => c.fonte).filter(f => f && !FONTES_FORM.includes(f)))], [custos]);
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [saving, setSaving] = useState(false);

  const filtrados = useMemo(() => {
    const list = custos.filter(c => c.mes === mesFiltro && fonteCombina(c, fonteFiltro));
    return [...list].sort((a, b) => {
      // Sem data de pagamento (a pagar / atrasados): por vencimento; no mesmo dia, maior valor primeiro, depois nome.
      if (!a.dataPagamento && !b.dataPagamento) {
        return String(a.vencimento || "9999").localeCompare(String(b.vencimento || "9999"))
          || (Number(b.valorPrevisto || 0) - Number(a.valorPrevisto || 0))
          || String(a.descricao || "").localeCompare(String(b.descricao || ""));
      }
      if (!a.dataPagamento) return 1;
      if (!b.dataPagamento) return -1;
      // Mesmo dia de pagamento: maior valor primeiro, depois nome.
      return a.dataPagamento.localeCompare(b.dataPagamento)
        || (Number(b.valorPago ?? b.valorPrevisto ?? 0) - Number(a.valorPago ?? a.valorPrevisto ?? 0))
        || String(a.descricao || "").localeCompare(String(b.descricao || ""));
    });
  }, [custos, mesFiltro, fonteFiltro]);

  const totals = useMemo(() => {
    const totalPrevisto = filtrados.reduce((s,c) => s + Number(c.valorPrevisto||0), 0);
    const totalPago = filtrados.reduce((s,c) => s + Number(c.valorPago||0), 0);
    const pagos = filtrados.filter(c => c.status === "Pago").length;
    const pendentes = filtrados.filter(c => statusEfetivo(c) === "Pendente").length;
    const atrasados = filtrados.filter(c => statusEfetivo(c) === "Atrasado").length;
    const porFonte = {};
    filtrados.forEach(c => { const k = contaDaFonte(c.fonte); porFonte[k] = (porFonte[k]||0) + Number(c.valorPago||0); });
    // Largest fonte first — same ordering as the dashboard's "Custos por fonte".
    const porFonteOrdenado = Object.fromEntries(Object.entries(porFonte).sort((a, b) => b[1] - a[1]));
    const faltaPagar = filtrados.filter(c => c.status !== "Pago").reduce((s,c) => s + Number(c.valorPrevisto||0), 0);
    const semValor = filtrados.filter(c => c.status !== "Pago" && !(Number(c.valorPrevisto||0) > 0)).length;
    const doPagos = filtrados.filter(c => c.status === "Pago");
    const difPagos = doPagos.reduce((s,c) => s + Number(c.valorPago||0) - Number(c.valorPrevisto||0), 0);
    return { totalPrevisto, totalPago, diferenca: totalPago-totalPrevisto, difPagos, faltaPagar, semValor, pagos, pendentes, atrasados, porFonte: porFonteOrdenado };
  }, [filtrados]);
  const serie = useMemo(() => serieSaidas(custos, mesFiltro, fonteFiltro), [custos, mesFiltro, fonteFiltro]);
  const meiosCustos = useMemo(() => notasMeios(filtrados), [filtrados]);
  const proximo = useMemo(() => proximoVencimento(filtrados), [filtrados]);
  // Maior custo do mês (fontes divididas somam pela descrição) — aparece na faixa do herói quando não há vencimento a mostrar.
  const maiorCusto = useMemo(() => {
    const m = new Map();
    filtrados.forEach(c => { const k = c.descricao || "—"; m.set(k, (m.get(k) || 0) + Number(c.valorPago ?? c.valorPrevisto ?? 0)); });
    let best = null;
    m.forEach((v, k) => { if (!best || v > best.valor) best = { descricao: k, valor: v }; });
    const total = [...m.values()].reduce((a, b) => a + b, 0);
    return best && best.valor > 0 ? { ...best, pct: total > 0 ? Math.round((best.valor / total) * 100) : 0 } : null;
  }, [filtrados]);

  function blankCusto(mes) {
    return { mes, ano: parseInt(mes.split("-")[0],10), descricao: "", vencimento: "", dataPagamento: "",
      valorPrevisto: "", valorPago: "", fonte: FONTES[0], status: "Pendente", obs: "" };
  }
  const [form, setForm] = useState(blankCusto(mesFiltro));
  const [pagarId, setPagarId] = useState(null);   // painel "Pagar" (janela curta); só grava no Confirmar

  const openNew = () => { setEditingId(null); setForm(blankCusto(mesFiltro)); setShowForm(true); };
  const formDeCusto = (c) => ({
    mes: c.mes, ano: c.ano, descricao: c.descricao, vencimento: c.vencimento || "",
    dataPagamento: c.dataPagamento || "", valorPrevisto: Number(c.valorPrevisto) > 0 ? fmtValorInput(c.valorPrevisto) : "",
    valorPago: fmtValorInput(c.valorPago), fonte: c.fonte, status: c.status, obs: c.obs || "", fixoId: c.fixoId || ""
  });
  const openEdit = (c) => {
    setEditingId(c.id);
    setForm(formDeCusto(c));
    setShowForm(true);
  };

  // "Lançar" on a fixo: opens the normal form pre-filled (nothing is saved until the person saves).
  const lancarFixo = (fx, pagoHoje = false, mesAlvo = null) => {
    const mf = mesAlvo || mesFiltro;
    setEditingId(null);
    // Sem valor/fonte no fixo: sugere os do lançamento do mês anterior com o mesmo nome (o formulário mostra; só grava no Salvar).
    const [ay, am] = mf.split("-").map(Number);
    const mesAnt = am === 1 ? `${ay - 1}-12` : `${ay}-${String(am - 1).padStart(2, "0")}`;
    const ant = custos.find(c => c.mes === mesAnt && (normDesc(c.descricao) === normDesc(fx.descricao) || nomeBaseCusto(c.descricao) === nomeBaseCusto(fx.descricao)));   // aceita "Unimed Novembro" como o mês anterior de "Unimed"
    const valorBase = Number(fx.valorPago || fx.valor || 0) || (ant ? Number(ant.valorPrevisto || ant.valorPago || 0) : 0);
    const pagoEsp = fx.valorPago || (ant && Number(ant.valorPago)) || valorBase || 0;
    setForm({ ...blankCusto(mf), fixoId: fx.id || "", descricao: fx.descricao, vencimento: vencimentoDoFixo(fx, mf),
      valorPrevisto: valorBase ? fmtValorInput(valorBase) : "", fonte: fx.fonte || (ant && ant.fonte) || "", obs: (ant && ant.obs) || "",
      ...(pagoHoje ? { status: "Pago", dataPagamento: todayISO(), valorPago: pagoEsp ? fmtValorInput(pagoEsp) : "" } : {}) });
    setShowForm(true);
  };

  useEffect(() => {
    if (!jumpTarget) return;
    const item = custos.find(c => c.id === jumpTarget.id);
    if (item) {
      setMesFiltro(item.mes);
      // "Pagar" vindo do Início/Central: abre o painel curto. Só grava quando você tocar em Confirmar pagamento.
      if (jumpTarget.pagar && item.status !== "Pago") setPagarId(item.id);
      else {
        openEdit(item);
        if (jumpTarget.pagar) setForm(f => ({ ...f, status: "Pago", dataPagamento: todayISO(), valorPago: f.valorPago || (item.valorPrevisto ? fmtValorInput(item.valorPrevisto) : "") }));
      }
    }
    if (jumpTarget.lancarFixo) {
      const fx = fixos.find(x => x.descricao === jumpTarget.lancarFixo);
      const m = jumpTarget.mes || currentMonth();
      if (fx) { setMesFiltro(m); lancarFixo(fx, false, m); }
    }
    if (jumpTarget.novo) openNew();
    if (jumpTarget.abrirFixos) setShowFixos(true);
    if (jumpTarget.fonte) { setFonteFiltro(jumpTarget.fonte); if (jumpTarget.mes) setMesFiltro(jumpTarget.mes); }
    onConsumeJump();
  }, [jumpTarget]);

  const submit = async (e) => {
    e.preventDefault();
    if (saving) return;
    if (!form.descricao || !form.vencimento) return;
    // Pendente pode ficar sem Valor Previsto (ex.: Unimed, que só se sabe o valor ao pagar). Pago continua exigindo o Valor Pago.
    let valorPrevistoNum = form.valorPrevisto === "" ? 0 : parseValorBR(form.valorPrevisto);
    const valorPagoNum = form.valorPago === "" ? null : parseValorBR(form.valorPago);
    if ((form.valorPrevisto !== "" && !isValorValido(valorPrevistoNum)) || (valorPagoNum !== null && !isValorValido(valorPagoNum))) {
      alert("O valor precisa ser maior que zero.");
      return;
    }
    if (form.status === "Pago" && !(valorPrevistoNum > 0) && valorPagoNum > 0) valorPrevistoNum = valorPagoNum;
    if (!(await confirmDateSanity(form.vencimento, "data de vencimento"))) return;
    if (!form.fonte) { alert("Escolha a Fonte de Pagamento antes de salvar."); return; }
    // Campos-chave: um custo Pago precisa de Valor Pago e Data de Pagamento, senão some dos saldos e do Anual.
    if (form.status === "Pago") {
      const faltam = [];
      if (valorPagoNum === null) faltam.push("Valor Pago");
      if (!form.dataPagamento) faltam.push("Data Pagamento");
      if (faltam.length) { alert(`Este custo está como Pago. Preencha: ${faltam.join(" e ")}.\n\nSe ainda não foi pago, mude o Status para Pendente.`); return; }
    }
    // Data de pagamento: erro de ano/mês (ex.: 03/12 em vez de 03/11) não pode passar batido. Só pergunta quando a data ou o status mudou.
    const origCusto = editingId ? custos.find(c => c.id === editingId) : null;
    if (form.status === "Pago" && form.dataPagamento) {
      if (!(await confirmDateSanity(form.dataPagamento, "data de pagamento"))) return;
      const mudouPgto = !origCusto || origCusto.status !== "Pago" || origCusto.dataPagamento !== form.dataPagamento;
      if (mudouPgto && form.dataPagamento > todayISO() && !(await confirmar(`A data do pagamento (${fmtDate(form.dataPagamento)}) ainda não chegou. Marcar como Pago mesmo assim?`, { titulo: "Data no futuro", okLabel: "Está correta" }))) return;
    }
    // Possível duplicado: mesma descrição, mesma fonte, mesma data E mesmo valor (várias corridas de Uber no mês, por exemplo, não disparam).
    if (!editingId) {
      const vNovo = (valorPagoNum !== null && valorPagoNum > 0) ? valorPagoNum : valorPrevistoNum;
      const igual = custos.find(c => c.mes === form.mes && normDesc(c.descricao) === normDesc(form.descricao) && c.fonte === form.fonte
        && ((form.vencimento && c.vencimento === form.vencimento) || (form.dataPagamento && c.dataPagamento === form.dataPagamento))
        && Math.abs(Number(c.valorPago ?? c.valorPrevisto ?? 0) - vNovo) < 0.005);
      if (igual && !(await confirmar(`Já existe "${igual.descricao}" em ${monthLabel(igual.mes)} com a fonte ${igual.fonte} (${fmtBRL(igual.valorPrevisto)}, ${igual.status}).\n\nSe for outra parte de um pagamento dividido, use outra fonte. Lançar mesmo assim?`, { titulo: "Possível duplicado", okLabel: "Lançar mesmo assim" }))) return;
    }
    // Valor muito acima do mesmo custo no mês anterior (erro de vírgula, ex.: 17600 em vez de 176,00). Só dispara em salto de 3x ou mais e de pelo menos R$ 300.
    if (!origCusto || Number(origCusto.valorPrevisto) !== valorPrevistoNum) {
      const mesAntC = shiftMonth(form.mes, -1);
      const baseC = Math.max(0, ...custos.filter(c => c.mes === mesAntC && normDesc(c.descricao) === normDesc(form.descricao)).map(c => Number(c.valorPrevisto || c.valorPago || 0)));
      if (baseC > 0 && valorPrevistoNum >= baseC * 3 && valorPrevistoNum - baseC >= 300
        && !(await confirmar(`O valor previsto (${fmtBRL(valorPrevistoNum)}) é mais de 3 vezes o de ${monthLabel(mesAntC)} (${fmtBRL(baseC)}) para "${form.descricao}".\n\nO valor está certo?`, { titulo: "Valor muito acima do normal", okLabel: "Está certo" }))) return;
    }
    // Confirmação da fonte: ao marcar Pago (ou trocar a fonte de um custo já Pago), mostra o resumo antes de gravar.
    if (form.status === "Pago") {
      const orig = origCusto;
      if (!orig || orig.status !== "Pago" || orig.fonte !== form.fonte) {
        const difPg = valorPagoNum - valorPrevistoNum;
        const linhaPrev = Math.abs(difPg) > 0.005 ? `\nPrevisto: ${fmtBRL(valorPrevistoNum)} (${difPg > 0 ? "+" : "−"}${fmtBRL(Math.abs(difPg))})` : "";
        const resumo = `${form.descricao}\nValor pago: ${fmtBRL(valorPagoNum)}${linhaPrev}\nFonte: ${form.fonte}\nData do pagamento: ${fmtDate(form.dataPagamento)}`;
        if (!(await confirmar(`${resumo}\n\nConfirma todos os dados?`, { titulo: "Marcar como Pago?", okLabel: "Sim, confirmar" }))) return;
      }
    }
    const valorPagoFinal = valorPagoNum;
    const payload = { ...form, valorPrevisto: valorPrevistoNum, valorPago: valorPagoFinal };
    setSaving(true);
    try {
      if (editingId) { await onUpdate(editingId, payload); } else { await onAdd(payload); }
      setForm(blankCusto(mesFiltro));
      setEditingId(null);
      setShowForm(false);
    } finally {
      setSaving(false);
    }
  };

  const grupos = useMemo(() => {
    const ordem = ["Atrasado", "Pendente", "Pago"];
    return ordem
      .map(status => {
        const items = filtrados.filter(c => statusEfetivo(c) === status);
        return { status, items, blocos: agruparDivididos(items) };
      })
      .filter(g => g.items.length > 0);
  }, [filtrados]);

  const GROUP_LABEL = { "Atrasado": "Atrasados", "Pendente": "A pagar", "Pago": "Pagos" };

  // Setas do modal de edição: percorrem os custos na MESMA ordem em que aparecem na lista.
  const ordemLista = useMemo(() => grupos.flatMap(g => g.blocos.flatMap(b => b.itens)), [grupos]);
  const idxEdicao = editingId ? ordemLista.findIndex(c => c.id === editingId) : -1;
  const navegarCusto = async (dir) => {
    const alvo = ordemLista[idxEdicao + dir];
    if (!alvo) return;
    const original = ordemLista[idxEdicao];
    const mudou = original && JSON.stringify(formDeCusto(original)) !== JSON.stringify(form);
    if (mudou && !(await confirmar("Há alterações não salvas neste custo. Descartar e ir para o outro?", { okLabel: "Descartar" }))) return;
    openEdit(alvo);
  };

  // "Pagar" na linha: abre o MESMO formulário já preenchido (Pago, hoje, valor previsto). Só grava quando você tocar em Salvar e confirmar.
  const pagarLinha = (c) => { setPagarId(c.id); };
  // Confirmação do painel "Pagar": mesmas checagens do formulário (datas e valor), mesma gravação.
  const confirmarPagamento = async (c, v) => {
    if (v.vencimento !== (c.vencimento || "") && !(await confirmDateSanity(v.vencimento, "data de vencimento"))) return;
    if (!(await confirmDateSanity(v.dataPagamento, "data de pagamento"))) return;
    if (v.dataPagamento > todayISO() && !(await confirmar(`A data do pagamento (${fmtDate(v.dataPagamento)}) ainda não chegou. Marcar como Pago mesmo assim?`, { titulo: "Data no futuro", okLabel: "Está correta" }))) return;
    let prevNum = v.valorPrevisto;
    if (!(prevNum > 0)) prevNum = v.valorPago;
    if (Number(c.valorPrevisto) !== prevNum) {
      const mesAntC = shiftMonth(c.mes, -1);
      const baseC = Math.max(0, ...custos.filter(x => x.mes === mesAntC && normDesc(x.descricao) === normDesc(c.descricao)).map(x => Number(x.valorPrevisto || x.valorPago || 0)));
      if (baseC > 0 && prevNum >= baseC * 3 && prevNum - baseC >= 300
        && !(await confirmar(`O valor previsto (${fmtBRL(prevNum)}) é mais de 3 vezes o de ${monthLabel(mesAntC)} (${fmtBRL(baseC)}) para "${c.descricao}".\n\nO valor está certo?`, { titulo: "Valor muito acima do normal", okLabel: "Está certo" }))) return;
    }
    const payload = { ...formDeCusto(c), vencimento: v.vencimento, valorPrevisto: prevNum, valorPago: v.valorPago, dataPagamento: v.dataPagamento, fonte: v.fonte, status: "Pago" };
    await onUpdate(c.id, payload);
    setPagarId(null);
  };
  // "Editar tudo" no painel: leva o que já foi digitado para o formulário completo (nada é gravado ainda).
  const pagarParaFormulario = (c, v) => {
    setPagarId(null);
    setEditingId(c.id);
    setForm({ ...formDeCusto(c), status: "Pago", vencimento: v.vencimento, valorPrevisto: v.valorPrevisto > 0 ? fmtValorInput(v.valorPrevisto) : "", valorPago: v.valorPago > 0 ? fmtValorInput(v.valorPago) : "", dataPagamento: v.dataPagamento, fonte: v.fonte });
    setShowForm(true);
  };
  // One cost row. `embutido` = drawn inside the outline of a split cost (flatter, no own shadow).
  const renderLinhaCusto = (c, i, accent, embutido) => (
    <div key={c.id} className="tap in" onClick={() => openEdit(c)} style={{
      display: "flex", alignItems: "center", gap: 12, background: C.card,
      boxShadow: embutido ? "none" : shadowSm, padding: "14px 14px 14px 15px",
      borderRadius: embutido ? 13 : 14,
      cursor: "pointer", position: "relative", animationDelay: `${Math.min(i,6)*30}ms`
    }}>
      <div style={{ position: "absolute", left: 0, top: 10, bottom: 10, width: 3, borderRadius: 3, background: accent }} />
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ fontWeight: 700, color: C.ink, fontSize: 15 }}>
          {c.descricao}
        </div>
        <div style={{ fontSize: 11.5, color: C.muted, marginTop: 4, display: "flex", alignItems: "center", flexWrap: "wrap", gap: "0 6px" }}>
          <span>Venc. <DataLinha d={c.vencimento} />{c.dataPagamento ? <> · Pago <DataLinha d={c.dataPagamento} /></> : null} ·</span>
          <span style={{ display: "inline-flex", alignItems: "center", gap: 5 }}>
            <span style={{ width: 8, height: 8, borderRadius: 3, background: fonteColor(c.fonte), flexShrink: 0 }} />
            {c.fonte}
          </span>
        </div>
        {c.status !== "Pago" && (() => {
          const d = diasAteVenc(c.vencimento);
          if (d === null || d > 7) return null;
          const atrasado = d < 0;
          return (
            <div style={{ fontSize: 11, fontWeight: 700, marginTop: 5, color: atrasado ? C.coral : C.amber }}>
              {atrasado ? fmtAtraso(-d) : d === 0 ? "Vence hoje" : `Vence em ${d} ${d === 1 ? "dia" : "dias"}`}
            </div>
          );
        })()}
      </div>
      <div style={{ flexShrink: 0, textAlign: "right" }}>
        <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontWeight: 700, fontSize: 17, color: C.ink }}>
          {Number(c.valorPago ?? c.valorPrevisto ?? 0) > 0 ? fmtBRL(c.valorPago ?? c.valorPrevisto) : <span style={{ fontFamily: "inherit", fontSize: 13, color: C.muted }}>sem valor</span>}
        </div>
        {c.valorPago != null && Math.abs(Number(c.valorPago) - Number(c.valorPrevisto || 0)) > 0.005 && (
          <div style={{ fontSize: 10.5, color: C.faint, marginTop: 3 }}>previsto {fmtBRL(c.valorPrevisto)}</div>
        )}
        {c.status === "Pago" && c.valorPago == null && (
          <div style={{ fontSize: 10.5, fontWeight: 700, color: C.amberDeep, marginTop: 3 }}>sem valor pago</div>
        )}
      </div>
      {c.status !== "Pago" && (
        <button type="button" className="tap" onClick={(e) => { e.stopPropagation(); pagarLinha(c); }} title="Marcar como pago (abre o painel Pagar)" style={{ border: `1px solid ${C.emerald}`, background: C.emeraldSoft, color: C.emerald, borderRadius: 10, padding: "6px 11px", fontSize: 12, fontWeight: 700, cursor: "pointer", flexShrink: 0, fontFamily: "inherit" }}>Pagar</button>
      )}
      <button onClick={async (e) => { e.stopPropagation(); if (await confirmar("Remover este custo?", { perigo: true, okLabel: "Remover" })) onRemove(c.id); }} title="Remover" style={{
        border: "none", background: "transparent", color: C.faint, cursor: "pointer",
        padding: 4, display: "flex", alignItems: "center", flexShrink: 0
    }}>
        <Trash2 size={16} />
      </button>
                      </div>
  );


  return (
    <div>
      <TabHero titulo="Custos" mesLabel={monthLabel(mesFiltro)} onLabelClick={() => setShowSeletorMesC(true)}
        destaque={(totals.pendentes + totals.atrasados > 0)
          ? { rotulo: "Falta pagar", valor: fmtBRL(totals.faltaPagar), cor: totals.atrasados > 0 ? "#FF8A76" : "#FFC53D", sub: `Pago ${fmtBRL(totals.totalPago)} de ${fmtBRL(totals.totalPrevisto)}${totals.difPagos < -0.005 ? ` · ${fmtBRL(-totals.difPagos)} abaixo do previsto` : totals.difPagos > 0.005 ? ` · ${fmtBRL(totals.difPagos)} acima do previsto` : ""}${totals.semValor > 0 ? ` · + ${totals.semValor} sem valor` : ""}` }
          : { rotulo: "Pago no mês", valor: fmtBRL(totals.totalPago), cor: "#4FE8BE", sub: `de ${fmtBRL(totals.totalPrevisto)} previsto${filtrados.length > 0 && totals.diferenca < -0.005 ? ` · ${fmtBRL(-totals.diferenca)} abaixo do previsto` : totals.diferenca > 0.005 ? ` · ${fmtBRL(totals.diferenca)} acima do previsto` : ""}` }}
        chips={[
          ...(totals.pagos > 0 ? [{ t: `${totals.pagos} ${totals.pagos === 1 ? "pago" : "pagos"}`, cor: "#4FE8BE" }] : []),
          ...(totals.pendentes > 0 ? [{ t: `${totals.pendentes} ${totals.pendentes === 1 ? "pendente" : "pendentes"}`, cor: "#FFC53D" }] : []),
          ...(totals.atrasados > 0 ? [{ t: `${totals.atrasados} ${totals.atrasados === 1 ? "atrasado" : "atrasados"}`, cor: "#FF8A76" }] : [])
        ]}
        pct={totals.totalPrevisto > 0 ? (totals.totalPago / totals.totalPrevisto) * 100 : 0}
        pctLabel={totals.totalPrevisto > 0 ? `${Math.round((totals.totalPago / totals.totalPrevisto) * 100)}% do previsto pago` : null}
        faixa={proximo ? (
          <button type="button" className="tap" onClick={() => openEdit(proximo.item.orig || proximo.item)}
            style={{ width: "100%", display: "flex", alignItems: "center", gap: 10, textAlign: "left", fontFamily: "inherit", cursor: "pointer", padding: "8px 12px", borderRadius: 12, background: "rgba(255,255,255,0.05)", border: "1px solid rgba(255,255,255,0.10)" }}>
            <span style={{ width: 10, height: 10, borderRadius: 5, background: proximo.cor, boxShadow: `0 0 9px ${proximo.cor}`, flexShrink: 0 }} />
            <span style={{ flex: 1, minWidth: 0 }}>
              <span style={{ display: "block", fontSize: 10, fontWeight: 700, color: "#8B93B5", textTransform: "uppercase", letterSpacing: 0.5 }}>Próximo vencimento</span>
              <span style={{ display: "block", fontSize: 13, fontWeight: 700, color: "#F3F5FA", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{proximo.item.descricao}{proximo.item.vencimento ? ` · ${fmtDate(proximo.item.vencimento)}` : ""}</span>
            </span>
            <span style={{ textAlign: "right", flexShrink: 0 }}>
              <span style={{ display: "block", fontFamily: "'IBM Plex Mono', monospace", fontSize: 13, fontWeight: 700, color: "#F3F5FA" }}>{Number(proximo.item.valorPrevisto) > 0 ? fmtBRL(proximo.item.valorPrevisto) : "sem valor"}</span>
              <span style={{ display: "block", fontSize: 11, fontWeight: 700, color: proximo.cor }}>{proximo.texto}</span>
            </span>
          </button>
        ) : maiorCusto ? (
          <div style={{ display: "flex", alignItems: "center", gap: 10, padding: "8px 12px", borderRadius: 12, background: "rgba(255,255,255,0.05)", border: "1px solid rgba(255,255,255,0.10)" }}>
            <span style={{ flex: 1, minWidth: 0 }}>
              <span style={{ display: "block", fontSize: 10, fontWeight: 700, color: "#8B93B5", textTransform: "uppercase", letterSpacing: 0.5 }}>Maior custo do mês</span>
              <span style={{ display: "block", fontSize: 13, fontWeight: 700, color: "#F3F5FA", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{maiorCusto.descricao}</span>
            </span>
            <span style={{ textAlign: "right", flexShrink: 0 }}>
              <span style={{ display: "block", fontFamily: "'IBM Plex Mono', monospace", fontSize: 13, fontWeight: 700, color: "#F3F5FA" }}>{fmtBRL(maiorCusto.valor)}</span>
              <span style={{ display: "block", fontSize: 11, fontWeight: 700, color: "#8B93B5" }}>{maiorCusto.pct}% do mês</span>
            </span>
          </div>
        ) : null}
        acao={{ label: "Novo", onClick: openNew }}
        onPrev={() => setMesFiltro(m => shiftMonth(m, -1))} onNext={() => setMesFiltro(m => shiftMonth(m, 1))}
        rodapeExtra={(
          <button type="button" className="tap" onClick={() => setShowFontes(true)} aria-label="Filtrar por fonte de pagamento"
            style={{ display: "flex", alignItems: "center", gap: 6, height: 34, padding: "0 12px", borderRadius: 11, cursor: "pointer", fontFamily: "inherit", fontSize: 12.5, fontWeight: 700,
              border: `1px solid ${fonteFiltro !== "Todas" ? "#00E0A8" : "rgba(255,255,255,0.14)"}`, background: fonteFiltro !== "Todas" ? "rgba(0,224,168,0.14)" : "rgba(255,255,255,0.06)", color: fonteFiltro !== "Todas" ? "#4FE8BE" : "#D5DBF5" }}>
            {fonteFiltro === "Todas" ? "Todas as fontes" : fonteFiltro}<ChevronDown size={14} />
          </button>
        )} />
      {showFontes && (
        <Modal title="Fonte de pagamento" onClose={() => setShowFontes(false)}>
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            {["Todas", ...FONTES_FORM, ...fontesLegadas].map(f => {
              const sel = fonteFiltro === f;
              return (
                <button key={f} type="button" className="tap" onClick={() => { setFonteFiltro(f); setShowFontes(false); }}
                  style={{ display: "flex", alignItems: "center", justifyContent: "space-between", textAlign: "left", fontFamily: "inherit", fontSize: 14, fontWeight: sel ? 800 : 600, padding: "11px 14px", borderRadius: 12, cursor: "pointer",
                    border: `1px solid ${sel ? C.emerald : C.border}`, background: sel ? C.emeraldSoft : "transparent", color: sel ? C.emerald : C.ink }}>
                  {f === "Todas" ? "Todas as fontes" : f}{sel && <Check size={16} />}
                </button>
              );
            })}
          </div>
        </Modal>
      )}
      {showSeletorMesC && <SeletorMes mes={mesFiltro} onPick={setMesFiltro} onClose={() => setShowSeletorMesC(false)} />}

      {Object.keys(totals.porFonte).length > 0 && (
        <div className={serie.temDados ? "grid2c" : undefined} style={{ marginBottom: 20 }}>
        <div className="in" style={{ background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: 16, display: "flex", flexDirection: "column" }}>
          <TituloCard Icone={IcoDonut} mb={10}>Por fonte de pagamento</TituloCard>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 18, flexWrap: "wrap", flex: 1 }}>
            <div style={{ width: 170, height: 170, flexShrink: 0, position: "relative" }}>
              <DonutTotal total={Object.values(totals.porFonte).reduce((t, v) => t + v, 0)} />
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie stroke="none" data={Object.entries(totals.porFonte).map(([name,value])=>({name,value}))} dataKey="value" nameKey="name" innerRadius={50} outerRadius={80} paddingAngle={Object.keys(totals.porFonte).length > 1 ? 2 : 0}>
                    {Object.keys(totals.porFonte).map((f) => <Cell key={f} fill={fonteColor(f)} />)}
                  </Pie>
                  <Tooltip separator=": " formatter={(v) => fmtBRL(v)} contentStyle={{ borderRadius: 10, border: "none", background: C.card, boxShadow: shadowMd, fontSize: 12, color: C.ink }} itemStyle={{ color: C.ink }} labelStyle={{ color: C.muted }} />
                </PieChart>
              </ResponsiveContainer>
            </div>
            <div style={{ display: "flex", flexDirection: "column", gap: 6, flex: "0 1 auto" }}>
              {Object.entries(totals.porFonte).map(([f,v],i) => (
                <div key={f} style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 12 }}>
                  <span style={{ width: 8, height: 8, borderRadius: 3, background: fonteColor(f), flexShrink: 0 }} />
                  <span style={{ color: C.ink, minWidth: 112 }}>{f}</span>
                  <span style={{ fontSize: 10.5, color: C.faint, minWidth: 28, textAlign: "right" }}>{pctDe(v, Object.values(totals.porFonte).map(x => ({ value: x })))}</span>
                  <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.muted, fontSize: 11.5 }}>{fmtBRL(v)}</span>
                </div>
              ))}
              {meiosCustos.length > 0 && <div style={{ fontSize: 10.5, color: C.faint, marginTop: 6 }}>{meiosCustos.join(" · ")}</div>}
            </div>
          </div>
        </div>
        {serie.temDados && <SaidasMesCard serie={serie} mesLabel={monthLabel(mesFiltro)} />}
        </div>
      )}

      <FixosLed fixos={fixos} custos={custos} mes={mesFiltro} erro={fixosErro} onOpen={() => setShowFixos(true)} />


      {grupos.length === 0 ? (
        (fonteFiltro !== "Todas" && custos.some(c => c.mes === mesFiltro))
          ? <EstadoVazio Icone={IcoLista} titulo="Nada nesta fonte" texto={`Em ${monthLabel(mesFiltro)} não há custos em ${fonteFiltro}.`} acaoLabel="Ver todas as fontes" onAcao={() => setFonteFiltro("Todas")} />
          : <EstadoVazio Icone={IcoLista} titulo={`Nenhum custo em ${monthLabel(mesFiltro)}`} texto="Lance o primeiro custo do mês ou lance um fixo pela lista de Fixos." acaoLabel="+ Novo custo" onAcao={openNew} />
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
          {grupos.map(g => {
            const totalGrupo = g.items.reduce((s,c) => s + Number(c.valorPago ?? c.valorPrevisto ?? 0), 0);
            const accent = STATUS_ACCENT[g.status] || C.border;
            return (
              <div key={g.status}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10, padding: "0 2px" }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 7 }}>
                    <span style={{ width: 7, height: 7, borderRadius: "50%", background: accent }} />
                    <span style={{ fontWeight: 700, fontSize: 12.5, color: C.pageInk, textTransform: "uppercase", letterSpacing: 0.5 }}>
                      {GROUP_LABEL[g.status]}
                    </span>
                    <span style={{ fontSize: 11, fontWeight: 700, color: C.pageMuted, background: C.pageChip, borderRadius: 10, padding: "1px 7px" }}>
                      {g.items.length}
                    </span>
                  </div>
                  <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 12, color: C.pageMuted }}>{totalGrupo > 0.005 || g.items.length === 0 ? fmtBRL(totalGrupo) : "sem valor"}</span>
                </div>
                <div className="listaCols" style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                  {g.blocos.map((b, bi) => {
                    const linhas = b.itens.map((c, i) => renderLinhaCusto(c, bi + i, accent, b.dividido));
                    if (!b.dividido) return linhas;
                    return (
                      <div key={b.key} className="in" style={{
                        border: `1px solid ${C.lavender}55`, background: "rgba(154,165,209,0.05)", borderRadius: 18,
                        padding: 7, display: "flex", flexDirection: "column", gap: 6
                      }}>
                        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "3px 9px 1px", fontSize: 10.5, fontWeight: 700, letterSpacing: 0.4, textTransform: "uppercase", color: C.lavender }}>
                          <span>{new Set(b.itens.map(x => x.fonte)).size === 1 ? `${b.itens.length} pagamentos · ${b.itens[0].fonte}` : `Dividido em ${b.itens.length} fontes`}</span>
                          <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.muted, letterSpacing: 0 }}>{fmtBRL(b.total)}</span>
                        </div>
                        {linhas}
                      </div>
                    );
                  })}
                </div>
              </div>
            );
          })}
        </div>
      )}


      {pagarId && (() => {
        const pc = custos.find(x => x.id === pagarId);
        if (!pc) return null;
        const outros = custos.filter(x => x.id !== pc.id && x.mes === pc.mes && normDesc(x.descricao) === normDesc(pc.descricao) && x.fonte !== pc.fonte);
        return <PagarModal key={pc.id} custo={pc} outros={outros} onClose={() => setPagarId(null)} onConfirm={(v) => confirmarPagamento(pc, v)} onEditarTudo={(v) => pagarParaFormulario(pc, v)} />;
      })()}
      {showFixos && <FixosModal fixos={fixos} custos={custos} mes={mesFiltro} onLancar={(fx, pago) => { setShowFixos(false); lancarFixo(fx, pago); }} onAdd={onAddFixo} onUpdate={onUpdateFixo} onRemove={onRemoveFixo} onClose={() => setShowFixos(false)} />}

      {showForm && (
        <Modal
          title={editingId ? "Editar custo" : "Novo custo"}
          headerExtra={editingId && idxEdicao >= 0 ? (
            <div style={{ display: "flex", alignItems: "center", gap: 6, marginLeft: "auto", marginRight: 10 }}>
              <span style={{ fontSize: 11.5, color: C.faint, fontWeight: 600 }}>{idxEdicao + 1} de {ordemLista.length}</span>
              {[[-1, "Custo anterior", "‹"], [1, "Próximo custo", "›"]].map(([d, rot, ch]) => (
                <button key={d} type="button" aria-label={rot} title={rot} onClick={() => navegarCusto(d)} disabled={!ordemLista[idxEdicao + d]}
                  style={{ border: `1px solid ${C.border}`, background: C.card, color: C.ink, borderRadius: 10, width: 34, height: 32, fontSize: 18, fontWeight: 700, lineHeight: 1, cursor: ordemLista[idxEdicao + d] ? "pointer" : "default", opacity: ordemLista[idxEdicao + d] ? 1 : 0.35 }}>{ch}</button>
              ))}
            </div>
          ) : null}
          onClose={() => { setShowForm(false); setEditingId(null); }}
          footer={
            <button type="submit" form="custo-form" disabled={saving} style={{ ...addBtnStyle, width: "100%", justifyContent: "center", opacity: saving ? 0.7 : 1, cursor: saving ? "default" : "pointer" }}>
              <Check size={16}/> {saving ? "Salvando..." : (editingId ? "Salvar alterações" : "Salvar custo")}
            </button>
          }
        >
          <form id="custo-form" onSubmit={submit} style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, padding: "4px 0 24px" }}>
            <Field label="Descrição / Categoria" span={2}><TextInput required value={form.descricao} onChange={e=>setForm({...form,descricao:e.target.value})} /></Field>
            <Field label="Vencimento"><TextInput type="date" required value={form.vencimento} onChange={e=>setForm({...form,vencimento:e.target.value})} /></Field>
            <Field label="Data Pagamento"><TextInput type="date" value={form.dataPagamento} onChange={e=>setForm({...form,dataPagamento:e.target.value})} /></Field>
            <Field label="Valor Previsto (R$)"><TextInput type="text" inputMode="decimal" placeholder="0,00" value={form.valorPrevisto} onChange={e=>setForm({...form,valorPrevisto:e.target.value})} onBlur={() => setForm(f => ({ ...f, valorPrevisto: f.valorPrevisto === "" ? "" : fmtValorInput(parseValorBR(f.valorPrevisto)) }))} /></Field>
            <Field label="Valor Pago (R$)"><TextInput type="text" inputMode="decimal" placeholder="0,00" value={form.valorPago} onChange={e=>setForm({...form,valorPago:e.target.value})} onBlur={() => setForm(f => ({ ...f, valorPago: f.valorPago === "" ? "" : fmtValorInput(parseValorBR(f.valorPago)) }))} /></Field>
            <Field label="Fonte de Pagamento"><SelectInput options={opcoesFonte(form.fonte)} placeholder="Escolha a fonte" value={form.fonte} onChange={e=>setForm({...form,fonte:e.target.value})} /></Field>
            <Field label="Status"><SelectInput options={STATUS_CUSTO} value={form.status} onChange={e => {
              // Marking a custo as Pago fills, right here in the form (still editable before saving),
              // the payment date and the paid value when they are empty.
              const st = e.target.value;
              setForm(f => {
                const n = { ...f, status: st };
                if (st === "Pago") {
                  if (!f.dataPagamento) n.dataPagamento = todayISO();
                  if (parseValorBR(f.valorPago) === 0 && f.valorPrevisto !== "") n.valorPago = f.valorPrevisto;
                }
                return n;
              });
            }} /></Field>
            <Field label="Observações" span={2}><TextArea rows={4} style={{ height: 120 }} value={form.obs} onChange={e=>setForm({...form,obs:e.target.value})} /></Field>
          </form>
        </Modal>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Receitas Mensais                                                   */
/* ------------------------------------------------------------------ */

function ReceitasTab({ receitas, onAdd, onRemove, onUpdate, inicioContagem, jumpTarget, onConsumeJump, recRec = [], recErro = false, onAddRec, onUpdateRec, onRemoveRec }) {
  const [showRec, setShowRec] = useState(false);
  const [mesFiltro, setMesFiltro] = useState(currentMonth());
  const [showSeletorMesR, setShowSeletorMesR] = useState(false);
  useMesCorrenteAuto(setMesFiltro);
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [saving, setSaving] = useState(false);

  const filtradas = useMemo(() => {
    const list = receitas.filter(r => r.mes === mesFiltro);
    return [...list].sort((a, b) => {
      if (!a.dataRecebimento && !b.dataRecebimento) return 0;
      if (!a.dataRecebimento) return 1;
      if (!b.dataRecebimento) return -1;
      return a.dataRecebimento.localeCompare(b.dataRecebimento);
    });
  }, [receitas, mesFiltro]);

  // Depósitos are listed, but are not income: totals, charts and the next-to-receive led only see the rest.
  const rendas = useMemo(() => filtradas.filter(r => !ehDeposito(r)), [filtradas]);
  const depositosLista = useMemo(() => filtradas.filter(ehDeposito), [filtradas]);

  const totals = useMemo(() => {
    const totalPrevisto = rendas.reduce((s,r) => s + Number(r.valorPrevisto||0), 0);
    const totalRecebido = rendas.reduce((s,r) => s + Number(r.valorRecebido||0), 0);
    const recebidas = rendas.filter(r => r.status === "Recebido").length;
    const pendentes = rendas.filter(r => r.status !== "Recebido").length;
    const aReceber = rendas.filter(r => r.status !== "Recebido").reduce((s,r) => s + Number(r.valorPrevisto||0), 0);
    return { totalPrevisto, totalRecebido, diferenca: totalRecebido-totalPrevisto, aReceber, recebidas, pendentes };
  }, [rendas]);

  const comoCustos = useMemo(() => receitasComoCustos(receitas.filter(r => !ehDeposito(r))), [receitas]);
  const serie = useMemo(() => serieSaidas(comoCustos, mesFiltro, "Todas", inicioContagem), [comoCustos, mesFiltro, inicioContagem]);
  const proximo = useMemo(() => proximoVencimento(receitasComoCustos(rendas)), [rendas]);
  const porConta = useMemo(() => {
    const m = {};
    rendas.forEach(r => { const v = Number(r.valorRecebido || 0); if (v > 0) { const k = contaDaFonte(r.contaDestino || "—"); m[k] = (m[k] || 0) + v; } });
    return Object.entries(m).sort((a, b) => b[1] - a[1]);
  }, [rendas]);
  const meiosRec = useMemo(() => notasMeios(receitasComoCustos(rendas).filter(c => c.status === "Pago")), [rendas]);

  // Receitas habituais: títulos que entraram no mês anterior e ainda não existem neste mês (só no mês corrente). Só sugerem: nada é gravado.
  const [dispRec, setDispRec] = useState(0);
  useEffect(() => { const f = () => setDispRec(v => v + 1); DISP_OUVINTES.add(f); return () => { DISP_OUVINTES.delete(f); }; }, []);
  const esperadas = useMemo(() => (mesFiltro !== currentMonth() ? [] : esperadasReceitas(receitas, recRec, mesFiltro)), [receitas, recRec, mesFiltro, dispRec]);
  // Rótulo curto (1ª palavra) só quando não confunde: se dois títulos diferentes (recebidos ou esperados) começam igual, como "Aluguel Via" e "Aluguel Chapada", mostra o nome inteiro.
  const primeiraPalavra = (t) => String(tituloCaso(t || "Receita")).split(/\s+/)[0];
  const palavrasRepetidas = useMemo(() => {
    const por = {};
    [...rendas.filter(r => r.status === "Recebido").map(r => r.descricao || ""), ...esperadas.map(g => g.titulo || "")].forEach(t => {
      const k = primeiraPalavra(t).toUpperCase(); (por[k] = por[k] || new Set()).add(String(t).toUpperCase());
    });
    return new Set(Object.keys(por).filter(k => por[k].size > 1));
  }, [rendas, esperadas]);
  const rotuloReceita = (t) => {
    if (!palavrasRepetidas.has(primeiraPalavra(t).toUpperCase())) return primeiraPalavra(t);
    const nome = String(tituloCaso(t || "Receita"));
    const [p, ...resto] = nome.split(" ");
    // Primeira palavra repetida (Aluguel…): abrevia ela para o que diferencia aparecer no bloco.
    return resto.length && p.length > 4 ? `${p.slice(0, 2)}. ${resto.join(" ")}` : nome;
  };
  // Pílulas do herói: uma por entrada já recebida (título + bolinha da conta); no toque abre a própria receita. Título repetido ganha o dia.
  const pilulasRec = useMemo(() => {
    const rec = rendas.filter(r => r.status === "Recebido");
    const cont = {};
    rec.forEach(r => { const k = (r.descricao || "").toUpperCase(); cont[k] = (cont[k] || 0) + 1; });
    return rec.map(r => {
      const nome = tituloCaso(r.descricao || "Receita");
      const dup = cont[(r.descricao || "").toUpperCase()] > 1;
      return { r, label: rotuloReceita(r.descricao), cheio: dup && r.dataRecebimento ? `${nome} ${fmtDate(r.dataRecebimento).slice(0, 5)}` : nome };
    });
  }, [rendas, palavrasRepetidas]);
  // Receita esperada (habitual): o formulário já vem como Recebido, com previsto, recebido, categoria, conta e observações do mês anterior (previsto e recebido diferem, por causa de descontos); sem recebido anterior, o Valor Recebido fica vazio para você digitar (o app não deixa salvar como Recebido sem ele). Nunca copia o previsto para o recebido.
  const abrirEsperada = (g) => {
    destinoManual.current = true;
    setEditingId(null);
    const dia = Math.min(g.dia || 1, daysInMonthOf(mesFiltro));
    const dataHab = `${mesFiltro}-${String(dia).padStart(2, "0")}`;
    const dataRec = dataHab > todayISO() ? todayISO() : dataHab;   // como já vem "Recebido", a data não passa de hoje
    setForm({ ...blankReceita(mesFiltro), descricao: g.descricao, categoria: g.categoria || g.catAnt || "", contaDestino: g.conta || g.contaAnt || FONTES[1], obs: g.obsAnt || "", valorPrevisto: fmtValorInput(g.prevAnt > 0 ? g.prevAnt : g.valor), valorRecebido: g.recAnt > 0 ? fmtValorInput(g.recAnt) : "", status: "Recebido", dataRecebimento: dataRec });
    setShowForm(true);
  };

  function blankReceita(mes) {
    return { mes, ano: parseInt(mes.split("-")[0],10), descricao: "", dataRecebimento: "",
      valorPrevisto: "", valorRecebido: "", categoria: "", contaDestino: FONTES[1], status: "Pendente", obs: "" };
  }
  const [form, setForm] = useState(blankReceita(mesFiltro));
  const destinoManual = useRef(false);

  const openNew = () => { destinoManual.current = false; setEditingId(null); setForm(blankReceita(mesFiltro)); setShowForm(true); };
  useEffect(() => {
    if (!jumpTarget) return;
    const item = jumpTarget.id ? receitas.find(r => r.id === jumpTarget.id) : null;
    if (item) { setMesFiltro(item.mes); openEdit(item); }
    if (jumpTarget.novo) openNew();
    onConsumeJump && onConsumeJump();
  }, [jumpTarget]);
  const openEdit = (r) => {
    destinoManual.current = true;
    setEditingId(r.id);
    setForm({
      mes: r.mes, ano: r.ano, descricao: r.descricao, dataRecebimento: r.dataRecebimento || "",
      valorPrevisto: Number(r.valorPrevisto) > 0 ? fmtValorInput(r.valorPrevisto) : "", valorRecebido: fmtValorInput(r.valorRecebido),
      categoria: r.categoria || "", contaDestino: r.contaDestino, status: r.status, obs: r.obs || ""
    });
    setShowForm(true);
  };

  // Same two-block layout as Custos: what is still to come first, then what already came in.
  const gruposRec = useMemo(() => [
    { chave: "aberto", rotulo: "A receber", accent: C.amber, items: rendas.filter(r => r.status !== "Recebido") },
    { chave: "recebido", rotulo: "Recebidas", accent: C.emerald, items: rendas.filter(r => r.status === "Recebido") },
    { chave: "deposito", rotulo: "Depósitos de dinheiro (não contam como receita)", accent: C.lavender, items: depositosLista },
  ].filter(g => g.items.length > 0), [rendas, depositosLista]);

  const renderLinhaReceita = (r) => (
    <>
      <div style={{ flex: 1, minWidth: 0 }}>
        <div style={{ fontWeight: 700, color: C.ink, fontSize: 15 }}>{tituloBonito(r.descricao)}</div>
        <div style={{ fontSize: 11.5, color: C.muted, marginTop: 4, display: "flex", alignItems: "center", flexWrap: "wrap", gap: "0 6px" }}>
          <span>
            {r.status === "Pendente" ? "Previsto para" : "Recebido"} <DataLinha d={r.dataRecebimento} />{r.categoria ? ` · ${r.categoria}` : ""}{r.contaDestino ? " ·" : ""}
          </span>
          {r.contaDestino && (
            <span style={{ display: "inline-flex", alignItems: "center", gap: 5 }}>
              <span style={{ width: 8, height: 8, borderRadius: 3, background: fonteColorIn(r.contaDestino), flexShrink: 0 }} />
              {r.contaDestino}
            </span>
          )}
        </div>
      </div>
      <div style={{ textAlign: "right", minWidth: 92 }}>
        <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontWeight: 700, fontSize: 14.5, color: C.ink }}>
          {Number(r.valorRecebido ?? r.valorPrevisto ?? 0) > 0 ? fmtBRL(r.valorRecebido ?? r.valorPrevisto) : <span style={{ fontFamily: "inherit", fontSize: 13, color: C.muted }}>sem valor</span>}
        </div>
        {r.valorRecebido != null && Math.abs(Number(r.valorRecebido) - Number(r.valorPrevisto || 0)) > 0.005 && (
          <div style={{ fontSize: 10.5, color: C.faint, marginTop: 3 }}>previsto {fmtBRL(r.valorPrevisto)}</div>
        )}
        {r.status !== "Recebido" && r.status !== "Pendente" && <div style={{ marginTop: 5 }}><StatusPill status={r.status} /></div>}
      </div>
    </>
  );

  const submit = async (e) => {
    e.preventDefault();
    if (saving) return;
    if (!form.descricao || !form.dataRecebimento) return;
    // Pendente pode ficar sem Valor Previsto (valor que só se sabe ao receber). Recebida continua exigindo o Valor Recebido.
    let valorPrevistoNum = form.valorPrevisto === "" ? 0 : parseValorBR(form.valorPrevisto);
    const valorRecebidoNum = form.valorRecebido === "" ? null : parseValorBR(form.valorRecebido);
    if ((form.valorPrevisto !== "" && !isValorValido(valorPrevistoNum)) || (valorRecebidoNum !== null && !isValorValido(valorRecebidoNum))) {
      alert("O valor precisa ser maior que zero.");
      return;
    }
    if (form.status === "Recebido" && !(valorPrevistoNum > 0) && valorRecebidoNum > 0) valorPrevistoNum = valorRecebidoNum;
    if (!(await confirmDateSanity(form.dataRecebimento, "data de recebimento"))) return;
    if (form.status === "Recebido" && valorRecebidoNum === null) {
      alert("Esta receita está como Recebida. Preencha o Valor Recebido.\n\nSe ainda não entrou, mude o Status para Pendente.");
      return;
    }
    // Data de recebimento no futuro: só pergunta quando a data ou o status mudou.
    const origRec = editingId ? receitas.find(r => r.id === editingId) : null;
    if (form.status === "Recebido" && form.dataRecebimento) {
      const mudouRec = !origRec || origRec.status !== "Recebido" || origRec.dataRecebimento !== form.dataRecebimento;
      if (mudouRec && form.dataRecebimento > todayISO() && !(await confirmar(`A data do recebimento (${fmtDate(form.dataRecebimento)}) ainda não chegou. Marcar como Recebida mesmo assim?`, { titulo: "Data no futuro", okLabel: "Está correta" }))) return;
    }
    // Confirmação da conta de destino: ao marcar Recebido (ou trocar a conta de uma receita já Recebida).
    if (form.status === "Recebido") {
      const orig = origRec;
      if (!orig || orig.status !== "Recebido" || orig.contaDestino !== form.contaDestino) {
        const difRc = valorRecebidoNum - valorPrevistoNum;
        const linhaPrevR = Math.abs(difRc) > 0.005 ? `\nPrevisto: ${fmtBRL(valorPrevistoNum)} (${difRc > 0 ? "+" : "−"}${fmtBRL(Math.abs(difRc))})` : "";
        const resumo = `${form.descricao}\nValor recebido: ${fmtBRL(valorRecebidoNum)}${linhaPrevR}\nConta: ${form.contaDestino || "—"}\nData do recebimento: ${fmtDate(form.dataRecebimento)}`;
        if (!(await confirmar(`${resumo}\n\nConfirma todos os dados?`, { titulo: "Marcar como Recebida?", okLabel: "Sim, confirmar" }))) return;
      }
    }
    const payload = { ...form, valorPrevisto: valorPrevistoNum, valorRecebido: valorRecebidoNum };
    setSaving(true);
    try {
      if (editingId) { await onUpdate(editingId, payload); } else { await onAdd(payload); }
      setForm(blankReceita(mesFiltro));
      setEditingId(null);
      setShowForm(false);
    } finally {
      setSaving(false);
    }
  };

  return (
    <div>
      <TabHero titulo="Receitas" mesLabel={monthLabel(mesFiltro)} onLabelClick={() => setShowSeletorMesR(true)}
        destaque={totals.pendentes > 0
          ? { rotulo: "A receber", valor: fmtBRL(totals.aReceber), cor: "#FFC53D", sub: `Recebido ${fmtBRL(totals.totalRecebido)} de ${fmtBRL(totals.totalPrevisto)}` }
          : { rotulo: "Recebido no mês", valor: fmtBRL(totals.totalRecebido), cor: "#4FE8BE", sub: `de ${fmtBRL(totals.totalPrevisto)} previsto${totals.diferenca < -0.005 ? ` · ${fmtBRL(-totals.diferenca)} abaixo do previsto` : ""}` }}
        chips={[
          ...(totals.recebidas > 0 ? [{ t: `${totals.recebidas} ${totals.recebidas === 1 ? "RECEBIDA" : "RECEBIDAS"}`, cor: "#4FE8BE" }] : []),
          ...(totals.pendentes > 0 ? [{ t: `${totals.pendentes} ${totals.pendentes === 1 ? "PENDENTE" : "PENDENTES"}`, cor: "#FFC53D" }] : []),
          { t: "RECORRENTES ›", onClick: () => setShowRec(true) }
        ]}
        pct={totals.totalPrevisto > 0 ? (totals.totalRecebido / totals.totalPrevisto) * 100 : 0}
        pctLabel={totals.totalPrevisto > 0 ? `${Math.round((totals.totalRecebido / totals.totalPrevisto) * 100)}% do previsto recebido` : null}
        faixa={(pilulasRec.length > 0 || esperadas.length > 0) ? (
          <div style={{ display: "flex", gap: 4 }} aria-label="Receitas do mês: cada bloco é uma receita, com a data; em tracejado, as esperadas">
            {pilulasRec.slice(0, 6).map(({ r, label, cheio }) => (
              <button key={r.id} type="button" className="tap" onClick={() => openEdit(r)} title={`${cheio} · abrir esta receita`}
                style={{ flex: 1, minWidth: 0, textAlign: "center", padding: "5px 2px 6px", borderRadius: 9, background: "rgba(255,255,255,0.04)", border: "1px solid transparent", cursor: "pointer", fontFamily: "inherit" }}>
                <div style={{ fontSize: 10.5, fontWeight: 700, color: "#E6EBFA", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", padding: "0 3px" }}>{label}</div>
                <div style={{ height: 10, display: "flex", alignItems: "center", justifyContent: "center", marginTop: 3 }}>
                  <span style={{ width: 14, height: 6, borderRadius: 3, background: fonteColorIn(r.contaDestino) }} />
                </div>
                <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 9.5, fontWeight: 600, color: "#8B93B5", marginTop: 2 }}>{r.dataRecebimento ? fmtDate(r.dataRecebimento).slice(0, 5) : "—"}</div>
              </button>
            ))}
            {pilulasRec.length > 6 && <div style={{ flex: "0 0 auto", display: "flex", alignItems: "center", padding: "0 6px", fontSize: 11.5, fontWeight: 700, color: "#8B93B5" }}>+{pilulasRec.length - 6}</div>}
            {esperadas.map(g => (
              <button key={g.titulo} type="button" className="tap" onClick={() => abrirEsperada(g)} title={`${tituloCaso(g.titulo)} · esperada · abrir formulário preenchido`}
                style={{ flex: 1.3, minWidth: 0, textAlign: "center", padding: "5px 2px 6px", borderRadius: 9, background: "rgba(255,197,61,0.07)", border: "1px dashed rgba(255,197,61,0.5)", cursor: "pointer", fontFamily: "inherit" }}>
                <div style={{ fontSize: 10.5, fontWeight: 700, color: "#FFC53D", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", padding: "0 3px" }}>{rotuloReceita(g.titulo)}</div>
                <div style={{ height: 10, display: "flex", alignItems: "center", justifyContent: "center", marginTop: 3 }}>
                  <span style={{ width: 14, height: 6, borderRadius: 3, background: "#FFC53D", opacity: 0.55 }} />
                </div>
                <div className="recEspVal" style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 9.5, fontWeight: 700, color: "#FFC53D", marginTop: 2, whiteSpace: "nowrap" }}>{g.faltam ? `${g.faltam} × ${fmtBRL(g.unidade).replace("R$", "").trim()}` : fmtBRL(g.valor).replace("R$", "").trim()}</div>
              </button>
            ))}
          </div>
        ) : null}
        rodapeExtra={esperadas.some(g => g.faltam) ? (
          <button type="button" className="tap" onClick={() => dispensarBC(mesFiltro)} style={{ border: "1px solid rgba(139,147,181,0.35)", borderRadius: 10, background: "transparent", color: "#A3ABC8", fontFamily: "inherit", fontSize: 11, fontWeight: 800, letterSpacing: 0.6, textTransform: "uppercase", cursor: "pointer", padding: "8px 12px" }}>Dispensar BC</button>
        ) : null}
        acao={{ label: "Nova", onClick: openNew }}
        onPrev={() => setMesFiltro(m => shiftMonth(m, -1))} onNext={() => setMesFiltro(m => shiftMonth(m, 1))} />
      {showSeletorMesR && <SeletorMes mes={mesFiltro} onPick={setMesFiltro} onClose={() => setShowSeletorMesR(false)} />}
      {showRec && <RecorrentesReceitasModal lista={recRec} receitas={receitas} mes={mesFiltro} erro={recErro} onAdd={onAddRec} onUpdate={onUpdateRec} onRemove={onRemoveRec} onClose={() => setShowRec(false)} />}

      {proximo && <ProximoVencLed info={proximo} onOpen={openEdit} entrada />}

      {(porConta.length > 0 || serie.temDados) && (
        <div className={porConta.length > 0 && serie.temDados ? "grid2c" : undefined} style={{ marginBottom: 20 }}>
          {porConta.length > 0 && (
            <div className="in" style={{ background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: 16, display: "flex", flexDirection: "column" }}>
              <TituloCard Icone={IcoAlvo} mb={10}>Por conta de destino</TituloCard>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 18, flexWrap: "wrap", flex: 1 }}>
                <div style={{ width: 170, height: 170, flexShrink: 0, position: "relative" }}>
                  <DonutTotal total={porConta.reduce((t, [, v]) => t + v, 0)} />
                  <ResponsiveContainer width="100%" height="100%">
                    <PieChart>
                      <Pie stroke="none" data={porConta.map(([name, value]) => ({ name, value }))} dataKey="value" nameKey="name" innerRadius={50} outerRadius={80} paddingAngle={porConta.length > 1 ? 2 : 0}>
                        {porConta.map(([f]) => <Cell key={f} fill={fonteColorIn(f)} />)}
                      </Pie>
                      <Tooltip separator=": " formatter={(v) => fmtBRL(v)} contentStyle={{ borderRadius: 10, border: "none", background: C.card, boxShadow: shadowMd, fontSize: 12, color: C.ink }} itemStyle={{ color: C.ink }} labelStyle={{ color: C.muted }} />
                    </PieChart>
                  </ResponsiveContainer>
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: 6, flex: "0 1 auto" }}>
                  {porConta.map(([f, v]) => (
                    <div key={f} style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 12 }}>
                      <span style={{ width: 8, height: 8, borderRadius: 3, background: fonteColorIn(f), flexShrink: 0 }} />
                      <span style={{ color: C.ink, minWidth: 112 }}>{f}</span>
                      <span style={{ fontSize: 10.5, color: C.faint, minWidth: 28, textAlign: "right" }}>{pctDe(v, porConta.map(([, x]) => ({ value: x })))}</span>
                      <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.muted, fontSize: 11.5 }}>{fmtBRL(v)}</span>
                    </div>
                  ))}
                  {meiosRec.length > 0 && <div style={{ fontSize: 10.5, color: C.faint, marginTop: 6 }}>{meiosRec.join(" · ")}</div>}
                </div>
              </div>
            </div>
          )}
          {serie.temDados && <SaidasMesCard serie={serie} mesLabel={monthLabel(mesFiltro)} entrada />}
        </div>
      )}

      {gruposRec.length === 0 ? (
        <EstadoVazio Icone={IcoLista} titulo={`Nenhuma receita em ${monthLabel(mesFiltro)}`} texto="Lance a primeira entrada do mês ou use a lista de receitas recorrentes." acaoLabel="+ Nova receita" onAcao={openNew} />
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 22 }}>
          {gruposRec.map(g => (
            <div key={g.chave}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 10, padding: "0 2px" }}>
                <div style={{ display: "flex", alignItems: "center", gap: 7 }}>
                  <span style={{ width: 7, height: 7, borderRadius: "50%", background: g.accent }} />
                  <span style={{ fontWeight: 700, fontSize: 12.5, color: C.pageInk, textTransform: "uppercase", letterSpacing: 0.5 }}>{g.rotulo}</span>
                  <span style={{ fontSize: 11, fontWeight: 700, color: C.pageMuted, background: C.pageChip, borderRadius: 10, padding: "1px 7px" }}>{g.items.length}</span>
                </div>
                <span style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 12, color: C.pageMuted }}>
                  {fmtBRL(g.items.reduce((s, r) => s + Number(r.valorRecebido ?? r.valorPrevisto ?? 0), 0))}
                </span>
              </div>
              <CardList cols empty="" rows={g.items} onRemove={onRemove} onEdit={openEdit} render={renderLinhaReceita} />
            </div>
          ))}
        </div>
      )}

      {showForm && (
        <Modal
          title={editingId ? "Editar receita" : "Nova receita"}
          onClose={() => { setShowForm(false); setEditingId(null); }}
          footer={
            <button type="submit" form="receita-form" disabled={saving} style={{ ...addBtnStyle, width: "100%", justifyContent: "center", opacity: saving ? 0.7 : 1, cursor: saving ? "default" : "pointer" }}>
              <Check size={16}/> {saving ? "Salvando..." : (editingId ? "Salvar alterações" : "Salvar receita")}
            </button>
          }
        >
          <form id="receita-form" onSubmit={submit} style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, padding: "4px 0 24px" }}>
            <Field label="Descrição / Origem" span={2}><TextInput required value={form.descricao} onChange={e => {
              const v = e.target.value;
              const sug = destinoPadraoReceita(v);
              // New receita only: suggest the usual destination until the person picks one by hand.
              setForm(f => ({ ...f, descricao: v, contaDestino: (!editingId && !destinoManual.current && sug) ? sug : f.contaDestino }));
            }} /></Field>
            <Field label="Data Recebimento"><TextInput type="date" required value={form.dataRecebimento} onChange={e=>setForm({...form,dataRecebimento:e.target.value})} /></Field>
            <Field label="Categoria"><TextInput value={form.categoria} onChange={e=>setForm({...form,categoria:e.target.value})} /></Field>
            <Field label="Valor Previsto (R$)"><TextInput type="text" inputMode="decimal" placeholder="0,00" value={form.valorPrevisto} onChange={e=>setForm({...form,valorPrevisto:e.target.value})} /></Field>
            <Field label="Valor Recebido (R$)"><TextInput type="text" inputMode="decimal" placeholder="0,00" value={form.valorRecebido} onChange={e=>setForm({...form,valorRecebido:e.target.value})} /></Field>
            <Field label="Conta de Destino"><SelectInput options={opcoesFonte(form.contaDestino)} value={form.contaDestino} onChange={e => { destinoManual.current = true; setForm({ ...form, contaDestino: e.target.value }); }} /></Field>
            <Field label="Status"><SelectInput options={STATUS_RECEITA} value={form.status} onChange={e => {
              // Marking a receita as Recebido fills the received value from the previsto when it is empty.
              const st = e.target.value;
              setForm(f => {
                const n = { ...f, status: st };
                if (st === "Recebido" && parseValorBR(f.valorRecebido) === 0 && f.valorPrevisto !== "") n.valorRecebido = f.valorPrevisto;
                return n;
              });
            }} /></Field>
            <Field label="Observações" span={2}><TextArea rows={4} style={{ height: 120 }} value={form.obs} onChange={e=>setForm({...form,obs:e.target.value})} /></Field>
          </form>
        </Modal>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/*  Resumo Anual                                                       */
/* ------------------------------------------------------------------ */

function MonthCard({ nome, pago, saldo, status, pctLiquidado, temDados, atual, foraContagem, fixosFaltam = 0, onClick }) {
  const quitado = status === "Em dia";
  return (
    <div className="tap" onClick={temDados ? onClick : undefined} style={{
      background: C.card, boxShadow: atual ? `0 0 0 1.5px ${C.emerald}, ${shadowSm}` : shadowSm, borderRadius: 16, padding: 16,
      opacity: !temDados ? 0.55 : foraContagem ? 0.5 : 1, cursor: temDados ? "pointer" : "default"
    }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: 6, marginBottom: 8 }}>
        <span style={{ display: "flex", alignItems: "center", gap: 6, minWidth: 0 }}>
          <span style={{ fontWeight: 700, fontSize: 14, color: C.ink }}>{nome}</span>
        </span>
        {temDados && (quitado
          ? (fixosFaltam > 0 ? <AlertCircle size={16} color={C.amber} style={{ flexShrink: 0 }} /> : <Check size={16} color={C.emerald} strokeWidth={2} style={{ flexShrink: 0 }} />)
          : status === "Pendências" ? <AlertCircle size={16} color={C.amber} style={{ flexShrink: 0 }} /> : null)}
      </div>
      {temDados ? (
        <>
          <ProgressBar pct={quitado ? 100 : pctLiquidado} height={6} />
          <div style={{ fontSize: 10.5, color: C.faint, marginTop: 5, whiteSpace: "nowrap" }}>{fmtBRL(pago)} pago</div>
          <div style={{ fontSize: 10.5, fontWeight: 700, marginTop: 3, whiteSpace: "nowrap", color: quitado ? (fixosFaltam > 0 ? C.amber : C.emerald) : C.faint }}>
            {quitado ? (fixosFaltam > 0 ? `${fixosFaltam} ${fixosFaltam === 1 ? "fixo" : "fixos"} a lançar` : "quitado") : `${pctLiquidado.toFixed(0)}% previsto quitado`}
          </div>
          <div style={{ marginTop: 9 }}>
            <div style={{ fontSize: 10.5, color: C.muted, fontWeight: 600 }}>Saldo</div>
            <div style={{
              fontFamily: "'IBM Plex Mono', monospace", fontWeight: 700, fontSize: 13.5, whiteSpace: "nowrap",
              color: foraContagem ? C.muted : saldoCor(saldo)
            }}>{fmtBRL(saldo)}</div>
          </div>
          {atual
            ? <div style={{ fontSize: 10, fontWeight: 700, color: C.emerald, marginTop: 6 }}>mês atual</div>
            : foraContagem && <div style={{ fontSize: 10, color: C.faint, marginTop: 6 }}>fora da contagem</div>}
        </>
      ) : (
        <div style={{ fontSize: 11.5, color: C.faint, padding: "8px 0" }}>Sem lançamentos</div>
      )}
    </div>
  );
}

function ResumoTab({ custos, receitas, fixos, inicioContagem, onChangeInicio }) {
  const anos = useMemo(() => {
    const s = new Set([...custos, ...receitas].map(x => x.ano).filter(Boolean));
    s.add(new Date().getFullYear());
    return Array.from(s).sort();
  }, [custos, receitas]);
  const [ano, setAno] = useState(new Date().getFullYear());
  const [mesDetalhe, setMesDetalhe] = useState(null);
  const [fechMes, setFechMes] = useState(null);

  const rows = useMemo(() => {
    return MESES.map((nome, idx) => {
      const mesKey = `${ano}-${String(idx+1).padStart(2,"0")}`;
      const cs = custos.filter(c => c.mes === mesKey);
      const rs = receitas.filter(r => r.mes === mesKey);
      const totalPrevistoCusto = cs.reduce((s,c)=>s+Number(c.valorPrevisto||0),0);
      const totalPagoCusto = cs.reduce((s,c)=>s+Number(c.valorPago||0),0);
      const totalRecebido = rs.reduce((s,r)=>s+Number(r.valorRecebido||0),0);
      const hasPendencia = cs.some(c => c.status !== "Pago");
      // Share of the planned amount already settled: custos marked Pago count
      // in full (their previsto), so a month with everything paid reads 100%
      // even when a few centavos differ between previsto and pago.
      const previstoQuitado = cs.filter(c => c.status === "Pago").reduce((t, c) => t + Number(c.valorPrevisto || 0), 0);
      return {
        mes: nome, mesKey, mesAbr: MESES_ABR[idx], totalPrevistoCusto, totalPagoCusto,
        previstoQuitado, temPendencia: hasPendencia,
        pctLiquidado: totalPrevistoCusto > 0 ? Math.min(100, (previstoQuitado / totalPrevistoCusto) * 100) : 0,
        totalRecebido, saldo: totalRecebido - totalPagoCusto,
        status: cs.length > 0 ? (hasPendencia ? "Pendências" : "Em dia") : "—",
        temDados: cs.length > 0 || rs.length > 0
      };
    });
  }, [custos, receitas, ano]);

  // Fechamentos: abre no último mês já fechado do ano exibido (ou, sem nenhum, na prévia do mês corrente).
  const fechRef = [...rows].reverse().find(r => r.temDados && r.mesKey < currentMonth()) || rows.find(r => r.temDados && r.mesKey === currentMonth()) || null;
  // Months before the "contar a partir de" month stay visible but don't count
  // toward the year's totals.
  const inicioIdx = inicioIdxDoAno(inicioContagem, ano);
  const anual = rows.reduce((acc, r, i) => i < inicioIdx ? acc : ({
    previsto: acc.previsto + r.totalPrevistoCusto, pago: acc.pago + r.totalPagoCusto, recebido: acc.recebido + r.totalRecebido,
    quitado: acc.quitado + r.previstoQuitado, pendencia: acc.pendencia || r.temPendencia,
  }), { previsto: 0, pago: 0, recebido: 0, quitado: 0, pendencia: false });
  // Topo do Anual: com tudo quitado diz isso e a diferença para o previsto; com pendência, quanto do previsto já foi quitado (mesma conta dos cartões dos meses).
  const difPrevisto = anual.previsto - anual.pago;
  const pctQuitado = anual.previsto > 0 ? Math.min(100, (anual.quitado / anual.previsto) * 100) : null;
  const rotuloQuitado = anual.previsto <= 0 ? null : !anual.pendencia
    ? (Math.abs(difPrevisto) > 0.005 ? `tudo quitado · ${fmtBRL(Math.abs(difPrevisto))} ${difPrevisto > 0 ? "abaixo" : "acima"} do previsto` : "tudo quitado")
    : `${Math.round(pctQuitado)}% do previsto quitado`;

  // The chart scale follows only the months that count; older months (outside
  // "contar a partir de") are clipped to the scale and drawn faded, so they
  // can't flatten the months that matter. The tooltip still shows the real value.
  const saldosContados = rows.filter((_, i) => i >= inicioIdx && rows[i].temDados).map(r => r.saldo);
  const topoC = Math.max(1, ...saldosContados, 0);
  const baseC = Math.min(0, ...saldosContados);
  const domMax = topoC * 1.35;
  const domMin = Math.min(baseC * 1.5, -topoC * 0.3);
  const chartData = rows.map((r, i) => ({
    mes: r.mesAbr, Saldo: r.saldo, contado: i >= inicioIdx, temDados: r.temDados,
    Plot: Math.max(domMin, Math.min(domMax, r.saldo))
  }));
  const temCortada = chartData.some(d => !d.contado && d.temDados && d.Plot !== d.Saldo);
  const vazios = rows.filter(r => !r.temDados && r.mesKey !== currentMonth());

  return (
    <div>
      <TabHero titulo="Resumo anual" mesLabel={String(ano)}
        destaque={{ rotulo: inicioIdx > 0 ? `Saldo desde ${MESES_ABR[inicioIdx]}` : "Saldo do ano", valor: fmtBRL(anual.recebido - anual.pago), cor: anual.recebido - anual.pago < 0 ? "#FF8A76" : "#4FE8BE", sub: null }}
        chips={[{ t: `Recebido ${fmtBRL(anual.recebido)}`, cor: "#4FE8BE" }, { t: `Pago ${fmtBRL(anual.pago)}` }, { t: `Previsto ${fmtBRL(anual.previsto)}` }]}
        pct={fase(3) ? pctQuitado : (anual.previsto > 0 ? (anual.pago / anual.previsto) * 100 : null)}
        pctLabel={fase(2) ? rotuloQuitado : (anual.previsto > 0 ? `${Math.round((anual.pago / anual.previsto) * 100)}% do previsto pago` : null)}
        faixa={(
          <div style={{ display: "flex", gap: 4 }} aria-label="Saldo de cada mês: verde positivo, coral negativo, barra cinza com dados fora da contagem, ponto pequeno sem dados">
            {rows.map((r, i) => {
              const contado = i >= inicioIdx && r.temDados;
              const semDados = !r.temDados;
              const cor = semDados ? "rgba(255,255,255,0.35)" : !contado ? "rgba(255,255,255,0.45)" : saldoCor(r.saldo) === C.coral ? "#FF8A76" : saldoCor(r.saldo) === C.emerald ? "#4FE8BE" : "#B8C2E8";
              const atual = r.mesKey === currentMonth();
              return (
                <div key={r.mesKey || i} style={{ flex: 1, minWidth: 0, textAlign: "center", padding: "5px 0 6px", borderRadius: 9, background: atual ? "rgba(0,224,168,0.14)" : "rgba(255,255,255,0.04)", border: atual ? "1px solid rgba(0,224,168,0.5)" : "1px solid transparent" }}>
                  <div style={{ fontSize: 9.5, fontWeight: 700, color: atual ? "#4FE8BE" : "#8B93B5", letterSpacing: 0.3 }}>{r.mesAbr}</div>
                  <div style={{ height: 10, display: "flex", alignItems: "center", justifyContent: "center", marginTop: 3 }}>
                    <span style={{ width: contado ? 14 : semDados ? 4 : 10, height: contado ? 6 : semDados ? 4 : 5, borderRadius: semDados ? 2 : 3, background: cor, opacity: contado ? 1 : semDados ? 0.5 : 0.85 }} />
                  </div>
                </div>
              );
            })}
          </div>
        )}
        onPrev={() => setAno(a => a - 1)} onNext={() => setAno(a => a + 1)}
        prevOff={!anos.includes(ano - 1)} nextOff={!anos.includes(ano + 1)}
        rodapeExtra={fechRef && fase(3) ? (
          <button type="button" className="tap" onClick={() => setFechMes(fechRef.mesKey)} style={{ border: "none", background: "transparent", color: "#4FE8BE", fontFamily: "inherit", fontSize: 11, fontWeight: 800, letterSpacing: 0.6, textTransform: "uppercase", cursor: "pointer", padding: "6px 0" }}>Fechamentos ›</button>
        ) : null} />

      {/* Só no ano em que a contagem começa: em outro ano, mexer aqui apagaria esse início. */}
      {ano === Number(String(inicioContagem || INICIO_PADRAO).slice(0, 4)) && (
        <div style={{ display: "flex", alignItems: "center", gap: 10, flexWrap: "wrap", marginBottom: 14 }}>
          <span style={{ fontSize: 12.5, color: C.muted, fontWeight: 600 }}>Contar a partir de</span>
          <SelectInput options={MESES} value={MESES[inicioIdx]}
            onChange={e => { const idx = MESES.indexOf(e.target.value); onChangeInicio && onChangeInicio(`${ano}-${String(Math.max(0, idx) + 1).padStart(2, "0")}`); }}
            style={{ maxWidth: 150 }} />
          {inicioIdx > 0 && (
            <span style={{ fontSize: 11.5, color: C.pageFaint }}>Meses anteriores aparecem esmaecidos e ficam fora dos totais{temCortada ? "; o ≈ marca barras cortadas na escala" : ""}.</span>
          )}
        </div>
      )}

      <div style={{ background: C.card, boxShadow: shadowSm, borderRadius: 16, padding: 16, marginBottom: 16 }}>
        <TituloCard Icone={IcoBarras} direita={String(ano)} mb={10}>Saldo mês a mês</TituloCard>
        <div style={{ width: "100%", height: 180 }}>
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={chartData} margin={{ top: 14, bottom: 4 }}>
              <XAxis dataKey="mes" tick={{ fontSize: 11, fill: C.faint }} axisLine={{ stroke: C.border }} tickLine={false} />
              <YAxis hide domain={[domMin, domMax]} />
              <ReferenceLine y={0} stroke={C.border} />
              <Tooltip separator=": " formatter={(v, n, item) => [fmtBRL(item.payload.Saldo), "Saldo"]} contentStyle={{ borderRadius: 10, border: "none", background: C.card, boxShadow: shadowMd, fontSize: 12.5, color: C.ink }} itemStyle={{ color: C.ink }} labelStyle={{ color: C.muted }} />
              <Bar dataKey="Plot" radius={[4, 4, 4, 4]}>
                {chartData.map((d, i) => <Cell key={i} fill={saldoCor(d.Saldo)} fillOpacity={d.contado ? 1 : 0.3} />)}
                <LabelList dataKey="Plot" content={(pr) => {
                  const d = chartData[pr.index];
                  if (!d || !d.temDados) return null;
                  const topo = Math.min(pr.y, pr.y + pr.height), fundo = Math.max(pr.y, pr.y + pr.height);
                  const neg = d.Saldo < 0;
                  // Mês fora da contagem com barra cortada na escala: só uma marca "≈" dentro da barra (o valor real está no cartão e no tooltip).
                  if (!d.contado) return d.Plot !== d.Saldo ? <text x={pr.x + pr.width / 2} y={neg ? fundo - 6 : topo + 14} textAnchor="middle" fontSize={13} fontWeight={700} fill={C.muted}>≈</text> : null;
                  const v = Math.round(Math.abs(d.Saldo));
                  const txt = `${neg ? "−" : "+"}${v.toLocaleString("pt-BR")}`;
                  return <text x={pr.x + pr.width / 2} y={neg ? fundo + 12 : topo - 5} textAnchor="middle" fontSize={10.5} fontWeight={700} fill={saldoCor(d.Saldo)}>{txt}</text>;
                }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>

      <div className="gridMeses">
        {rows.map((r, i) => r.temDados || r.mesKey === currentMonth() ? (
          <MonthCard key={r.mes} nome={r.mes} pago={r.totalPagoCusto} saldo={r.saldo} status={r.status}
            pctLiquidado={r.pctLiquidado} temDados={r.temDados} atual={r.mesKey === currentMonth()}
            foraContagem={i < inicioIdx} fixosFaltam={r.mesKey === currentMonth() ? fixosPendentes(fixos || [], custos, r.mesKey).faltam.length : 0} onClick={() => setMesDetalhe(r)} />
        ) : null)}
      </div>
      {vazios.length > 0 && (
        <div style={{ marginTop: 14, marginBottom: 20, fontSize: 12, color: C.pageFaint }}>
          Sem lançamentos: {vazios.map(r => r.mes).join(" · ")}
        </div>
      )}

      {mesDetalhe && (
        <MonthDetailModal
          resumo={mesDetalhe}
          custos={custos.filter(c => c.mes === mesDetalhe.mesKey)}
          receitas={receitas.filter(r => r.mes === mesDetalhe.mesKey)}
          onVerFechamento={fase(3) ? () => { setFechMes(mesDetalhe.mesKey); setMesDetalhe(null); } : null}
          onClose={() => setMesDetalhe(null)}
        />
      )}
      {fechMes && <FechamentoMesModal key={fechMes} custos={custos} receitas={receitas} mes={fechMes} hidden={false} onClose={() => setFechMes(null)} />}
    </div>
  );
}

function MonthDetailModal({ resumo, custos, receitas, onClose, onVerFechamento = null }) {
  const porFonte = useMemo(() => {
    const map = {};
    custos.forEach(c => {
      const v = Number(c.valorPago ?? c.valorPrevisto ?? 0);
      const k = contaDaFonte(c.fonte);
      map[k] = (map[k] || 0) + v;
    });
    return Object.entries(map).map(([name, value]) => ({ name, value })).sort((a, b) => b.value - a.value);
  }, [custos]);

  const itens = useMemo(() => {
    const cs = custos.map(c => ({ id: c.id, tipo: "custo", desc: c.descricao, data: c.dataPagamento || c.vencimento, valor: Number(c.valorPago ?? c.valorPrevisto ?? 0), status: c.status }));
    const rs = receitas.map(r => ({ id: r.id, tipo: "receita", desc: r.descricao, data: r.dataRecebimento, valor: Number(r.valorRecebido ?? r.valorPrevisto ?? 0), status: r.status }));
    return [...cs, ...rs].sort((a, b) => (b.data || "").localeCompare(a.data || ""));
  }, [custos, receitas]);

  return (
    <Modal title={resumo.mes} onClose={onClose}>
      <StatRow stats={[
        { icon: <Wallet size={12}/>, label: "Previsto", value: fmtBRL(resumo.totalPrevistoCusto) },
        { icon: <Check size={12}/>, label: "Pago", value: fmtBRL(resumo.totalPagoCusto) },
        { icon: <PiggyBank size={12}/>, label: "Recebido", value: fmtBRL(resumo.totalRecebido) },
        { icon: resumo.saldo<0?<TrendingDown size={12}/>:<TrendingUp size={12}/>, label: "Saldo", value: fmtBRL(resumo.saldo), tone: resumo.saldo<0?"red":"green" },
      ]} />
      {onVerFechamento && resumo.temDados && resumo.mesKey <= currentMonth() && (
        <div style={{ display: "flex", justifyContent: "flex-end", margin: "-4px 0 18px" }}>
          <button type="button" className="tap" onClick={onVerFechamento} style={{ border: "none", background: "transparent", color: C.emerald, fontSize: 11, fontWeight: 800, letterSpacing: 0.6, textTransform: "uppercase", cursor: "pointer", padding: "6px 0" }}>{resumo.mesKey < currentMonth() ? "Fechamento do mês" : "Prévia do mês"} ›</button>
        </div>
      )}

      {porFonte.length > 0 && (
        <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap", marginBottom: 20 }}>
          <div style={{ width: 110, height: 110, flexShrink: 0 }}>
            <ResponsiveContainer width="100%" height="100%">
              <PieChart>
                <Pie stroke="none" data={porFonte} dataKey="value" nameKey="name" innerRadius={30} outerRadius={52} paddingAngle={porFonte.length > 1 ? 2 : 0}>
                  {porFonte.map((f) => <Cell key={f.name} fill={fonteColor(f.name)} />)}
                </Pie>
                <Tooltip separator=": " formatter={(v) => fmtBRL(v)} contentStyle={{ borderRadius: 10, border: "none", background: C.card, boxShadow: shadowMd, fontSize: 12, color: C.ink }} itemStyle={{ color: C.ink }} labelStyle={{ color: C.muted }} />
              </PieChart>
            </ResponsiveContainer>
          </div>
          <div style={{ display: "flex", flexDirection: "column", gap: 5, flex: 1, minWidth: 120 }}>
            {porFonte.map((f, i) => (
              <div key={f.name} style={{ display: "flex", alignItems: "center", gap: 7, fontSize: 12 }}>
                <span style={{ width: 8, height: 8, borderRadius: 3, background: fonteColor(f.name), flexShrink: 0 }} />
                <span style={{ color: C.ink, flex: 1, whiteSpace: "nowrap" }}>{f.name}</span>
                <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.muted, fontSize: 11.5 }}>{fmtBRL(f.value)}</span>
              </div>
            ))}
          </div>
        </div>
      )}

      <TituloCard Icone={IcoLista} mb={10}>Lançamentos do mês</TituloCard>
      {itens.length === 0 ? (
        <div style={{ color: C.muted, fontSize: 13, textAlign: "center", padding: "16px 0" }}>Nada lançado neste mês.</div>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 7 }}>
          {itens.map(it => (
            <div key={`${it.tipo}-${it.id}`} style={{
              display: "flex", alignItems: "center", gap: 10, background: C.page, borderRadius: 10, padding: "9px 11px"
            }}>
              {it.tipo === "custo" ? <Wallet size={14} color={C.faint} /> : <PiggyBank size={14} color={C.faint} />}
              <div style={{ flex: 1, minWidth: 0 }}>
                <div style={{ fontSize: 13, fontWeight: 600, color: C.ink }}>{it.desc}</div>
                <div style={{ fontSize: 10.5, color: C.muted }}>{fmtDate(it.data)}</div>
              </div>
              <div style={{
                fontFamily: "'IBM Plex Mono', monospace", fontSize: 13, fontWeight: 700,
                color: it.tipo === "custo" ? C.ink : C.emerald
              }}>
                {it.tipo === "custo" ? "\u2212" : "+"}{fmtBRL(it.valor)}
              </div>
            </div>
          ))}
        </div>
      )}
    </Modal>
  );
}

/* ------------------------------------------------------------------ */
/*  Demandas                                                            */
/* ------------------------------------------------------------------ */

function DemandasTab({ demandas, onAdd, onRemove, onUpdate, onStatusChange, jumpTarget, onConsumeJump }) {
  const [showForm, setShowForm] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [saving, setSaving] = useState(false);

  const resumo = useMemo(() => ({
    pendente: demandas.filter(d=>d.status==="Pendente").length,
    andamento: demandas.filter(d=>d.status==="Em Andamento").length,
    concluida: demandas.filter(d=>d.status==="Concluída").length,
  }), [demandas]);

  function blank() { return { nome: "", contato: "", detalhes: "", prazo: "", prioridade: "Alta", status: "Pendente", obs: "" }; }
  const [form, setForm] = useState(blank());

  const openNew = () => { setEditingId(null); setForm(blank()); setShowForm(true); };
  const openEdit = (d) => {
    setEditingId(d.id);
    setForm({
      nome: d.nome, contato: d.contato || "", detalhes: d.detalhes || "",
      prazo: d.prazo || "", prioridade: d.prioridade, status: d.status, obs: d.obs || "", concluidaEm: d.concluidaEm || ""
    });
    setShowForm(true);
  };

  useEffect(() => {
    if (!jumpTarget) return;
    const item = demandas.find(d => d.id === jumpTarget.id);
    if (item) openEdit(item);
    if (jumpTarget.novo) openNew();
    if (jumpTarget.adiarParadas) abrirAdiar(true);
    onConsumeJump();
  }, [jumpTarget]);

  const submit = async (e) => {
    e.preventDefault();
    if (saving) return;
    if (!form.nome) return;
    if (form.prazo && !(await confirmDateSanity(form.prazo, "prazo"))) return;
    setSaving(true);
    try {
      if (editingId) {
        const antes = demandas.find(d => d.id === editingId);
        const extra = {};
        if (antes && antes.status !== "Concluída" && form.status === "Concluída") extra.concluidaEm = form.concluidaEm || todayISO();
        else if (antes && antes.status === "Concluída" && form.status !== "Concluída") extra.concluidaEm = "";
        await onUpdate(editingId, { ...form, ...extra });
      } else {
        await onAdd({ ...form, criadoEm: todayISO(), ...(form.status === "Concluída" ? { concluidaEm: form.concluidaEm || todayISO() } : { concluidaEm: "" }) });
      }
      setForm(blank());
      setEditingId(null);
      setShowForm(false);
    } finally {
      setSaving(false);
    }
  };

  const [paradasAberto, setParadasAberto] = useState(false);
  const [concluidasTodas, setConcluidasTodas] = useState(false);
  const PRIORIDADE_COLOR = { "Alta": C.coral, "Média": C.amber, "Baixa": C.emeraldDeep };
  const porPrioridade = useMemo(() => {
    const map = { "Alta": 0, "Média": 0, "Baixa": 0 };
    demandas.filter(d => d.status !== "Concluída").forEach(d => { map[d.prioridade] = (map[d.prioridade] || 0) + 1; });
    return Object.entries(map).filter(([,v]) => v > 0);
  }, [demandas]);
  const totalDemandas = demandas.length;
  const listaAtrasadas = useMemo(() => demandas.filter(d => d.status !== "Concluída" && (diasAteVenc(d.prazo) ?? 0) < 0).sort((a, b) => String(a.prazo).localeCompare(String(b.prazo))), [demandas]);
  const atrasadasDem = listaAtrasadas.length;
  const paradasDem = listaAtrasadas.filter(d => (diasAteVenc(d.prazo) ?? 0) <= -PARADA_DIAS).length;
  const recentesDem = atrasadasDem - paradasDem;
  const paradasEmAnd = listaAtrasadas.filter(d => d.status === "Em Andamento" && (diasAteVenc(d.prazo) ?? 0) <= -PARADA_DIAS).length;
  const maisUrgenteDem = useMemo(() => {
    const abertas = demandas.filter(d => d.status !== "Concluída" && d.prazo).sort((a, b) => String(a.prazo).localeCompare(String(b.prazo)));
    // Tarefas paradas há 30+ dias não são "a mais urgente": prefere a atrasada mais antiga que ainda é recente, ou a próxima a vencer.
    return abertas.find(d => (diasAteVenc(d.prazo) ?? 0) > -PARADA_DIAS) || abertas[0] || null;
  }, [demandas]);
  const reguaDias = useMemo(() => {
    const hoje = new Date(); hoje.setHours(0, 0, 0, 0);
    const cont = {};
    demandas.filter(d => d.status !== "Concluída" && d.prazo).forEach(d => { cont[d.prazo] = (cont[d.prazo] || 0) + 1; });
    // Atrasadas recentes (as de 30+ dias ficam recolhidas) aparecem como ponto coral no "hoje".
    const atrRec = demandas.filter(d => d.status !== "Concluída" && d.prazo && d.prazo < todayISO() && (diasAteVenc(d.prazo) ?? 0) > -PARADA_DIAS).length;
    return Array.from({ length: 14 }, (_, i) => {
      const dt = new Date(hoje); dt.setDate(hoje.getDate() + i);
      const iso = localISO(dt);
      return { iso, dow: "DSTQQSS"[dt.getDay()], dia: dt.getDate(), n: cont[iso] || 0, atr: i === 0 ? atrRec : 0, hoje: i === 0 };
    });
  }, [demandas]);
  const [showAdiar, setShowAdiar] = useState(false);
  const [novoPrazo, setNovoPrazo] = useState("");
  const [adiarSel, setAdiarSel] = useState([]);
  const [adiando, setAdiando] = useState(false);
  const abrirAdiar = (soParadas = false) => { setNovoPrazo(localISO(new Date(Date.now() + 7 * 86400000))); setAdiarSel(listaAtrasadas.filter(d => !soParadas || (diasAteVenc(d.prazo) ?? 0) <= -PARADA_DIAS).map(d => d.id)); setShowAdiar(true); };
  const adiarSelecionadas = async () => {
    if (adiando || !novoPrazo || adiarSel.length === 0) return;
    if (novoPrazo < todayISO()) { alert("Escolha uma data de hoje em diante."); return; }
    if (!(await confirmar(`Mudar o prazo de ${adiarSel.length} ${adiarSel.length === 1 ? "demanda" : "demandas"} para ${fmtDate(novoPrazo)}?`, { titulo: "Adiar atrasadas", okLabel: "Adiar" }))) return;
    setAdiando(true);
    try { for (const id of adiarSel) await onUpdate(id, { prazo: novoPrazo }); setShowAdiar(false); } finally { setAdiando(false); }
  };
  const pctConcluido = totalDemandas > 0 ? (resumo.concluida / totalDemandas) * 100 : 0;
  const COLUMNS = [
    { status: "Pendente", label: "Pendente", count: resumo.pendente, next: "Em Andamento" },
    { status: "Em Andamento", label: "Em Andamento", count: resumo.andamento, next: "Concluída" },
    { status: "Concluída", label: "Concluída", count: resumo.concluida, next: null },
  ];

  return (
    <div>
      <TabHero titulo="Tarefas"
        destaque={{ rotulo: "Em aberto", valor: `${resumo.pendente + resumo.andamento} ${(resumo.pendente + resumo.andamento) === 1 ? "tarefa" : "tarefas"}`, cor: (resumo.pendente + resumo.andamento) > 0 ? "#F3F5FA" : "#4FE8BE", sub: <>{resumo.pendente} pendentes · {resumo.andamento} em andamento<span className="hdFull"> · </span><br className="hdCurto" />{resumo.concluida} concluídas</> }}
        chips={[
          ...(recentesDem > 0 ? [{ t: `${recentesDem} ${recentesDem === 1 ? "atrasada" : "atrasadas"} · adiar ›`, cor: "#FF8A76", onClick: () => abrirAdiar(false) }] : []),
          ...(paradasDem > 0 ? [{ t: <>{paradasDem} {paradasDem === 1 ? "atrasada" : "atrasadas"} 30+<span className="hdFull"> dias</span>{paradasEmAnd > 0 ? ` · ${paradasEmAnd} em curso` : ""} ›</>, title: `Atrasadas há 30+ dias${paradasEmAnd > 0 ? ` (${paradasEmAnd} em andamento)` : ""}`, cor: "#B8C2E8", onClick: () => abrirAdiar(true) }] : []),
          ...(porPrioridade.length > 1 ? porPrioridade.map(([p, n]) => ({ t: `${p} ${n}`, cor: p === "Alta" ? "#FF8A76" : p === "Média" ? "#FFC53D" : "#4FE8BE" })) : [])
        ]}
        pct={totalDemandas > 0 ? pctConcluido : null}
        pctLabel={totalDemandas > 0 ? `${pctConcluido.toFixed(0)}% concluído` : null}
        faixa={<ReguaDias dias={reguaDias} />}
        rodapeTexto={maisUrgenteDem ? `Mais urgente: ${tituloBonito(maisUrgenteDem.nome)} · ${String(maisUrgenteDem.prazo).slice(0, 4) === String(new Date().getFullYear()) ? fmtDate(maisUrgenteDem.prazo).slice(0, 5) : fmtDate(maisUrgenteDem.prazo)}` : "Nenhum prazo em aberto"}
        rodapeCor={maisUrgenteDem && (diasAteVenc(maisUrgenteDem.prazo) ?? 0) < 0 ? "#FF8A76" : "#B8C2E8"}
        acao={{ label: "Nova", onClick: openNew }} />

      <div className="kanban" style={{ display: "grid", gridTemplateColumns: "1fr", gap: 16, "--kcols": COLUMNS.map(c => c.count > 0 ? "2fr" : "1fr").join(" ") }}>
        {COLUMNS.map(col => {
          const items = demandas.filter(d => d.status === col.status).sort((a, b) => {
            // Open columns: earliest prazo first (overdue on top), no prazo last. Done: latest prazo first.
            const pa = a.prazo || "", pb = b.prazo || "";
            if (col.status === "Concluída") return (b.concluidaEm || pb).localeCompare(a.concluidaEm || pa);
            if (!pa && !pb) return 0;
            if (!pa) return 1;
            if (!pb) return -1;
            if (pa !== pb) return pa.localeCompare(pb);
            const ord = { "Alta": 0, "Média": 1, "Baixa": 2 };
            return (ord[a.prioridade] ?? 1) - (ord[b.prioridade] ?? 1) || (a.nome || "").localeCompare(b.nome || "");
          });
          // Pendente: as paradas há 30+ dias ficam recolhidas no fim da coluna (como na Central de avisos).
          const ehParadaD = (d) => col.status === "Pendente" && d.prazo && (diasAteVenc(d.prazo) ?? 0) <= -PARADA_DIAS;
          const paradasCol = items.filter(ehParadaD);
          const ativasCol = items.filter(d => !ehParadaD(d));
          const baseVis = paradasCol.length > 0 && !paradasAberto ? ativasCol : [...ativasCol, ...paradasCol];
          const limitaConcl = col.status === "Concluída" && !concluidasTodas && baseVis.length > 5;
          const itensVis = limitaConcl ? baseVis.slice(0, 5) : baseVis;
          return (
            <div key={col.status}>
              <div style={{ position: "sticky", top: 0, zIndex: 6, background: C.page, display: "flex", alignItems: "center", gap: 8, marginBottom: 6, padding: "8px 2px" }}>
                <span style={{ fontWeight: 700, fontSize: 13.5, color: C.pageInk, textTransform: "uppercase", letterSpacing: 0.4 }}>{col.label}</span>
                <span style={{
                  fontSize: 11, fontWeight: 700, color: C.pageMuted, background: C.pageChip,
                  borderRadius: 10, padding: "1px 8px"
                }}>{col.count}</span>
              </div>
              {itensVis.length === 0 && paradasCol.length === 0 ? (
                <div style={{ border: `1px dashed ${C.border}`, borderRadius: 14, padding: "12px 14px", textAlign: "center", color: C.faint, fontSize: 12.5 }}>
                  Nada aqui.
                </div>
              ) : (
                <div style={{ display: "flex", flexDirection: "column", gap: 8 }}>
                  {itensVis.map(d => (
                    <div key={d.id} className="tap in" onClick={() => openEdit(d)} style={{
                      background: C.card, boxShadow: shadowSm, borderRadius: 14, padding: "13px 14px",
                      position: "relative", cursor: "pointer"
                    }}>
                      <div style={{ position: "absolute", left: 0, top: 10, bottom: 10, width: 3, borderRadius: 3, background: d.status === "Concluída" ? C.emeraldDeep : (d.prazo && d.prazo < todayISO() ? C.coral : (d.status === "Em Andamento" ? C.lavender : C.amber)) }} />
                      <div style={{ display: "flex", alignItems: "flex-start", gap: 8 }}>
                        <div style={{ fontWeight: 700, color: C.ink, fontSize: 14.5, marginBottom: 3, flex: 1, minWidth: 0 }}>{tituloBonito(d.nome)}</div>
                        <button onClick={async (e) => { e.stopPropagation(); if (await confirmar("Remover esta demanda?", { perigo: true, okLabel: "Remover" })) onRemove(d.id); }} title="Remover" style={{
                          border: "none", background: "transparent", color: C.faint, cursor: "pointer",
                          padding: 2, display: "flex", alignItems: "center", flexShrink: 0, marginRight: 0
                        }}>
                          <Trash2 size={16} />
                        </button>
                      </div>
                      <div style={{ fontSize: 11.5, color: C.muted, marginBottom: 3 }}>
                        Prazo {fmtDate(d.prazo)}{porPrioridade.length > 1 ? ` · ${d.prioridade}` : ""}{d.contato ? <> · {renderTel(d.contato)}</> : null}{d.detalhes ? <> · {renderTel(d.detalhes)}</> : null}
                      </div>
                      {d.status !== "Concluída" && (diasAteVenc(d.prazo) ?? 0) < 0 && (
                        <div style={{ fontSize: 11, fontWeight: 700, color: C.coral, marginBottom: 3 }}>{fmtAtraso(-diasAteVenc(d.prazo))}</div>
                      )}
                      {(d.criadoEm || (d.status === "Concluída" && d.concluidaEm)) && (
                        <div style={{ fontSize: 10.5, color: C.faint, marginBottom: col.next ? 10 : 0 }}>
                          {d.status === "Concluída" && d.concluidaEm && <div style={{ color: C.emerald, fontWeight: 700, fontSize: 11, marginBottom: 2 }}>Concluída em {fmtDate(d.concluidaEm)}</div>}
                          {d.criadoEm && <div>Criada em {fmtDate(d.criadoEm)}</div>}
                        </div>
                      )}
                      {col.next && <div style={{ display: "flex", gap: 6, alignItems: "center", flexWrap: "wrap" }}>
                        {col.next && (
                          <button onClick={(e) => { e.stopPropagation(); onStatusChange(d.id, col.next); }} style={{
                            display: "flex", alignItems: "center", gap: 5, border: "none", background: C.border,
                            color: C.ink, borderRadius: 9, padding: "6px 8px", fontSize: 11.5, fontWeight: 700, cursor: "pointer"
                          }}>
                            {col.next} <ArrowRight size={12} />
                          </button>
                        )}
                        {(diasAteVenc(d.prazo) ?? 0) < 0 && (
                          <button onClick={async (e) => {
                            e.stopPropagation();
                            const novo = localISO(new Date(Date.now() + 7 * 86400000));
                            if (await confirmar(`Adiar o prazo de "${d.nome}" para ${fmtDate(novo)}?`, { okLabel: "Adiar" })) onUpdate(d.id, { prazo: novo });
                          }} title="Adiar prazo em 7 dias" style={{
                            display: "flex", alignItems: "center", gap: 5, border: `1px solid ${C.border}`, background: "transparent",
                            color: C.muted, borderRadius: 9, padding: "5px 8px", fontSize: 11.5, fontWeight: 700, cursor: "pointer"
                          }}>
                            <Clock size={12} /> +7 dias
                          </button>
                        )}
                      </div>}
                    </div>
                  ))}
                  {col.status === "Concluída" && baseVis.length > 5 && (
                    <button type="button" className="tap" onClick={() => setConcluidasTodas(a => !a)} aria-expanded={concluidasTodas}
                      style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 8, border: `1px dashed ${C.border}`, background: "transparent", color: C.muted, borderRadius: 14, padding: "11px 14px", fontSize: 12.5, fontWeight: 700, cursor: "pointer", fontFamily: "inherit" }}>
                      {concluidasTodas ? "Mostrar menos" : `Ver mais (${baseVis.length - 5})`}
                      <ChevronDown size={16} style={{ transform: concluidasTodas ? "rotate(180deg)" : "none", transition: "transform .2s ease" }} />
                    </button>
                  )}
                  {paradasCol.length > 0 && (
                    <button type="button" className="tap" onClick={() => setParadasAberto(a => !a)} aria-expanded={paradasAberto}
                      style={{ display: "flex", alignItems: "center", gap: 8, border: `1px dashed ${C.border}`, background: "transparent", color: C.muted, borderRadius: 14, padding: "11px 14px", fontSize: 12.5, fontWeight: 700, cursor: "pointer", fontFamily: "inherit", textAlign: "left" }}>
                      <span style={{ flex: 1 }}>{paradasAberto ? "Recolher" : "Atrasadas há"} {paradasAberto ? "atrasadas" : `${PARADA_DIAS}+ dias`} ({paradasCol.length})</span>
                      <ChevronDown size={16} style={{ transform: paradasAberto ? "rotate(180deg)" : "none", transition: "transform .2s ease" }} />
                    </button>
                  )}
                </div>
              )}
            </div>
          );
        })}
      </div>

      {showAdiar && (
        <Modal title="Adiar atrasadas" onClose={() => setShowAdiar(false)}
          footer={
            <button type="button" onClick={adiarSelecionadas} disabled={adiando || adiarSel.length === 0} style={{ ...addBtnStyle, width: "100%", justifyContent: "center", opacity: (adiando || adiarSel.length === 0) ? 0.6 : 1 }}>
              <Check size={16} /> {adiando ? "Adiando..." : `Adiar ${adiarSel.length} ${adiarSel.length === 1 ? "demanda" : "demandas"}`}
            </button>
          }>
          <div style={{ paddingBottom: 20 }}>
            <div style={{ fontSize: 13, color: C.muted, marginBottom: 14 }}>Marque as que quer adiar e escolha o novo prazo. As desmarcadas não mudam.</div>
            <Field label="Novo prazo"><TextInput type="date" value={novoPrazo} onChange={e => setNovoPrazo(e.target.value)} /></Field>
            <div style={{ marginTop: 14 }}>
              {listaAtrasadas.map(d => {
                const marcado = adiarSel.includes(d.id);
                return (
                  <label key={d.id} style={{ display: "flex", alignItems: "center", gap: 10, padding: "9px 0", borderTop: `1px solid ${C.border}`, cursor: "pointer" }}>
                    <input type="checkbox" checked={marcado} onChange={() => setAdiarSel(sel => marcado ? sel.filter(x => x !== d.id) : [...sel, d.id])} style={{ width: 18, height: 18, accentColor: C.emerald }} />
                    <span style={{ flex: 1, minWidth: 0, fontSize: 14, fontWeight: 600, color: C.ink }}>{d.nome}</span>
                    <span style={{ fontSize: 11.5, color: C.coral, fontWeight: 700, flexShrink: 0 }}>{fmtDate(d.prazo)}</span>
                  </label>
                );
              })}
            </div>
          </div>
        </Modal>
      )}

      {showForm && (
        <Modal
          title={editingId ? "Editar demanda" : "Nova demanda"}
          onClose={() => { setShowForm(false); setEditingId(null); }}
          footer={
            <button type="submit" form="demanda-form" disabled={saving} style={{ ...addBtnStyle, width: "100%", justifyContent: "center", opacity: saving ? 0.7 : 1, cursor: saving ? "default" : "pointer" }}>
              <Check size={16}/> {saving ? "Salvando..." : (editingId ? "Salvar alterações" : "Salvar demanda")}
            </button>
          }
        >
          <form id="demanda-form" onSubmit={submit} style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, padding: "4px 0 24px" }}>
            <Field label="Nome da Demanda" span={2}><TextInput required value={form.nome} onChange={e=>setForm({...form,nome:e.target.value})} /></Field>
            <Field label="Contato"><TextInput value={form.contato} onChange={e=>setForm({...form,contato:e.target.value})} /></Field>
            <Field label="Prazo"><TextInput type="date" value={form.prazo} onChange={e=>setForm({...form,prazo:e.target.value})} /></Field>
            <Field label="Prioridade"><SelectInput options={PRIORIDADES} value={form.prioridade} onChange={e=>setForm({...form,prioridade:e.target.value})} /></Field>
            <Field label="Status"><SelectInput options={STATUS_DEMANDA} value={form.status} onChange={e=>setForm({...form,status:e.target.value})} /></Field>
            {form.status === "Concluída" && <Field label="Concluída em"><TextInput type="date" value={form.concluidaEm || ""} onChange={e=>setForm({...form,concluidaEm:e.target.value})} /></Field>}
            <Field label="Detalhes" span={2}><TextInput value={form.detalhes} onChange={e=>setForm({...form,detalhes:e.target.value})} /></Field>
            <Field label="Observações" span={2}><TextArea rows={10} style={{ height: 260 }} value={form.obs} onChange={e=>setForm({...form,obs:e.target.value})} /></Field>
          </form>
        </Modal>
      )}
    </div>
  );
}

const addBtnStyle = {
  display: "flex", alignItems: "center", gap: 6, background: C.emerald, color: "#fff",
  border: "none", borderRadius: 14, padding: "12px 18px", fontSize: 14, fontWeight: 700,
  cursor: "pointer", boxShadow: "0 6px 16px rgba(0,200,150,0.35)"
};
const monthNavBtnStyle = {
  border: `1px solid ${C.border}`, background: C.card, color: C.ink, borderRadius: 10,
  width: 40, height: 40, fontSize: 16, fontWeight: 700, cursor: "pointer",
  display: "flex", alignItems: "center", justifyContent: "center"
};
