import { useState, useEffect, useMemo, useCallback, useRef, Component } from 'react';
import { createRoot } from 'react-dom/client';
import { flushSync } from 'react-dom';
import { listPatients, savePatient, deletePatient as apiDeletePatient, purgePatient, listarFavoritosMedicacoes, salvarFavoritoMedicacao, removerFavoritoMedicacao } from './api.js';
import { API_URL } from './config.js';
import { LOGO_HSE_BASE64, LOGO_GERIATRIA_BASE64 } from './logos.js';
import { preencherExcel } from './excelPreencher.js';

// ============================================================
// ERROR BOUNDARY — captura erros de renderização sem derrubar
// toda a tela; mostra mensagem amigável e permite continuar usando
// o resto do prontuário (ex: trocar de aba, voltar à lista).
// ============================================================
class ErrorBoundary extends Component {
  constructor(props) {
    super(props);
    this.state = { temErro: false, erro: null, info: null };
  }

  static getDerivedStateFromError(erro) {
    return { temErro: true, erro };
  }

  componentDidCatch(erro, info) {
    console.error("ErrorBoundary capturou um erro:", erro, info);
    this.setState({ info });
  }

  render() {
    if (this.state.temErro) {
      return (
        <div style={{
          margin: "16px 0", padding: "20px", borderRadius: "12px",
          border: "1px solid var(--color-border-danger, #f5c2c7)",
          background: "var(--color-background-danger, #f8d7da)",
          color: "var(--color-text-danger, #842029)",
        }}>
          <div style={{ display: "flex", alignItems: "center", gap: "8px", fontWeight: 700, fontSize: "15px", marginBottom: "8px" }}>
            <i className="ti ti-alert-triangle" aria-hidden="true"></i>
            Ocorreu um erro nesta seção
          </div>
          <div style={{ fontSize: "13px", marginBottom: "12px" }}>
            Uma parte do prontuário encontrou um problema inesperado e não pôde ser exibida.
            O restante do sistema continua funcionando normalmente — seus dados já salvos não foram afetados.
          </div>
          <div style={{ display: "flex", gap: "8px", flexWrap: "wrap" }}>
            <button
              onClick={() => this.setState({ temErro: false, erro: null, info: null })}
              style={{ fontSize: "13px", padding: "6px 14px" }}
            >
              <i className="ti ti-refresh" aria-hidden="true"></i> Tentar novamente
            </button>
            {this.props.onVoltar && (
              <button onClick={this.props.onVoltar} style={{ fontSize: "13px", padding: "6px 14px" }}>
                Voltar à lista de pacientes
              </button>
            )}
          </div>
          {this.state.erro && (
            <details style={{ marginTop: "12px", fontSize: "11px", color: "var(--color-text-tertiary, #6c757d)" }}>
              <summary style={{ cursor: "pointer" }}>Detalhes técnicos (para reportar o problema)</summary>
              <pre style={{ whiteSpace: "pre-wrap", marginTop: "6px" }}>{String(this.state.erro?.message || this.state.erro)}</pre>
            </details>
          )}
        </div>
      );
    }
    return this.props.children;
  }
}

// ============================================================
// GOOGLE DRIVE OAUTH2 — Upload direto sem intermediário
// ============================================================
const GOOGLE_CLIENT_ID = "467817041013-amr370inb53rdqr6eoarme46m03bo4a7.apps.googleusercontent.com";
const DRIVE_SCOPE = "https://www.googleapis.com/auth/drive.file";
const PASTA_RAIZ = "PRONTUÁRIO CEMPRE - PACIENTES BRUNA";

function getNomeAmbulatorio(ambulatorio) {
  return ambulatorio === 'residencia' ? 'AMBULATÓRIO DE GERIATRIA - HSE' : 'AMBULATÓRIO DE GERIATRIA - CEMPRE';
}

// ============================================================
// SELETOR DE SERVIÇO DA RESIDÊNCIA — dropdown editável (permite adicionar
// novas opções), preenchido no início da consulta, exibido no cabeçalho.
// ============================================================
function SeletorAmbulatorioResidencia({ valor, opcoes, onChange, onAdicionarOpcao }) {
  const [adicionando, setAdicionando] = useState(false);
  const [novaOpcao, setNovaOpcao] = useState("");
  const cancelandoRef = useRef(false);

  return (
    <div style={{ display: "flex", alignItems: "center", gap: "6px", marginTop: "4px" }}>
      {adicionando ? (
        <>
          <input
            value={novaOpcao}
            onChange={e => setNovaOpcao(e.target.value)}
            placeholder="Nome do novo serviço/local..."
            style={{ fontSize: "12px", padding: "3px 8px" }}
            autoFocus
            onKeyDown={e => {
              if (e.key === "Enter") { onAdicionarOpcao(novaOpcao); setNovaOpcao(""); setAdicionando(false); }
              if (e.key === "Escape") { cancelandoRef.current = true; setNovaOpcao(""); setAdicionando(false); }
            }}
            onBlur={() => {
              // Salva automaticamente ao clicar fora, para não perder o que foi digitado
              // caso o usuário não clique explicitamente no botão de confirmar (✓).
              // Não salva se o blur foi causado pelo clique no botão Cancelar (✗).
              if (cancelandoRef.current) { cancelandoRef.current = false; return; }
              if (novaOpcao.trim()) { onAdicionarOpcao(novaOpcao); setNovaOpcao(""); }
              setAdicionando(false);
            }}
          />
          <button onClick={() => { onAdicionarOpcao(novaOpcao); setNovaOpcao(""); setAdicionando(false); }} style={{ fontSize: "11px", padding: "3px 8px" }}>
            <i className="ti ti-check" aria-hidden="true"></i>
          </button>
          <button
            onMouseDown={() => { cancelandoRef.current = true; }}
            onClick={() => { setNovaOpcao(""); setAdicionando(false); }}
            style={{ fontSize: "11px", padding: "3px 8px" }}
          >
            <i className="ti ti-x" aria-hidden="true"></i>
          </button>
        </>
      ) : (
        <>
          <select value={valor || ""} onChange={e => e.target.value === "__novo__" ? setAdicionando(true) : onChange(e.target.value)} style={{ fontSize: "12px", padding: "3px 8px" }}>
            <option value="">Selecione o nome do ambulatório/serviço...</option>
            {opcoes.map(op => <option key={op} value={op}>{op}</option>)}
            <option value="__novo__">+ Adicionar novo...</option>
          </select>
        </>
      )}
    </div>
  );
}

let _driveToken = null;
let _driveTokenExpiry = 0;

// Carrega Google Identity Services via script tag
function _carregarGIS() {
  if (window.google && window.google.accounts) return Promise.resolve();
  return new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = 'https://accounts.google.com/gsi/client';
    s.onload = resolve;
    s.onerror = () => reject(new Error('Falha ao carregar Google Identity Services'));
    document.head.appendChild(s);
  });
}

async function getDriveToken() {
  // Verifica token em memória
  if (_driveToken && Date.now() < _driveTokenExpiry) return _driveToken;

  await _carregarGIS();

  return new Promise((resolve, reject) => {
    const client = window.google.accounts.oauth2.initTokenClient({
      client_id: GOOGLE_CLIENT_ID,
      scope: DRIVE_SCOPE,
      callback: (response) => {
        if (response.error) { reject(new Error(response.error)); return; }
        _driveToken = response.access_token;
        _driveTokenExpiry = Date.now() + (parseInt(response.expires_in || 3600) - 60) * 1000;
        resolve(_driveToken);
      },
    });
    client.requestAccessToken({ prompt: 'consent' });
  });
}

// Busca ou cria pasta no Drive
async function getDriveFolder(token, nomePasta, parentId) {
  // Busca pasta existente
  const q = parentId
    ? `name="${nomePasta}" and mimeType="application/vnd.google-apps.folder" and "${parentId}" in parents and trashed=false`
    : `name="${nomePasta}" and mimeType="application/vnd.google-apps.folder" and trashed=false`;

  const searchResp = await fetch(
    "https://www.googleapis.com/drive/v3/files?" + new URLSearchParams({ q, fields: "files(id,name)" }),
    { headers: { Authorization: "Bearer " + token } }
  );
  const searchData = await searchResp.json();
  if (searchData.files && searchData.files.length > 0) return searchData.files[0].id;

  // Cria pasta
  const meta = { name: nomePasta, mimeType: "application/vnd.google-apps.folder" };
  if (parentId) meta.parents = [parentId];
  const createResp = await fetch("https://www.googleapis.com/drive/v3/files", {
    method: "POST",
    headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" },
    body: JSON.stringify(meta),
  });
  const createData = await createResp.json();
  return createData.id;
}

// Upload direto para o Drive — rápido e definitivo
async function salvarNoDrive(blob, nomePaciente, nomeArquivo) {
  try {
    const token = await getDriveToken();

    // Cria/busca pasta raiz e subpasta do paciente
    const pastaRaizId = await getDriveFolder(token, PASTA_RAIZ, null);
    const pastaPacId  = await getDriveFolder(token, (nomePaciente || "SEM_NOME").toUpperCase(), pastaRaizId);

    // Remove arquivo anterior com mesmo nome
    const q = `name="${nomeArquivo}" and "${pastaPacId}" in parents and trashed=false`;
    const listResp = await fetch(
      "https://www.googleapis.com/drive/v3/files?" + new URLSearchParams({ q, fields: "files(id)" }),
      { headers: { Authorization: "Bearer " + token } }
    );
    const listData = await listResp.json();
    if (listData.files) {
      for (const f of listData.files) {
        await fetch(`https://www.googleapis.com/drive/v3/files/${f.id}`, {
          method: "DELETE",
          headers: { Authorization: "Bearer " + token },
        });
      }
    }

    // Upload multipart
    const metadata = JSON.stringify({ name: nomeArquivo, parents: [pastaPacId] });
    const boundary = "drive_upload_boundary";
    const arrayBuf = await blob.arrayBuffer();

    const metaBytes = new TextEncoder().encode(
      "--" + boundary + "\r\n" +
      "Content-Type: application/json; charset=UTF-8\r\n\r\n" +
      metadata + "\r\n" +
      "--" + boundary + "\r\n" +
      "Content-Type: " + (blob.type || "application/octet-stream") + "\r\n\r\n"
    );
    const endBytes = new TextEncoder().encode("\r\n--" + boundary + "--");
    const body = new Uint8Array(metaBytes.length + arrayBuf.byteLength + endBytes.length);
    body.set(metaBytes, 0);
    body.set(new Uint8Array(arrayBuf), metaBytes.length);
    body.set(endBytes, metaBytes.length + arrayBuf.byteLength);

    const uploadResp = await fetch(
      "https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,webViewLink",
      {
        method: "POST",
        headers: {
          Authorization: "Bearer " + token,
          "Content-Type": "multipart/related; boundary=" + boundary,
        },
        body: body,
      }
    );

    if (!uploadResp.ok) {
      const err = await uploadResp.text();
      return { ok: false, error: "Drive API: " + err };
    }

    const fileData = await uploadResp.json();
    return { ok: true, link: fileData.webViewLink, nome: fileData.name, pasta: nomePaciente.toUpperCase() };
  } catch(e) {
    return { ok: false, error: e.message };
  }
}


// salvarNoDrive definido acima via OAuth2
async function salvarReceitasNoDrive() { return { ok:false, error:"deprecated" }; }


// ============================================================
// CONVERSÃO DE POSOLOGIA PARA FRASE DE RECEITUÁRIO — transforma o padrão
// numérico "0-1-0" (manhã-almoço-noite) em texto por extenso adequado
// para impressão na receita (ex: "Tomar 1 comprimido no almoço"), em vez
// de copiar os números literalmente. Aceita 3 ou 4 posições e doses
// fracionadas (0.5 = meio comprimido).
// ============================================================
function parseValorPosologia(v) {
  if (v.includes("/")) {
    const [num, den] = v.split("/").map(Number);
    return den ? num / den : NaN;
  }
  return parseFloat(v.replace(",", "."));
}

// Retorna o motivo pelo qual uma linha NÃO deve ser convertida automaticamente
// (dose variável, uso PRN, dosagem em unidades), ou null se a linha é elegível
// para conversão. Reutilizada pela função de conversão e pela prévia visual.
function motivoNaoConversaoPosologia(linha) {
  const linhaLower = linha.toLowerCase();
  if (/\bconforme\b|\bajustar\b|\brni\b|\bindividualiz/i.test(linhaLower)) return "dose variável/individualizada";
  if (/se necess[aá]rio|se dor|se febre|\bsos\b|\bs\/n\b|se n[aá]usea|se enj[oô]o|se agita[çc][aã]o|se insônia/i.test(linhaLower)) return "uso conforme necessário (PRN)";
  if (/\bui\b|unidades?|\binsulina\b|\bheparina\b/i.test(linhaLower)) return "dosagem em unidades (não comprimidos)";
  return null;
}

// Converte padrão de dose semanal (ex: "1x/semana", "2x por semana") em frase
// de receituário. Retorna null se a linha não tiver esse padrão.
function converterDoseSemanal(linha) {
  const regex = /(\d+)\s*x\s*(?:\/|\bpor\b|\bna\b)?\s*semana/i;
  const m = linha.match(regex);
  if (!m) return null;
  const vezes = parseInt(m[1]);
  if (isNaN(vezes) || vezes < 1 || vezes > 7) return null;
  const nomeDose = linha.slice(0, m.index).trim();
  const depois = linha.slice(m.index + m[0].length).trim();
  const vezesTexto = vezes === 1 ? "1 vez por semana" : `${vezes} vezes por semana`;
  const linha1 = `${nomeDose.toUpperCase()} --------------- CONTÍNUO`;
  const linha2 = `TOMAR 1 COMPRIMIDO ${vezesTexto.toUpperCase()}${depois ? " " + depois.toUpperCase() : ""}.`;
  return linha1 + "\n" + linha2;
}

function converterPosologiaParaFrase(linha) {
  if (motivoNaoConversaoPosologia(linha)) return linha;

  const doseSemanal = converterDoseSemanal(linha);
  if (doseSemanal) return doseSemanal;

  const slot = "(\\d+\\/\\d+|\\d+(?:[.,]\\d+)?)";
  const regex = new RegExp(slot + "\\s*-\\s*" + slot + "\\s*-\\s*" + slot + "(?:\\s*-\\s*" + slot + ")?(?:\\s*-\\s*" + slot + ")?");
  const m = linha.match(regex);
  if (!m) return linha;

  // Rejeita se houver uma 6ª posição encadeada (padrão não suportado — só
  // aceitamos até 5 horários: manhã/almoço/tarde/jantar/ao deitar)
  const posAposMatch = linha.slice(m.index + m[0].length);
  if (/^\s*-\s*\d/.test(posAposMatch)) return linha;

  const valoresRaw = [m[1], m[2], m[3], m[4], m[5]].filter(v => v !== undefined);
  const valores = valoresRaw.map(parseValorPosologia);
  if (valores.some(v => isNaN(v))) return linha;
  // Rejeita valores clinicamente implausíveis para nº de comprimidos por dose
  // (protege contra falsos positivos como números de telefone/registro)
  if (valores.some(v => v > 20)) return linha;

  const horarios3 = ["após o café da manhã", "após o almoço", "após o jantar"];
  const horarios4 = ["após o café da manhã", "após o almoço", "à tarde", "após o jantar"];
  const horarios5 = ["após o café da manhã", "após o almoço", "à tarde", "após o jantar", "ao deitar"];
  const horarios = valores.length === 5 ? horarios5 : valores.length === 4 ? horarios4 : horarios3;

  function qtdParaTexto(n) {
    if (n === 0.25) return "um quarto de comprimido";
    if (n === 0.5) return "meio comprimido";
    if (n === 0.75) return "três quartos de comprimido";
    if (n === 1) return "1 comprimido";
    return `${n} comprimidos`;
  }

  const partes = [];
  valores.forEach((v, i) => {
    if (v > 0) partes.push(`${qtdParaTexto(v)} ${horarios[i]}`);
  });
  if (partes.length === 0) return linha; // ex: 0-0-0 — mantém texto original por segurança

  let frase;
  if (partes.length === 1) frase = partes[0];
  else if (partes.length === 2) frase = `${partes[0]} e ${partes[1]}`;
  else frase = `${partes.slice(0, -1).join(", ")} e ${partes[partes.length - 1]}`;

  const nomeDose = linha.slice(0, m.index).trim();
  const depois = linha.slice(m.index + m[0].length).trim();

  const linha1 = `${nomeDose.toUpperCase()} --------------- CONTÍNUO`;
  const linha2 = `TOMAR ${frase}${depois ? " " + depois : ""}.`.toUpperCase();
  return linha1 + "\n" + linha2;
}

function transformarPosologiaTexto(medicacoesTexto) {
  return garantirString(medicacoesTexto)
    .split("\n")
    .map(linha => linha.trim() ? converterPosologiaParaFrase(linha) : linha)
    .join("\n");
}

// Insere uma linha em branco entre medicações diferentes. Cada medicação convertida ocupa duas
// linhas ("NOME DOSE --- CONTÍNUO" + "TOMAR ..."); a linha "TOMAR" continua a medicação anterior,
// qualquer outra linha inicia uma nova medicação (e portanto recebe um espaço antes dela).
function separarMedicacoesComEspaco(linhas) {
  const saida = [];
  linhas.forEach((linha, idx) => {
    if (idx > 0 && !/^TOMAR\b/i.test(linha)) saida.push('');
    saida.push(linha);
  });
  return saida;
}

// Tamanho da fonte (em meios-pontos do Word) para o nome do paciente caber na linha/célula do
// modelo sem ser cortado: nomes longos usam fonte menor.
function tamanhoFonteNomePaciente(nome) {
  const n = String(nome || '').length;
  if (n <= 48) return 18;
  if (n <= 58) return 16;
  if (n <= 68) return 14;
  return 12;
}

// Carrega o JSZip uma única vez: primeiro do próprio site (/jszip.min.js, se existir na pasta public),
// depois de dois servidores externos como reserva. Fica guardado em memória para as próximas gerações.
let _jszipPromise = null;
function carregarJSZip() {
  if (window.JSZip) return Promise.resolve(window.JSZip);
  if (_jszipPromise) return _jszipPromise;
  const fontes = ['/jszip.min.js', 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js', 'https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js'];
  _jszipPromise = (async () => {
    for (const src of fontes) {
      try {
        await new Promise((res, rej) => {
          const el = document.createElement('script');
          el.src = src; el.onload = res; el.onerror = () => { el.remove(); rej(new Error('falhou')); };
          document.head.appendChild(el);
        });
        if (window.JSZip) return window.JSZip;
      } catch (e) { /* tenta a próxima fonte */ }
    }
    _jszipPromise = null;
    throw new Error('Falha ao carregar JSZip');
  })();
  return _jszipPromise;
}

// Baixa cada modelo Word uma única vez por sessão (o arquivo é guardado em memória).
const _modelosDocx = {};
async function buscarModeloDocx(url) {
  if (!_modelosDocx[url]) {
    _modelosDocx[url] = fetch(url).then(r => {
      if (r.ok) return r.arrayBuffer().then(buf => ({ ok: true, buf }));
      return { ok: false };
    }).catch(() => ({ ok: false }));
  }
  const r = await _modelosDocx[url];
  if (!r.ok) { delete _modelosDocx[url]; return { ok: false, arrayBuffer: async () => new ArrayBuffer(0) }; }
  return { ok: true, arrayBuffer: async () => r.buf.slice(0) };
}

async function preencherReceitasDocx({ nome, prontuario, maeNome, idade, sexo, medicacoes }) {
  await carregarJSZip();
  const resp = await buscarModeloDocx('/receitas.docx');
  if (!resp.ok) throw new Error('Modelo Word nao encontrado');
  const buf = await resp.arrayBuffer();
  const zip = await window.JSZip.loadAsync(buf);
  let xml = await zip.file('word/document.xml').async('string');

  const campos = {
    BM_PACIENTE:    (nome || '').toUpperCase(),
    BM_PRONTUARIO:  String(prontuario || ''),
    BM_MAE:         (maeNome || '').toUpperCase(),
    BM_IDADE:       String(idade != null ? idade : ''),
    BM_SEXO:        sexo || '',
    BM_SETOR:       'GERIATRIA',
    BM_MEDICACOES:  medicacoes || '',
  };

  Object.entries(campos).forEach(([alias, valor]) => {
    const esc = valor.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
    // Substitui texto dentro de cada SDT com o alias correspondente
    // usando split para evitar regex complexa
    const partes = xml.split('<w:sdt>');
    xml = partes.map((parte, i) => {
      if (i === 0) return parte;
      if (!parte.includes('w:alias w:val="' + alias + '"')) return '<w:sdt>' + parte;
      // Encontra sdtContent e substitui o primeiro w:t
      const sdtContentIdx = parte.indexOf('<w:sdtContent>');
      const sdtEndIdx = parte.indexOf('</w:sdtContent>');
      if (sdtContentIdx === -1 || sdtEndIdx === -1) return '<w:sdt>' + parte;
      const antes = parte.slice(0, sdtContentIdx + 14);
      const content = parte.slice(sdtContentIdx + 14, sdtEndIdx);
      const depois = parte.slice(sdtEndIdx);

      let novoContent;
      if (alias === 'BM_MEDICACOES') {
        // Campo multi-linha: cada linha da lista de medicações vira um w:t separado por w:br
        const rPrMatch = content.match(/<w:rPr>[\s\S]*?<\/w:rPr>/);
        const rPr = rPrMatch ? rPrMatch[0] : '';
        let linhas = valor.split('\n').map(l => l.trim()).filter(Boolean);
        if (linhas.length === 0) linhas = ['.'];
        linhas = separarMedicacoesComEspaco(linhas);
        novoContent = linhas.map((linha, idx) => {
          const escLinha = linha.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
          const quebra = idx > 0 ? ('<w:r>' + rPr + '<w:br/></w:r>') : '';
          return quebra + '<w:r>' + rPr + '<w:t xml:space="preserve">' + escLinha + '</w:t></w:r>';
        }).join('');
      } else {
        // Substitui o primeiro <w:t...>...</w:t>
        let first = true;
        novoContent = content.replace(/<w:t([^>]*)>[^<]*<\/w:t>/g, (m, attrs) => {
          if (first) { first = false; return '<w:t' + attrs + '>' + esc + '</w:t>'; }
          return '<w:t' + attrs + '></w:t>';
        });
        // Campos do cabeçalho do receituário (dentro de fldSimple REF) vinham sem formatação e
        // saíam em fonte maior que o resto da linha — o nome longo estourava a célula e ficava
        // cortado. Aplica Calibri (mesma dos rótulos) e reduz o tamanho conforme o comprimento.
        if (/<w:fldSimple[^>]*>\s*$/.test(partes[i - 1] || '')) {
          const sz = alias === 'BM_PACIENTE' || alias === 'BM_MAE' ? tamanhoFonteNomePaciente(valor) : 18;
          const rPrCampo = '<w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="' + sz + '"/><w:szCs w:val="' + sz + '"/></w:rPr>';
          novoContent = novoContent.replace(/<w:r( [^>]*)?>(?!<w:rPr>)/g, (m0) => m0 + rPrCampo);
        }
      }
      return '<w:sdt>' + antes + novoContent + depois;
    }).join('');
  });

  zip.file('word/document.xml', xml);
  const out = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  return new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}

// ============================================================
// SOLICITAÇÃO DE EXAMES ESPECIAIS — modelo oficial HSE (logo, título,
// tabela de identificação e seção "EXAME SOLICITADO"), preenchido com os
// mesmos dados do paciente e o conteúdo do campo "2. Solicito" do Plano.
// Segue o mesmo mecanismo de Content Controls (SDT) usado nas receitas.
// ============================================================
// ============================================================
// MEDICAÇÕES CONTROLADAS — substâncias sujeitas a Receituário de Controle
// Especial (Portaria SVS/MS 344/98 e atualizações), relevantes para a
// prática geriátrica. Não exaustivo — sempre confirmar enquadramento em
// caso de dúvida (a responsabilidade final é do prescritor).
// ============================================================
const MEDICACOES_CONTROLADAS = [
  // Benzodiazepínicos e hipnóticos — Lista B1 (psicotrópicos)
  { nome: "Diazepam", regex: /diazepam/i, lista: "B1" },
  { nome: "Clonazepam", regex: /clonazepam/i, lista: "B1" },
  { nome: "Alprazolam", regex: /alprazolam/i, lista: "B1" },
  { nome: "Bromazepam", regex: /bromazepam/i, lista: "B1" },
  { nome: "Midazolam", regex: /midazolam/i, lista: "B1" },
  { nome: "Lorazepam", regex: /lorazepam/i, lista: "B1" },
  { nome: "Flurazepam", regex: /flurazepam/i, lista: "B1" },
  { nome: "Zolpidem", regex: /zolpidem/i, lista: "B1" },
  { nome: "Zopiclona", regex: /zopiclona/i, lista: "B1" },
  // Antidepressivos/anticonvulsivantes — Lista C1 (outras substâncias sujeitas a controle)
  { nome: "Gabapentina", regex: /gabapentina/i, lista: "C1" },
  { nome: "Pregabalina", regex: /pregabalina/i, lista: "C1" },
  // Opioides — Lista A (entorpecentes) ou B (a depender da apresentação)
  { nome: "Tramadol", regex: /tramadol/i, lista: "A" },
  { nome: "Codeína", regex: /codeína|codeina/i, lista: "A" },
  { nome: "Morfina", regex: /morfina/i, lista: "A" },
  { nome: "Oxicodona", regex: /oxicodona/i, lista: "A" },
  { nome: "Metadona", regex: /metadona/i, lista: "A" },
  { nome: "Fentanila", regex: /fentanila|fentanil\b/i, lista: "A" },
  { nome: "Tapentadol", regex: /tapentadol/i, lista: "A" },
];

// Retorna as linhas do texto de medicações que correspondem a substâncias
// controladas, já expandindo nomes comerciais para o genérico antes de checar.
function detectarMedicacoesControladas(medicacoesTexto) {
  const textoExpandido = expandirNomesComerciais(garantirString(medicacoesTexto));
  const linhas = textoExpandido.split("\n").map(l => l.trim()).filter(Boolean);
  const encontradas = [];
  linhas.forEach(linha => {
    for (const item of MEDICACOES_CONTROLADAS) {
      if (item.regex.test(linha)) {
        encontradas.push({ linha, nome: item.nome, lista: item.lista });
        break;
      }
    }
  });
  return encontradas;
}

// Nome de arquivo padronizado: "TIPO - Nome_Do_Paciente - dd-mm-aaaa.docx" (data local, evita sobrescrever/"(1)").
function nomeArquivoDocumento(tipo, nomePaciente) {
  const nome = garantirString(nomePaciente).replace(/[^a-zA-ZÀ-ÿ0-9 ]/g, "").trim().replace(/ +/g, "_") || "paciente";
  const d = new Date();
  const pad = n => String(n).padStart(2, "0");
  return tipo + " - " + nome + " - " + pad(d.getDate()) + "-" + pad(d.getMonth() + 1) + "-" + d.getFullYear() + ".docx";
}

// Uma linha de medicação é controlada? (vai no Receituário de Controle Especial, não na receita simples)
function ehLinhaControlada(linha) {
  return detectarMedicacoesControladas(garantirString(linha)).length > 0;
}

// ---- Solicitação de exames: separa laboratoriais (todos na MESMA folha) dos demais (uma folha para cada) ----
const EXAMES_LAB_REGEX = /^(laborat[óo]rio|eas\b|rac\b|urocultura|sum[áa]rio de urina|pesquisa de sangue oculto|psa\b|hemograma|glicemia|hemoglobina glicada|hba1c|ureia|creatinina|tsh|t4|vitamina|b12|[áa]cido|cpk|ferro\b|ferritina|colesterol|triglicer|pcr\b|tgo|tgp|bilirrubina|vdrl|anti[- ]|hbsag|eletroforese|reticul[óo]citos|bicarbonato|pth|dhl|tibic|ist\b|ttpa|tp\b|fosfatase|amilase|prote[íi]na|s[óo]dio|pot[áa]ssio|magn[ée]sio|f[óo]sforo|c[áa]lcio|bnp|nt-?probnp|d-?d[ií]mero|troponina|cortisol|albumina|lactato|gasometria|testosterona|[íi]ons)/i;

const EXAMES_IMAGEM_REGEX = /(^|[^a-zà-ú])(rx|r-x|raio[- ]?x|radiografia|tc|tomografia|rnm|rm|resson[âa]ncia|ultra-?ss?on\w*|us|usg|ecografia|eco(tt|te|cardio\w*|doppler)?|doppler|dmo|densitometria|mamografia|cintilografia|pet(-?ct)?|angio\w*|arteriografia|flebografia|colonoscopia|endoscopia|ecg|eletrocardiograma|mapa|holter|mrpa|espirometria|polissonografia|ergom[ée]trico|eeg|eletroencefalograma|eletroneuromiografia|enmg|citologia|bi[óo]psia|audiometria|fundoscopia|mapeamento de retina|cateterismo|broncoscopia|cistoscopia)(?![a-zà-ú])/i;

function classificarExame(linha) {
  const t = garantirString(linha).trim();
  // Imagem e procedimentos (colonoscopia, ECG, MAPA, espirometria...) vão para a folha de exame especial; laboratoriais vão na folha de receita.
  if (EXAMES_IMAGEM_REGEX.test(t)) return "esp";
  return "lab";
}

// Transforma o campo "2. Solicito" em itens editáveis. A linha "Laboratório" vira o painel padrão completo.
function expandirItensExames(texto) {
  const itens = [];
  const vistos = new Set();
  garantirString(texto).split("\n").map(l => l.trim()).filter(Boolean).forEach(linha => {
    const lista = /^laborat[óo]rio$/i.test(linha) ? EXAMES_LABORATORIAIS_PADRAO : [linha];
    lista.forEach(nomeExame => {
      const chave = nomeExame.toLowerCase();
      if (vistos.has(chave)) return;
      vistos.add(chave);
      itens.push({ id: uid(), texto: nomeExame, grupo: classificarExame(nomeExame), marcado: true });
    });
  });
  return itens;
}

// Separa os exames marcados: laboratoriais vão na folha de RECEITA (várias linhas, quebradas em blocos que cabem
// numa página); imagem/procedimentos vão na folha de EXAME ESPECIAL (uma folha para cada exame).
const MAX_LABS_POR_FOLHA = 72; // 2 colunas x 36 linhas
function separarExamesSelecionados(itens) {
  const sel = (Array.isArray(itens) ? itens : []).filter(i => i && i.marcado && garantirString(i.texto).trim());
  const labs = sel.filter(i => i.grupo === "lab").map(i => garantirString(i.texto).trim());
  const especiais = sel.filter(i => i.grupo !== "lab").map(i => garantirString(i.texto).trim());
  return { labs, especiais };
}
function contarFolhasExames(sep) {
  return Math.ceil(sep.labs.length / MAX_LABS_POR_FOLHA) + sep.especiais.length;
}

// Folha "SOLICITAÇÃO DE EXAMES LABORATORIAIS" do modelo de receita (receitas.docx): usa a própria tabela do modelo
// (logotipo, "RECEITUÁRIO", paciente, rodapé) e troca a lista fixa pelos exames escolhidos.
async function preencherExamesLabDocx({ nome, exames }) {
  await carregarJSZip();
  const resp = await buscarModeloDocx('/receitas.docx');
  if (!resp.ok) throw new Error('Modelo Word de receita nao encontrado');
  const zip = await window.JSZip.loadAsync(await resp.arrayBuffer());
  const xmlOriginal = await zip.file('word/document.xml').async('string');
  const iBody = xmlOriginal.indexOf('<w:body>') + '<w:body>'.length;
  const iSect = xmlOriginal.lastIndexOf('<w:sectPr');
  const prefixo = xmlOriginal.slice(0, iBody);
  const sufixo = xmlOriginal.slice(iSect);
  const corpo = xmlOriginal.slice(iBody, iSect);
  const iTitulo = corpo.indexOf('SOLICITAÇÃO DE EXAMES LABORATORIAIS');
  if (iTitulo < 0) throw new Error('Folha de exames laboratoriais nao encontrada no modelo de receita');
  const iTbl = corpo.lastIndexOf('<w:tbl>', iTitulo);
  const iTblFim = corpo.indexOf('</w:tbl>', iTitulo) + '</w:tbl>'.length;
  const tabela = corpo.slice(iTbl, iTblFim);

  const textoDe = pg => (pg.match(/<w:t[^>]*>([^<]*)<\/w:t>/g) || []).map(t => t.replace(/<[^>]+>/g, '')).join('');
  const paragrafos = [];
  const re = /<w:p[ >][\s\S]*?<\/w:p>/g;
  let m;
  while ((m = re.exec(tabela)) !== null) paragrafos.push({ ini: m.index, fim: m.index + m[0].length, xml: m[0], txt: textoDe(m[0]) });
  const iTit = paragrafos.findIndex(p => p.txt.includes('SOLICITAÇÃO DE EXAMES LABORATORIAIS'));
  const iRod = paragrafos.findIndex((p, k) => k > iTit && /^Av\. Conselheiro/.test(p.txt.trim()));
  if (iTit < 0 || iRod < 0 || iRod <= iTit + 1) throw new Error('Estrutura da folha de exames laboratoriais mudou no modelo');
  const semCor = p => !/<w:color w:val="(?!auto)/.test(p.xml);
  const examesModelo = paragrafos.slice(iTit + 1, iRod);
  const idxPrimeiro = Math.max(0, examesModelo.findIndex(semCor));
  const modeloPrimeiro = examesModelo[idxPrimeiro];          // 1ª linha: mantém o espaço após o título
  const modeloDemais = examesModelo.slice(idxPrimeiro + 1).find(semCor) || modeloPrimeiro; // demais: sem espaço extra
  const antes = tabela.slice(0, paragrafos[iTit + 1].ini);
  const depois = tabela.slice(paragrafos[iRod].ini);
  const esc = t => String(t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  // Duas colunas: cada linha da folha tem o exame da coluna esquerda, uma tabulação e o da coluna direita
  const POS_COLUNA2 = 5300;
  const linhaXml = (esq, dir, ehPrimeira) => {
    const mod = (ehPrimeira ? modeloPrimeiro : modeloDemais).xml;
    const abre = mod.match(/^<w:p[^>]*>/)[0].replace(/ w14:(paraId|textId)="[^"]*"/g, '');
    let pPr = (mod.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || ['<w:pPr></w:pPr>'])[0];
    const tabs = '<w:tabs><w:tab w:val="left" w:pos="' + POS_COLUNA2 + '"/></w:tabs>';
    if (pPr.includes('<w:spacing')) pPr = pPr.replace('<w:spacing', tabs + '<w:spacing');
    else if (pPr.includes('<w:rPr>')) pPr = pPr.replace('<w:rPr>', tabs + '<w:rPr>');
    else pPr = pPr.replace('</w:pPr>', tabs + '</w:pPr>');
    const rPr = (mod.match(/<w:r[ >][^]*?(<w:rPr>[\s\S]*?<\/w:rPr>)/) || [null, ''])[1];
    const run = t => '<w:r>' + rPr + '<w:t xml:space="preserve">' + esc(t) + '</w:t></w:r>';
    let corpoP = run(esq);
    if (dir) corpoP += '<w:r>' + rPr + '<w:tab/></w:r>' + run(dir);
    return abre + pPr + corpoP + '</w:p>';
  };

  function montarFolha(linhas, folhaIdx) {
    const metade = Math.ceil(linhas.length / 2);
    const linhasXml = [];
    for (let k = 0; k < metade; k++) linhasXml.push(linhaXml(linhas[k], linhas[k + metade] || '', k === 0));
    let t = antes + linhasXml.join('') + depois;
    t = t.replace(/(<w:id w:val=")(\d+)("\/>)/g, (mm, a, n, c) => a + (parseInt(n) + folhaIdx * 1000) + c);
    // campo "Paciente": no modelo é uma referência (REF) ao cadastro; aqui vira texto simples com o nome
    const nomeUp = String(nome || '').toUpperCase();
    const szNome = tamanhoFonteNomePaciente(nomeUp);
    const runNome = '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="' + szNome + '"/><w:szCs w:val="' + szNome + '"/></w:rPr><w:t xml:space="preserve">' + esc(nomeUp) + '</w:t></w:r>';
    t = t.replace(/<w:fldSimple[^>]*BM_PACIENTE[^>]*>[\s\S]*?<\/w:fldSimple>/, runNome);
    return t;
  }

  const lista = (exames || []).map(l => garantirString(l).trim()).filter(Boolean);
  const blocos = [];
  for (let k = 0; k < lista.length; k += MAX_LABS_POR_FOLHA) blocos.push(lista.slice(k, k + MAX_LABS_POR_FOLHA));
  if (blocos.length === 0) blocos.push(['.']);
  const quebra = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr><w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:br w:type="page"/></w:r></w:p>';
  const fim = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>';
  const corpoFinal = blocos.map((b, k) => montarFolha(b, k)).join(quebra) + fim;
  zip.file('word/document.xml', prefixo + corpoFinal + sufixo);
  const out = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  return new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}

async function preencherExamesDocx({ nome, prontuario, maeNome, idade, sexo, exames, paginas }) {
  await carregarJSZip();
  const resp = await buscarModeloDocx('/exames.docx');
  if (!resp.ok) throw new Error('Modelo Word de exames nao encontrado');
  const buf = await resp.arrayBuffer();
  const zip = await window.JSZip.loadAsync(buf);
  const xmlOriginal = await zip.file('word/document.xml').async('string');

  // Separa o conteúdo do formulário (tudo que se repete a cada via) das
  // propriedades finais de seção do documento (margens, cabeçalho, rodapé),
  // que aparecem uma única vez, no final, após todas as vias.
  const marcadorBody = '<w:body>';
  const idxBodyStart = xmlOriginal.indexOf(marcadorBody) + marcadorBody.length;
  const idxSectPrFinal = xmlOriginal.lastIndexOf('<w:sectPr');
  const prefixo = xmlOriginal.slice(0, idxBodyStart);
  const conteudoFormulario = xmlOriginal.slice(idxBodyStart, idxSectPrFinal);
  const sufixo = xmlOriginal.slice(idxSectPrFinal); // <w:sectPr>...</w:sectPr></w:body></w:document>

  // Preenche uma via (cópia do formulário) com os dados do paciente (iguais
  // em todas as vias) e um único exame no campo "EXAME SOLICITADO". paginaIdx
  // torna os IDs dos content controls únicos por via, evitando IDs duplicados
  // repetidos no documento final (uma via por exame).
  function preencherVia(conteudo, exameUnico, paginaIdx) {
    const campos = {
      BM_PACIENTE:   (nome || '').toUpperCase(),
      BM_PRONTUARIO: String(prontuario || ''),
      BM_MAE:        (maeNome || '').toUpperCase(),
      BM_IDADE:      String(idade != null ? idade : ''),
      BM_SEXO:       sexo || '',
      BM_EXAMES:     exameUnico || '',
    };
    let xmlVia = conteudo.replace(/(<w:id w:val=")(\d+)("\/>)/g, (m, a, n, c) => a + (parseInt(n) + paginaIdx * 1000) + c);

    Object.entries(campos).forEach(([alias, valor]) => {
      const esc = String(valor).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
      const partes = xmlVia.split('<w:sdt>');
      xmlVia = partes.map((parte, i) => {
        if (i === 0) return parte;
        if (!parte.includes('w:alias w:val="' + alias + '"')) return '<w:sdt>' + parte;
        const sdtContentIdx = parte.indexOf('<w:sdtContent>');
        const sdtEndIdx = parte.indexOf('</w:sdtContent>');
        if (sdtContentIdx === -1 || sdtEndIdx === -1) return '<w:sdt>' + parte;
        const antes = parte.slice(0, sdtContentIdx + 14);
        const content = parte.slice(sdtContentIdx + 14, sdtEndIdx);
        const depois = parte.slice(sdtEndIdx);
        let novoContent;
        if (alias === 'BM_EXAMES' && String(valor).includes('\n')) {
          // Várias linhas na mesma folha (exames laboratoriais): mesma formatação do campo, com quebras de linha
          const rPrMatch = content.match(/<w:rPr>[\s\S]*?<\/w:rPr>/);
          const rPr = rPrMatch ? rPrMatch[0] : '';
          novoContent = String(valor).split('\n').map(l => l.trim()).filter(Boolean).map((linha, idx) => {
            const escLinha = linha.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
            const quebra = idx > 0 ? ('<w:r>' + rPr + '<w:br/></w:r>') : '';
            return quebra + '<w:r>' + rPr + '<w:t xml:space="preserve">' + escLinha + '</w:t></w:r>';
          }).join('');
        } else {
          let first = true;
          novoContent = content.replace(/<w:t([^>]*)>[^<]*<\/w:t>/g, (m, attrs) => {
            if (first) { first = false; return '<w:t' + attrs + '>' + esc + '</w:t>'; }
            return '<w:t' + attrs + '></w:t>';
          });
        }
        return '<w:sdt>' + antes + novoContent + depois;
      }).join('');
    });
    // Folha com várias linhas (laboratoriais): cada linha extra ocupa o espaço de um parágrafo em branco do quadro
    // "DADOS CLÍNICOS", que é encolhido na mesma medida — assim a folha continua cabendo em UMA página (com assinaturas).
    const nLinhas = String(exameUnico || '').split('\n').filter(l => l.trim()).length;
    if (nLinhas > 1) {
      const iDados = xmlVia.indexOf('DADOS CLÍNICOS');
      const iLinha = iDados >= 0 ? xmlVia.indexOf('<w:tr>', iDados) : -1;
      const iFim = iLinha >= 0 ? xmlVia.indexOf('</w:tc>', iLinha) : -1;
      if (iFim > iLinha) {
        let regiao = xmlVia.slice(iLinha, iFim);
        const vazios = (regiao.match(/<w:p [\s\S]*?<\/w:p>/g) || []).filter(pg => !/<w:t[ >]/.test(pg));
        const remover = Math.min(nLinhas - 1, Math.max(0, vazios.length - 2)); // mantém pelo menos 2 linhas em branco
        vazios.slice(vazios.length - remover).forEach(pg => { regiao = regiao.replace(pg, ''); });
        xmlVia = xmlVia.slice(0, iLinha) + regiao + xmlVia.slice(iFim);
      }
    }
    return xmlVia;
  }

  // "paginas": cada item vira UMA folha (pode ter várias linhas). Sem "paginas", mantém o comportamento antigo: uma folha por linha de "exames".
  const listaExames = Array.isArray(paginas)
    ? paginas.map(l => garantirString(l).trim()).filter(Boolean)
    : garantirString(exames).split('\n').map(l => l.trim()).filter(Boolean);
  const examesFinal = listaExames.length > 0 ? listaExames : ['.'];

  const vias = examesFinal.map((exameUnico, idx) => {
    let via = preencherVia(conteudoFormulario, exameUnico, idx);
    // Insere a quebra de página DENTRO do último parágrafo da via (como um
    // run adicional), em vez de criar um parágrafo novo — evita uma página
    // em branco extra entre cada via impressa.
    if (idx < examesFinal.length - 1) {
      const idxUltimoFechamento = via.lastIndexOf('</w:p>');
      via = via.slice(0, idxUltimoFechamento) + '<w:r><w:br w:type="page"/></w:r>' + via.slice(idxUltimoFechamento);
    }
    return via;
  });
  const corpoFinal = vias.join('');

  const xmlFinal = prefixo + corpoFinal + sufixo;

  zip.file('word/document.xml', xmlFinal);
  const out = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  return new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}


// ============================================================
// RECEITUÁRIO DE CONTROLE ESPECIAL — modelo oficial HSE, exigido por lei
// (Portaria 344/98) para medicações controladas. Gera 2 vias idênticas
// (1ª via farmácia, 2ª via paciente) no mesmo documento, com quebra de
// página entre elas — mesmo mecanismo de duplicação usado nos exames.
// ============================================================
async function preencherReceitaControladaDocx({ medicoNome, medicoCrm, paciente, prescricao }) {
  await carregarJSZip();
  const resp = await buscarModeloDocx('/receita_controlada.docx');
  if (!resp.ok) throw new Error('Modelo Word de receituário controlado nao encontrado');
  const buf = await resp.arrayBuffer();
  const zip = await window.JSZip.loadAsync(buf);
  const xmlOriginal = await zip.file('word/document.xml').async('string');

  const marcadorBody = '<w:body>';
  const idxBodyStart = xmlOriginal.indexOf(marcadorBody) + marcadorBody.length;
  const idxSectPrFinal = xmlOriginal.lastIndexOf('<w:sectPr');
  const prefixo = xmlOriginal.slice(0, idxBodyStart);
  const conteudoFormulario = xmlOriginal.slice(idxBodyStart, idxSectPrFinal);
  const sufixo = xmlOriginal.slice(idxSectPrFinal);

  function preencherVia(conteudo, paginaIdx) {
    const campos = {
      BM_MEDICO_NOME: medicoNome || '',
      BM_MEDICO_CRM:  medicoCrm || '',
      BM_PACIENTE:    (paciente || '').toUpperCase(),
      BM_PRESCRICAO:  prescricao || '',
    };
    let xmlVia = conteudo.replace(/(<w:id w:val=")(\d+)("\/>)/g, (m, a, n, c) => a + (parseInt(n) + paginaIdx * 1000) + c);

    Object.entries(campos).forEach(([alias, valor]) => {
      const esc = String(valor).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
      const partes = xmlVia.split('<w:sdt>');
      xmlVia = partes.map((parte, i) => {
        if (i === 0) return parte;
        if (!parte.includes('w:alias w:val="' + alias + '"')) return '<w:sdt>' + parte;
        const sdtContentIdx = parte.indexOf('<w:sdtContent>');
        const sdtEndIdx = parte.indexOf('</w:sdtContent>');
        if (sdtContentIdx === -1 || sdtEndIdx === -1) return '<w:sdt>' + parte;
        const antes = parte.slice(0, sdtContentIdx + 14);
        const content = parte.slice(sdtContentIdx + 14, sdtEndIdx);
        const depois = parte.slice(sdtEndIdx);

        let novoContent;
        if (alias === 'BM_PRESCRICAO') {
          const rPrMatch = content.match(/<w:rPr>[\s\S]*?<\/w:rPr>/);
          const rPr = rPrMatch ? rPrMatch[0] : '';
          let linhas = String(valor).split('\n').map(l => l.trim()).filter(Boolean);
          if (linhas.length === 0) linhas = ['.'];
          linhas = separarMedicacoesComEspaco(linhas);
          novoContent = linhas.map((linha, idx) => {
            const escLinha = linha.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
            const quebra = idx > 0 ? ('<w:r>' + rPr + '<w:br/></w:r>') : '';
            return quebra + '<w:r>' + rPr + '<w:t xml:space="preserve">' + escLinha + '</w:t></w:r>';
          }).join('');
        } else {
          let first = true;
          novoContent = content.replace(/<w:t([^>]*)>[^<]*<\/w:t>/g, (m, attrs) => {
            if (first) { first = false; return '<w:t' + attrs + '>' + esc + '</w:t>'; }
            return '<w:t' + attrs + '></w:t>';
          });
        }
        return '<w:sdt>' + antes + novoContent + depois;
      }).join('');
    });
    return xmlVia;
  }

  // 1ª via (Farmácia) e 2ª via (Paciente) — conteúdo idêntico, exigido em duplicata
  let via1 = preencherVia(conteudoFormulario, 0);
  const via2 = preencherVia(conteudoFormulario, 1);
  const idxUltimoFechamento = via1.lastIndexOf('</w:p>');
  via1 = via1.slice(0, idxUltimoFechamento) + '<w:r><w:br w:type="page"/></w:r>' + via1.slice(idxUltimoFechamento);

  const xmlFinal = prefixo + via1 + via2 + sufixo;

  zip.file('word/document.xml', xmlFinal);
  const out = await zip.generateAsync({ type: 'arraybuffer', compression: 'DEFLATE' });
  return new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}


const PROBLEMAS = ["HAS","DM2","Dislipidemia","Obesidade","Esteatose hepática","DRC","DAC","IC","FA","AVC","DPOC","Asma","HPB","Incontinência urinária","DRGE","Constipação crônica","Osteoporose","Osteoartrose","Hipotireoidismo","Transtorno depressivo","TAG","Insônia","Síndrome demencial","Doença de Parkinson","Neoplasia","DHC","Insuficiência venosa crônica","DAOP","Catarata","Glaucoma","Déficit auditivo A/E"];

// ============================================================
// ORIENTAÇÕES PADRÃO POR COMORBIDADE — texto de orientação ao paciente
// sugerido para cada uma das comorbidades da Lista de Problemas. Usado
// como sugestão clicável no campo "Orientações" do Plano, conforme as
// comorbidades ativas da consulta.
// ============================================================
const ORIENTACOES_POR_COMORBIDADE = {
  "HAS": "Reduzir consumo de sal (evitar embutidos, temperos prontos); aferir PA regularmente em casa; manter atividade física regular; tomar a medicação anti-hipertensiva no mesmo horário todos os dias.",
  "DM2": "Monitorar glicemia capilar conforme orientado; atenção a sinais de hipoglicemia (tremor, suor frio, tontura); cuidado com os pés (inspeção diária, calçados adequados); dieta com controle de carboidratos.",
  "Dislipidemia": "Reduzir gorduras saturadas e frituras; priorizar azeite, peixes e fibras; manter atividade física regular; uso contínuo da estatina, sem interrupção sem orientação médica.",
  "Obesidade": "Buscar reeducação alimentar gradual, sem dietas restritivas extremas; atividade física conforme capacidade funcional; acompanhamento nutricional se possível.",
  "Esteatose hepática": "Evitar bebida alcoólica; controlar peso corporal; praticar atividade física regular; tratar fatores associados (diabetes, dislipidemia, obesidade).",
  "DRC": "Evitar anti-inflamatórios (AINEs) sem orientação médica; atenção a medicações nefrotóxicas; controlar PA e glicemia rigorosamente; dieta com ajuste de proteína e potássio conforme estágio.",
  "DAC": "Reconhecer sinais de alerta (dor torácica, falta de ar, sudorese) e procurar atendimento de urgência; manter uso regular de antiagregante/estatina; cessar tabagismo se aplicável.",
  "IC": "Pesar-se diariamente e informar ganho de peso rápido (>2kg em poucos dias); restringir sal e líquidos conforme orientado; atenção a edema de pernas e falta de ar que piora deitado.",
  "FA": "Uso rigoroso do anticoagulante, sem esquecer doses; atenção a sinais de sangramento (gengiva, urina escura, fezes escuras); evitar automedicação com AINEs.",
  "AVC": "Manter reabilitação (fisioterapia, fonoaudiologia, terapia ocupacional) conforme indicado; controle rigoroso de PA e fatores de risco; atenção a sinais de novo AVC (fraqueza súbita, alteração de fala).",
  "DPOC": "Evitar exposição à fumaça/poeira; manter vacinação em dia (influenza, pneumocócica); técnica correta de uso dos inaladores; reconhecer sinais de exacerbação (piora da falta de ar, mudança do escarro).",
  "Asma": "Técnica correta de uso dos inaladores (bombinha/espaçador); identificar e evitar gatilhos; ter plano de ação para crises; manicô de resgate sempre disponível.",
  "HPB": "Evitar segurar a urina por longos períodos; reduzir líquidos à noite; atenção a sinais de retenção urinária (incapacidade de urinar); relatar jato fraco ou hesitação ao médico.",
  "Incontinência urinária": "Treino vesical (urinar em horários regulares); exercícios de assoalho pélvico; reduzir cafeína; uso de absorventes/fraldas se necessário para conforto e prevenção de quedas.",
  "DRGE": "Evitar deitar logo após as refeições (aguardar 2-3h); elevar cabeceira da cama; evitar alimentos gordurosos, café, álcool e menta; fracionar refeições.",
  "Constipação crônica": "Aumentar ingesta de fibras (frutas, verduras, cereais integrais) e água; estimular atividade física; não postergar o desejo de evacuar; evitar uso crônico de laxantes irritativos sem orientação.",
  "Osteoporose": "Prevenção de quedas em casa (tapetes, iluminação, barras de apoio); exposição solar para vitamina D; ingesta adequada de cálcio; uso regular da medicação (bifosfonato conforme orientação de jejum/postura).",
  "Osteoartrose": "Atividade física de baixo impacto (hidroginástica, caminhada); controle de peso para reduzir sobrecarga articular; uso de calçados adequados; compressas/analgesia conforme orientado.",
  "Hipotireoidismo": "Tomar levotiroxina em jejum, 30-60 minutos antes do café da manhã, sem outros medicamentos/alimentos juntos; não interromper sem orientação; retorno para ajuste de dose conforme TSH.",
  "Transtorno depressivo": "Manter uso regular da medicação mesmo sem melhora imediata (efeito em semanas); não interromper abruptamente; buscar suporte psicoterapêutico se possível; envolver família/cuidador no acompanhamento.",
  "TAG": "Técnicas de manejo de ansiedade (respiração, relaxamento); reduzir cafeína; atividade física regular; buscar psicoterapia como complemento ao tratamento medicamentoso.",
  "Insônia": "Higiene do sono: horários regulares, evitar telas antes de dormir, ambiente escuro e silencioso; evitar cafeína à tarde/noite; evitar cochilos longos durante o dia.",
  "Síndrome demencial": "Manter rotina e ambiente familiar estável; estimulação cognitiva e social; supervisão para segurança (fogão, medicações, saídas); orientar cuidador sobre a progressão da doença.",
  "Doença de Parkinson": "Tomar a medicação nos horários exatos (janela terapêutica estreita); atenção a quedas (ambiente seguro); fisioterapia/fonoterapia regular; atenção a sinais não-motores (constipação, sono, humor).",
  "Neoplasia": "Manter acompanhamento oncológico regular; atenção a sinais de alerta orientados pela equipe; suporte nutricional conforme necessário; discutir metas de cuidado conforme estadiamento e prognóstico.",
  "DHC": "Evitar álcool completamente; evitar medicações hepatotóxicas sem orientação; atenção a sinais de descompensação (icterícia, distensão abdominal, confusão mental).",
  "Insuficiência venosa crônica": "Uso de meias de compressão conforme orientado; elevar as pernas quando possível; evitar longos períodos parado(a) em pé; cuidado com a pele para evitar lesões.",
  "DAOP": "Cessar tabagismo (fator de risco principal); caminhada regular conforme tolerado (estimula circulação colateral); cuidado com os pés (inspeção diária); atenção a dor em repouso ou lesões que não cicatrizam.",
  "Catarata": "Uso de óculos de sol para proteção; boa iluminação para leitura e atividades; avaliar risco de quedas por déficit visual; acompanhamento oftalmológico para definir momento cirúrgico.",
  "Glaucoma": "Uso rigoroso e contínuo do colírio, sem interrupção (mesmo sem sintomas); não atrasar horários das gotas; acompanhamento oftalmológico regular para controle da pressão intraocular.",
  "Déficit auditivo A/E": "Uso do aparelho auditivo se prescrito; falar de frente e pausadamente ao se comunicar; ambiente com menos ruído de fundo; avaliar risco de isolamento social associado.",
};

// Pacotes de exames: um clique acrescenta todos ao campo "2. Solicito" do Plano (conferir e ajustar conforme o caso).
const PACOTES_EXAMES_PADRAO = [
  { nome: "Check-up do idoso", itens: ["HEMOGRAMA COMPLETO","UREIA E CREATININA","SÓDIO, POTÁSSIO, CLORO, MAGNÉSIO, FÓSFORO, CÁLCIO","TGO, TGP","GLICEMIA DE JEJUM","HEMOGLOBINA GLICADA","COLESTEROL TOTAL E FRAÇÕES","TRIGLICERÍDEOS","TSH, T4 LIVRE","VITAMINA B12","VITAMINA D","SUMÁRIO DE URINA","RELAÇÃO ALBUMINA CREATININA - URINA ISOLADA"] },
  { nome: "Anemia", itens: ["HEMOGRAMA COMPLETO","RETICULÓCITOS","FERRO","FERRITINA","IST","TIBIC","VITAMINA B12","ÁCIDO FÓLICO","DHL","UREIA E CREATININA","TSH, T4 LIVRE","PCR"] },
  { nome: "Demência", itens: ["HEMOGRAMA COMPLETO","UREIA E CREATININA","SÓDIO, POTÁSSIO, CLORO, MAGNÉSIO, FÓSFORO, CÁLCIO","TGO, TGP","GLICEMIA DE JEJUM","TSH, T4 LIVRE","VITAMINA B12","ÁCIDO FÓLICO","VITAMINA D","VDRL","ANTI-HIV","RNM crânio s/c"] },
  { nome: "Fragilidade / sarcopenia", itens: ["HEMOGRAMA COMPLETO","UREIA E CREATININA","PROTEÍNA TOTAL E FRAÇÕES","VITAMINA D","TSH, T4 LIVRE","VITAMINA B12","DMO (Densitometria mineral óssea)"] },
];

// Lista de medicações comuns na geriatria, só para autocompletar o NOME/apresentação ao digitar (o esquema de horários é digitado por você).
const MEDICACOES_COMUNS = [
  "Losartana 50 mg","Losartana 25 mg","Enalapril 10 mg","Captopril 25 mg","Valsartana 80 mg","Olmesartana 20 mg","Anlodipino 5 mg","Anlodipino 10 mg","Nifedipino retard 20 mg",
  "Hidroclorotiazida 25 mg","Clortalidona 12,5 mg","Indapamida 1,5 mg","Furosemida 40 mg","Espironolactona 25 mg","Atenolol 50 mg","Metoprolol succinato 50 mg","Carvedilol 6,25 mg","Bisoprolol 2,5 mg",
  "Sacubitril/Valsartana 49/51 mg","Dapagliflozina 10 mg","Empagliflozina 10 mg","Digoxina 0,25 mg","Amiodarona 200 mg",
  "Metformina 500 mg","Metformina XR 500 mg","Glicazida MR 30 mg","Linagliptina 5 mg","Vildagliptina 50 mg","Sitagliptina 100 mg","Insulina glargina","Insulina NPH",
  "AAS 100 mg","Clopidogrel 75 mg","Rivaroxabana 20 mg","Rivaroxabana 15 mg","Apixabana 5 mg","Apixabana 2,5 mg","Varfarina 5 mg",
  "Sinvastatina 20 mg","Sinvastatina 40 mg","Atorvastatina 20 mg","Atorvastatina 40 mg","Rosuvastatina 10 mg","Rosuvastatina 20 mg","Ezetimiba 10 mg",
  "Omeprazol 20 mg","Pantoprazol 40 mg","Levotiroxina 25 mcg","Levotiroxina 50 mcg","Levotiroxina 75 mcg","Levotiroxina 100 mcg",
  "Alendronato 70 mg","Colecalciferol 7.000 UI","Colecalciferol 50.000 UI","Carbonato de cálcio 500 mg","Sulfato ferroso 40 mg","Ácido fólico 5 mg","Vitamina B12 1.000 mcg","Prednisona 20 mg",
  "Sertralina 50 mg","Escitalopram 10 mg","Citalopram 20 mg","Mirtazapina 15 mg","Venlafaxina 75 mg","Duloxetina 30 mg","Trazodona 50 mg",
  "Quetiapina 25 mg","Risperidona 0,5 mg","Haloperidol 1 mg","Donepezila 5 mg","Donepezila 10 mg","Rivastigmina adesivo 9 mg","Memantina 10 mg","Galantamina 8 mg",
  "Levodopa/Benserazida 100/25 mg","Pramipexol 0,25 mg","Gabapentina 300 mg","Pregabalina 75 mg","Clonazepam 0,5 mg","Melatonina 3 mg",
  "Tansulosina 0,4 mg","Finasterida 5 mg","Dutasterida 0,5 mg","Mirabegrona 50 mg",
  "Dipirona 500 mg","Paracetamol 750 mg","Tramadol 50 mg","Ondansetrona 4 mg","Lactulose 667 mg/mL","Polietilenoglicol 4000 (Muvinlax)",
];

const PREVENCAO_ESPECIFICA = {
  "HAS": ["MAPA 24h","ECG","ECOTT (se HVE ou IC)","BNP (se suspeita de IC)","Polissonografia (se suspeita de SAOS)"],
  "DM2": ["Fundoscopia (anual)","ECG","Exame dos pés (toda consulta)","Microalbuminúria / RAC urinária"],
  "Dislipidemia": ["ECG"],
  "Obesidade": ["USG de abdome total","Elastografia hepática (se FIB-4 ≥ 1,3)"],
  "Esteatose hepática": ["USG de abdome total","Elastografia hepática (se FIB-4 ≥ 1,3)","FIB-4"],
  "DHC": ["USG de abdome total (6/6 meses)","AFP (6/6 meses)","Elastografia hepática","EDA"],
  "DRC": ["USG de rins e vias urinárias com resíduo pós-miccional","Microalbuminúria / RAC urinária","PSA total e livre (se homem)"],
  "DAC": ["ECG","ECOTT","Teste ergométrico (ou cintilografia miocárdica se incapacidade para esforço)"],
  "IC": ["ECG","ECOTT","BNP / NT-proBNP","RX de tórax PA e perfil"],
  "FA": ["ECG","Holter 24h","ECOTT"],
  "AVC": ["ECG","Holter 24h","ECOTT","USG Doppler de artérias carótidas e vertebrais","TC ou RNM de crânio s/ contraste"],
  "DPOC": ["Espirometria com prova broncodilatadora","RX de tórax PA e perfil","TC de tórax s/ contraste (se suspeita de enfisema ou neoplasia)"],
  "Asma": ["Espirometria com prova broncodilatadora","RX de tórax PA e perfil"],
  "HPB": ["USG de rins e vias urinárias com resíduo pós-miccional","PSA total e livre (se homem)","Urofluxometria"],
  "Incontinência urinária": ["USG de rins e vias urinárias com resíduo pós-miccional","Urocultura","Urofluxometria"],
  "DRGE": ["EDA (se sintomas de alarme ou > 5 anos de sintomas)"],
  "Constipação crônica": ["Colonoscopia (se > 45 anos sem rastreio prévio)"],
  "Osteoporose": ["Densitometria mineral óssea (a cada 1–2 anos)","RX de coluna (se dor ou suspeita de fratura)"],
  "Osteoartrose": ["RX das articulações acometidas","USG articular (se derrame articular)"],
  "Hipotireoidismo": ["TSH e T4 livre (a cada 6–12 meses ou após ajuste de dose)","ECG"],
  "Insônia": ["Polissonografia (se suspeita de SAOS ou SPI)"],
  "Síndrome demencial": ["RNM de crânio s/ contraste"],
  "Doença de Alzheimer": ["RNM de crânio s/ contraste"],
  "Doença de Parkinson": ["RNM de crânio s/ contraste"],
  "Insuficiência venosa crônica": ["USG Doppler venoso de MMII"],
  "DAOP": ["USG Doppler arterial de MMII","ITB (índice tornozelo-braquial)","ECG"],
  "Catarata": ["Avaliação oftalmológica anual"],
  "Glaucoma": ["Avaliação oftalmológica anual"],
  "Déficit auditivo A/E": ["Avaliação otorrinolaringológica anual"],
};

const VACINAS = [
  { nome: "Influenza", esquema: "Anual" },
  { nome: "COVID-19", esquema: "Reforço a cada 6 meses" },
  { nome: "Pneumocócica", esquema: "VPC20 dose única OU VPC13/15 → (≥2m) → VPP23 → (5a) → VPP23" },
  { nome: "dT / dTpa", esquema: "0-2-4 meses; reforço dTpa a cada 10 anos" },
  { nome: "Herpes-zóster (VZR)", esquema: "2 doses (0-2 meses)" },
  { nome: "VSR", esquema: "Dose única" },
  { nome: "Hepatite B", esquema: "3 doses (0-1-6 meses)" },
];

const VACINAS_DOC = ["Influenza", "COVID-19", "Pneumocócica", "dT/dTpa", "Hepatite B", "Vírus sincicial respiratório (VSR)", "Herpes-zóster (VZR recombinante)"];

const RASTREIO_GERAL = [
  { nome: "Colonoscopia", criterio: "45–75 anos (75–85 individualizar); a cada 10 anos" },
  { nome: "Pesquisa de sangue oculto nas fezes", criterio: "45–75 anos (75–85 individualizar); anual" },
  { nome: "Densitometria óssea", criterio: "Homem ≥70 / Mulher ≥65 anos; a cada 2–5 anos" },
  { nome: "Mamografia bilateral", criterio: "50–75 anos ou expectativa de vida >10 anos; bianual", sexo: "F" },
  { nome: "Citologia oncótica", criterio: "25–64 anos; a cada 3 anos (suspender com 2 exames prévios normais)", sexo: "F" },
  { nome: "PSA total e livre", criterio: "55–69 anos; a cada 2 anos", sexo: "M" },
  { nome: "TC tórax baixa dose", criterio: "Tabagista ≥20 maços-ano, cessação <15 anos, 50–80 anos; anual", requerTabagismo: true },
  { nome: "USG aorta abdominal", criterio: "Tabagista 65–75 anos; única vez", requerTabagismo: true, sexo: "M" },
];

// ============================================================
// ACB SCALE — Anticholinergic Cognitive Burden Scale (Boustani et al.)
// Escore 1 = atividade anticolinérgica leve/possível; Escore 2 = moderada;
// Escore 3 = alta/definida (maior associação com declínio cognitivo,
// especialmente com carga total ≥3). Diferente do Beers (que é binário
// "evitar/não evitar"), aqui somamos a carga cumulativa de TODAS as
// medicações em uso, já que o efeito anticolinérgico é aditivo.
// ============================================================
const ACB_SCALE = [
  // Escore 3 — atividade anticolinérgica alta/definida
  { nome: "Amitriptilina", regex: /amitriptilina/i, escore: 3 },
  { nome: "Nortriptilina", regex: /nortriptilina/i, escore: 3 },
  { nome: "Imipramina", regex: /imipramina/i, escore: 3 },
  { nome: "Clorpromazina", regex: /clorpromazina/i, escore: 3 },
  { nome: "Difenidramina", regex: /difenidramina/i, escore: 3 },
  { nome: "Hidroxizina", regex: /hidroxizina/i, escore: 3 },
  { nome: "Oxibutinina", regex: /oxibutinina/i, escore: 3 },
  { nome: "Tolterodina", regex: /tolterodina/i, escore: 3 },
  { nome: "Paroxetina", regex: /paroxetina/i, escore: 3 },
  { nome: "Prometazina", regex: /prometazina/i, escore: 3 },
  { nome: "Biperideno", regex: /biperideno/i, escore: 3 },
  { nome: "Escopolamina", regex: /escopolamina/i, escore: 3 },
  { nome: "Clozapina", regex: /clozapina/i, escore: 3 },
  { nome: "Dimenidrinato", regex: /dimenidrinato/i, escore: 3 },
  // Escore 2 — atividade anticolinérgica moderada
  { nome: "Carbamazepina", regex: /carbamazepina/i, escore: 2 },
  { nome: "Ciclobenzaprina", regex: /ciclobenzaprina/i, escore: 2 },
  { nome: "Loperamida", regex: /loperamida/i, escore: 2 },
  { nome: "Loratadina", regex: /loratadina/i, escore: 2 },
  { nome: "Prednisolona", regex: /prednisolona/i, escore: 2 },
  // Escore 1 — atividade anticolinérgica leve/possível
  { nome: "Alprazolam", regex: /alprazolam/i, escore: 1 },
  { nome: "Captopril", regex: /captopril/i, escore: 1 },
  { nome: "Cetirizina", regex: /cetirizina/i, escore: 1 },
  { nome: "Codeína", regex: /codeína/i, escore: 1 },
  { nome: "Digoxina", regex: /digoxina/i, escore: 1 },
  { nome: "Furosemida", regex: /furosemida/i, escore: 1 },
  { nome: "Haloperidol", regex: /haloperidol/i, escore: 1 },
  { nome: "Metoprolol", regex: /metoprolol/i, escore: 1 },
  { nome: "Mirtazapina", regex: /mirtazapina/i, escore: 1 },
  { nome: "Morfina", regex: /morfina/i, escore: 1 },
  { nome: "Ranitidina", regex: /ranitidina/i, escore: 1 },
  { nome: "Risperidona", regex: /risperidona/i, escore: 1 },
  { nome: "Trazodona", regex: /trazodona/i, escore: 1 },
  { nome: "Varfarina", regex: /varfarina|warfarina/i, escore: 1 },
  { nome: "Sertralina", regex: /sertralina/i, escore: 1 },
  { nome: "Quetiapina", regex: /quetiapina/i, escore: 1 },
];

function calcularCargaAnticolinergica(medicacoesTexto) {
  const textoExpandido = expandirNomesComerciais(garantirString(medicacoesTexto));
  const linhas = textoExpandido.split("\n").map(l => l.trim()).filter(Boolean);
  const encontrados = [];
  linhas.forEach(linha => {
    for (const item of ACB_SCALE) {
      if (item.regex.test(linha)) {
        encontrados.push({ nome: item.nome, escore: item.escore, linha });
        break; // evita contar a mesma linha duas vezes se casar com mais de um item
      }
    }
  });
  const total = encontrados.reduce((s, e) => s + e.escore, 0);
  const risco = total === 0 ? "Sem carga anticolinérgica identificada" : total <= 2 ? "Carga baixa" : total <= 4 ? "Carga moderada — risco de efeitos cognitivos" : "Carga ALTA — risco significativo de declínio cognitivo, quedas, delirium";
  const corRisco = total === 0 ? "success" : total <= 2 ? "info" : total <= 4 ? "warning" : "danger";
  return { total, encontrados, risco, corRisco };
}

// ============================================================
// ÍNDICE COMPOSTO DE CARGA MEDICAMENTOSA — combina ACB + nº de alertas
// Beers + nº de interações + polifarmácia num único score de 0-10,
// mais fácil de comunicar rapidamente do que checar 3 painéis separados.
// Pontuação: cada componente contribui proporcionalmente, com pesos
// baseados na força de associação com desfechos adversos em idosos.
// ============================================================
function calcularIndiceCargaMedicamentosa(medicacoesTexto) {
  const textoExpandido = expandirNomesComerciais(garantirString(medicacoesTexto));
  const linhas = textoExpandido.split("\n").map(l => l.trim()).filter(Boolean);
  const numMeds = linhas.length;

  const acb = calcularCargaAnticolinergica(medicacoesTexto);
  const numBeers = linhas.filter(l => checkBeers(l)).length;
  const interacoes = checkInteracoes(textoExpandido);
  const numInteracoes = interacoes.length;

  // Cada componente é normalizado em uma escala de 0-2.5 e somado (máx teórico ~10)
  const pontosACB = acb.total === 0 ? 0 : acb.total <= 2 ? 0.8 : acb.total <= 4 ? 1.6 : 2.5;
  const pontosBeers = numBeers === 0 ? 0 : numBeers === 1 ? 1.2 : 2.5;
  const pontosInteracoes = numInteracoes === 0 ? 0 : numInteracoes === 1 ? 1.2 : 2.5;
  const pontosPolifarmacia = numMeds < 5 ? 0 : numMeds < 10 ? 1.2 : 2.5;

  const indice = Math.round((pontosACB + pontosBeers + pontosInteracoes + pontosPolifarmacia) * 10) / 10;
  const classificacao = indice < 2.5 ? "Baixo risco" : indice < 5 ? "Risco moderado" : indice < 7.5 ? "Risco elevado" : "Risco muito elevado";
  const cor = indice < 2.5 ? "success" : indice < 5 ? "info" : indice < 7.5 ? "warning" : "danger";

  return {
    indice, classificacao, cor,
    componentes: {
      acb: { valor: acb.total, pontos: pontosACB },
      beers: { valor: numBeers, pontos: pontosBeers },
      interacoes: { valor: numInteracoes, pontos: pontosInteracoes },
      polifarmacia: { valor: numMeds, pontos: pontosPolifarmacia },
    },
  };
}

const BEERS_LIST = [
  // Anticolinérgicos — Beers 2023 (risco cognitivo, queda, constipação, retenção urinária)
  "amitriptilina","nortriptilina","imipramina","doxepina","clorpromazina","tioridazina","prometazina",
  "hidroxizina","difenidramina","dexclorfeniramina","clorfeniramina","ciproeptadina","bromfeniramina",
  "oxibutinina","solifenacina","tolterodina","darifenacina","fesoterodina","flavoxato","trospio",
  "escopolamina","atropina","ipratrópio oral","biperideno","triexifenidil",
  "meclizina","dimenidrinato",
  // Benzodiazepínicos e Z-drugs (Beers 2023: todos evitar em idosos)
  "diazepam","clonazepam","alprazolam","lorazepam","midazolam","bromazepam",
  "clobazam","clorazepato","nitrazepam","flurazepam","triazolam","quazepam",
  "zolpidem","zopiclona","eszopiclona",
  // Cardiovascular (Beers 2023)
  "amiodarona","digoxina","nifedipina","doxazosina","alfuzosina","terazosina","prazosina",
  "espironolactona","ticlopidina","dipiridamol",
  "metildopa","reserpina","guanetidina","clonidina",
  "dronedarona",
  // Hipoglicemiantes (Beers 2023: sulfonilureias de longa ação)
  "glibenclamida","clorpropamida","glipizida","tolbutamida","gliburida",
  // AINEs e analgésicos (Beers 2023: risco renal, GI, cardiovascular)
  "indometacina","cetorolaco","ibuprofeno","diclofenaco","naproxeno","piroxicam",
  "meloxicam","nimesulida","celecoxibe","ácido mefenâmico","sulindaco",
  "meperidina","pentazocina",
  // Opioides (Beers 2023: tramadol — risco de hiponatremia, convulsões, quedas)
  "tramadol",
  // Antipsicóticos (Beers 2023: evitar em demência — risco de AVC e morte)
  "olanzapina","quetiapina","risperidona","haloperidol","clorpromazina","tioridazina",
  "aripiprazol","ziprasidona","paliperidona","clozapina","amisulprida","levomepromazina",
  // Antidepressivos com alta atividade anticolinérgica (Beers 2023)
  "fluoxetina","paroxetina",
  // Relaxantes musculares (Beers 2023: anticolinérgicos, sedativos)
  "carisoprodol","ciclobenzaprina","metaxalona","metocarbamol","orfenadrina","baclofeno",
  // Antihistamínicos H2 (cimetidina — anticolinérgico; ranitidina retirada do mercado)
  "cimetidina",
  // GI (Beers 2023)
  "metoclopramida","domperidona","óleo mineral","mineral oil","hidróxido de alumínio",
  "bisacodil crônico","sena crônico",
  // Hormônios (Beers 2023)
  "estrogênio oral","testosterona oral","medroxiprogesterona oral","androgênio",
  "hormônio do crescimento","desmopressina oral",
  // Antiepilépticos sedativos
  "fenobarbital","primidona","fenitoína",
  // Outros (Beers 2023)
  "nitrofurantoína","sulfametoxazol","ticlopidina","aas","ácido acetilsalicílico",
  "cetirizina","loratadina","fexofenadina","anti-histamínico de 1ª geração",
  "pseudoefedrina","fenilefrina","descongestionante oral",
  "glicocorticoide oral crônico","prednisona crônica","dexametasona crônica",
];

// Cada interação tem grupos: a interação dispara quando há ≥1 match em cada grupo distinto.
// Isso evita falsos positivos de duas drogas do mesmo grupo.
const INTERACOES = [
  {
    grupos: [
      ["aas","ácido acetilsalicílico","aspirina"],
      ["varfarina","warfarina","acenocumarol"]
    ],
    msg: "AAS + Varfarina: risco aumentado de sangramento"
  },
  {
    grupos: [
      ["aas","ácido acetilsalicílico","aspirina"],
      ["clopidogrel","ticagrelor","prasugrel"]
    ],
    msg: "AAS + Clopidogrel/Ticagrelor: dupla antiagregação — risco de sangramento"
  },
  {
    grupos: [
      ["varfarina","warfarina","acenocumarol"],
      ["fluconazol","metronidazol","amiodarona","eritromicina","claritromicina","sulfametoxazol","ciprofloxacino","levofloxacino"]
    ],
    msg: "Varfarina + inibidor enzimático: potencialização do anticoagulante — monitorar INR"
  },
  {
    grupos: [
      ["captopril","enalapril","lisinopril","ramipril","perindopril","benazepril","quinapril","trandolapril","fosinopril"],
      ["espironolactona","eplerenona"]
    ],
    msg: "IECA + Espironolactona: risco de hipercalemia"
  },
  {
    grupos: [
      ["captopril","enalapril","lisinopril","ramipril","perindopril","losartana","valsartana","irbesartana","olmesartana","telmisartana","candesartana"],
      ["ibuprofeno","diclofenaco","naproxeno","indometacina","piroxicam","meloxicam","nimesulida","cetorolaco","celecoxibe"]
    ],
    msg: "IECA/BRA + AINE: risco de lesão renal aguda e hiperpotassemia"
  },
  {
    grupos: [
      ["metformina"],
      ["contraste iodado"]
    ],
    msg: "Metformina + Contraste iodado: risco de acidose lática — suspender 48h antes"
  },
  {
    grupos: [
      ["digoxina"],
      ["amiodarona"]
    ],
    msg: "Digoxina + Amiodarona: aumento dos níveis de digoxina — risco de toxicidade"
  },
  {
    grupos: [
      ["digoxina"],
      ["claritromicina","eritromicina","azitromicina"]
    ],
    msg: "Digoxina + Macrolídeo: aumento dos níveis de digoxina"
  },
  {
    grupos: [
      ["sinvastatina","atorvastatina","rosuvastatina","pravastatina","lovastatina"],
      ["claritromicina","eritromicina"]
    ],
    msg: "Estatina + Macrolídeo (claritromicina/eritromicina): risco de miopatia/rabdomiólise"
  },
  {
    grupos: [
      ["furosemida","hidroclorotiazida","indapamida","clortalidona","bumetanida"],
      ["ibuprofeno","diclofenaco","naproxeno","indometacina","piroxicam","meloxicam","nimesulida","cetorolaco"]
    ],
    msg: "Diurético + AINE: risco de insuficiência renal e redução do efeito diurético"
  },
  {
    grupos: [
      ["propranolol","metoprolol","atenolol","carvedilol","bisoprolol","nebivolol"],
      ["verapamil","diltiazem"]
    ],
    msg: "Betabloqueador + Verapamil/Diltiazem: risco de bloqueio AV e bradicardia grave"
  },
  {
    grupos: [
      ["fluoxetina","sertralina","paroxetina","escitalopram","citalopram","fluvoxamina"],
      ["ibuprofeno","diclofenaco","naproxeno","indometacina","piroxicam","meloxicam","nimesulida","aas","ácido acetilsalicílico","aspirina","varfarina","warfarina","acenocumarol"]
    ],
    msg: "ISRS + AINE/Anticoagulante: risco aumentado de sangramento digestivo"
  },
  {
    grupos: [
      ["morfina","codeína","tramadol","oxicodona","fentanil","meperidina","buprenorfina","hidromorfona"],
      ["diazepam","clonazepam","alprazolam","lorazepam","midazolam","bromazepam","nitrazepam","zolpidem","zopiclona"]
    ],
    msg: "Opioide + Benzodiazepínico/Z-drug: risco de depressão respiratória grave"
  },
  {
    grupos: [
      ["metoclopramida","haloperidol","risperidona","olanzapina","quetiapina","clorpromazina"],
      ["levodopa","pramipexol","ropinirol","rotigotina"]
    ],
    msg: "Antiemético/Antipsicótico + Antiparkinsônico: antagonismo farmacológico"
  },
  {
    grupos: [
      ["lítio"],
      ["captopril","enalapril","lisinopril","ramipril","losartana","valsartana","ibuprofeno","diclofenaco","naproxeno","furosemida","hidroclorotiazida","indapamida"]
    ],
    msg: "Lítio + IECA/BRA/AINE/Diurético: risco de toxicidade por lítio"
  },
  {
    grupos: [
      ["sildenafila","tadalafila","vardenafila","avanafila"],
      ["nitroglicerina","isossorbida","mononitrato","dinitrato","nitrato"]
    ],
    msg: "Inibidor de PDE5 + Nitrato: risco de hipotensão grave"
  },
  {
    grupos: [
      ["levotiroxina"],
      ["omeprazol","pantoprazol","lansoprazol","rabeprazol","esomeprazol","dexlansoprazol"]
    ],
    msg: "Levotiroxina + IBP: redução da absorção — administrar com 30-60 min de intervalo"
  },
  {
    grupos: [
      ["levotiroxina"],
      ["carbonato de cálcio","cálcio","sulfato ferroso","ferro"]
    ],
    msg: "Levotiroxina + Cálcio/Ferro: redução da absorção — administrar com 4h de intervalo"
  },
  {
    grupos: [
      ["ciprofloxacino","levofloxacino","moxifloxacino"],
      ["amiodarona","haloperidol","azitromicina","claritromicina","ondansetrona","metadona"]
    ],
    msg: "Fluorquinolona + Fármaco que prolonga QT: risco de Torsades de Pointes"
  },
  {
    grupos: [
      ["aas","ácido acetilsalicílico","aspirina","ibuprofeno","diclofenaco","naproxeno","indometacina","piroxicam","meloxicam","nimesulida"],
      ["varfarina","warfarina","acenocumarol","rivaroxabana","apixabana","dabigatrana","edoxabana"]
    ],
    msg: "AINE + Anticoagulante oral: risco elevado de sangramento — evitar combinação"
  },
  {
    grupos: [
      ["captopril","enalapril","lisinopril","ramipril","perindopril","benazepril","quinapril","trandolapril","fosinopril"],
      ["losartana","valsartana","irbesartana","olmesartana","telmisartana","candesartana"]
    ],
    msg: "IECA + BRA (duplo bloqueio): risco de hipercalemia, hipotensão e IRA — contraindicado"
  },
  {
    grupos: [
      ["metformina"],
      ["álcool","etanol"]
    ],
    msg: "Metformina + Álcool: risco de acidose lática — orientar abstinência"
  },
  {
    grupos: [
      ["tramadol"],
      ["fluoxetina","sertralina","paroxetina","escitalopram","citalopram","fluvoxamina","venlafaxina","duloxetina"]
    ],
    msg: "Tramadol + ISRS/IRSN: risco de síndrome serotonérgica — evitar combinação"
  },
  {
    grupos: [
      ["tramadol"],
      ["diazepam","clonazepam","alprazolam","lorazepam","midazolam","bromazepam","zolpidem","zopiclona","morfina","codeína","oxicodona"]
    ],
    msg: "Tramadol + BZD/Opioide: depressão do SNC — risco de sedação excessiva e quedas"
  },
  {
    grupos: [
      ["metronidazol","tinidazol"],
      ["álcool","etanol"]
    ],
    msg: "Metronidazol + Álcool: reação dissulfiram-símile — náusea, rubor, taquicardia"
  },
  {
    grupos: [
      ["varfarina","warfarina","acenocumarol"],
      ["aas","ácido acetilsalicílico","clopidogrel","ticagrelor","prasugrel"]
    ],
    msg: "Anticoagulante oral + Antiplaquetário: risco muito elevado de sangramento — evitar sem indicação precisa"
  },
  {
    grupos: [
      ["rivaroxabana","apixabana","dabigatrana","edoxabana"],
      ["fluconazol","cetoconazol","itraconazol"]
    ],
    msg: "DOAC + Antifúngico azólico: inibição de CYP3A4/P-gp — aumento dos níveis do anticoagulante"
  },
  {
    grupos: [
      ["captopril","enalapril","lisinopril","ramipril","perindopril","losartana","valsartana","irbesartana","olmesartana","telmisartana","candesartana"],
      ["suplemento de potássio","cloreto de potássio","gluconato de potássio"]
    ],
    msg: "IECA/BRA + Suplemento de potássio: risco de hipercalemia — monitorar"
  },
  {
    grupos: [
      ["alendronato","risedronato","ibandronato","zoledronato","ácido zoledrônico"],
      ["ibuprofeno","diclofenaco","naproxeno","indometacina","piroxicam","meloxicam","nimesulida","cetorolaco"]
    ],
    msg: "Bisfosfonato + AINE: risco de úlcera esofágica e gástrica — evitar; usar IBP se necessário"
  },
  {
    grupos: [
      ["sinvastatina","lovastatina"],
      ["amiodarona","fluconazol","cetoconazol","itraconazol","claritromicina","eritromicina","ciclosporina"]
    ],
    msg: "Sinvastatina/Lovastatina + Inibidor CYP3A4: risco de miopatia/rabdomiólise — preferir rosuvastatina ou pravastatina"
  },
  {
    grupos: [
      ["sertralina","escitalopram","citalopram","fluoxetina","paroxetina"],
      ["ondansetrona","domperidona","haloperidol","amiodarona","azitromicina","claritromicina"]
    ],
    msg: "ISRS + Fármaco que prolonga QT: risco de Torsades de Pointes — evitar citalopram/escitalopram com ondansetrona"
  },
  {
    grupos: [
      ["fenitoína"],
      ["fluconazol","omeprazol","pantoprazol","lansoprazol","amiodarona","metronidazol"]
    ],
    msg: "Fenitoína + Inibidor enzimático: aumento dos níveis de fenitoína — risco de toxicidade (ataxia, nistagmo)"
  },
  {
    grupos: [
      ["ciclosporina","tacrolimus"],
      ["ibuprofeno","diclofenaco","naproxeno","indometacina","piroxicam","meloxicam","nimesulida","cetorolaco"]
    ],
    msg: "Imunossupressor + AINE: risco de nefrotoxicidade grave — contraindicado"
  },
  {
    grupos: [
      ["carbonato de cálcio","citrato de cálcio","gluconato de cálcio"],
      ["levotiroxina"]
    ],
    msg: "Cálcio + Levotiroxina: redução da absorção de T4 — administrar com ≥ 4h de intervalo"
  },
  {
    grupos: [
      ["fluoxetina","paroxetina"],
      ["tamoxifeno"]
    ],
    msg: "Fluoxetina/Paroxetina + Tamoxifeno: inibição do CYP2D6 — redução da eficácia do tamoxifeno"
  },
  {
    grupos: [
      ["metformina","sitagliptina","alogliptina","linagliptina","saxagliptina","vildagliptina","dapagliflozina","empagliflozina","canagliflozina"],
      ["corticoide","prednisona","prednisolona","dexametasona","metilprednisolona","hidrocortisona"]
    ],
    msg: "Hipoglicemiante + Corticoide: hiperglicemia induzida por corticoide — monitorar glicemia, ajustar dose"
  },
  {
    grupos: [
      ["alendronato","risedronato","ibandronato"],
      ["cálcio","carbonato de cálcio","citrato de cálcio"]
    ],
    msg: "Bisfosfonato + Cálcio oral: redução da absorção — tomar bisfosfonato em jejum, cálcio em outro horário (≥2h de intervalo)"
  },
  {
    grupos: [
      ["amiodarona"],
      ["varfarina","warfarina","acenocumarol"]
    ],
    msg: "Amiodarona + Anticoagulante oral: potencialização do efeito anticoagulante — reduzir dose da varfarina em 30–50%, monitorar INR semanalmente"
  },
  {
    grupos: [
      ["fenitoína","carbamazepina","fenobarbital","primidona"],
      ["varfarina","warfarina","acenocumarol","rivaroxabana","apixabana"]
    ],
    msg: "Antiepiléptico indutor + Anticoagulante: indução enzimática pode reduzir nível do anticoagulante — monitorar INR/nível plasmático"
  },
  {
    grupos: [
      ["carbonato de lítio","lítio"],
      ["ibuprofeno","diclofenaco","naproxeno","indometacina","piroxicam","meloxicam","nimesulida","cetorolaco","celecoxibe"]
    ],
    msg: "Lítio + AINE: aumento dos níveis séricos de lítio — risco de toxicidade (tremor, ataxia, confusão)"
  },
  {
    grupos: [
      ["carbonato de lítio","lítio"],
      ["furosemida","hidroclorotiazida","indapamida","clortalidona"]
    ],
    msg: "Lítio + Diurético: redução da excreção renal de lítio — risco de toxicidade; monitorar litemias"
  },
  {
    grupos: [
      ["claritromicina","eritromicina"],
      ["carbamazepina"]
    ],
    msg: "Macrolídeo + Carbamazepina: aumento dos níveis de carbamazepina — risco de toxicidade (diplopia, ataxia, confusão)"
  },
  {
    grupos: [
      ["varfarina","warfarina","acenocumarol"],
      ["amoxicilina","ampicilina","ciprofloxacino","levofloxacino","metronidazol","sulfametoxazol","claritromicina","eritromicina"]
    ],
    msg: "Varfarina + Antibiótico: alteração da flora intestinal pode aumentar o efeito anticoagulante — monitorar INR após início"
  },
  {
    grupos: [
      ["insulina nph","insulina regular","insulina glargina","insulina degludeca","insulina detemir","insulina lispro","insulina asparte","insulina glulisina"],
      ["propranolol","metoprolol","atenolol","carvedilol","bisoprolol"]
    ],
    msg: "Insulina + Betabloqueador: mascaramento dos sintomas adrenérgicos de hipoglicemia (taquicardia, tremor) — sudorese persiste como sinal"
  },
  {
    grupos: [
      ["rivaroxabana","apixabana","dabigatrana","edoxabana"],
      ["claritromicina","eritromicina","amiodarona","verapamil","dronedarona"]
    ],
    msg: "DOAC + Inibidor de P-gp: aumento dos níveis do anticoagulante — monitorar sinais de sangramento; considerar redução de dose"
  },
  {
    grupos: [
      ["metoclopramida","domperidona"],
      ["haloperidol","risperidona","clorpromazina","tioridazina","levomepromazina"]
    ],
    msg: "Metoclopramida/Domperidona + Antipsicótico: risco aumentado de efeitos extrapiramidais e prolongamento do QT"
  },
  {
    grupos: [
      ["tamsulosina","silodosina","alfuzosina","doxazosina","terazosina"],
      ["sildenafila","tadalafila","vardenafila","avanafila"]
    ],
    msg: "Alfa-bloqueador + iPDE5: hipotensão grave — especialmente com doxazosina; preferir tadalafila com cautela e iniciar em dose baixa"
  },
  {
    grupos: [
      ["sulfametoxazol","trimetoprima"],
      ["varfarina","warfarina","acenocumarol"]
    ],
    msg: "SMX-TMP + Varfarina: potente inibidor do CYP2C9 — aumento significativo do INR; reduzir dose de varfarina em 25–50%"
  },
  {
    grupos: [
      ["sulfametoxazol","trimetoprima"],
      ["captopril","enalapril","lisinopril","ramipril","losartana","valsartana","irbesartana","espironolactona"]
    ],
    msg: "SMX-TMP + IECA/BRA/Espironolactona: risco de hipercalemia — SMX-TMP bloqueia excreção renal de potássio"
  },
  {
    grupos: [
      ["alopurinol"],
      ["azatioprina","mercaptopurina"]
    ],
    msg: "Alopurinol + Azatioprina/Mercaptopurina: inibição do metabolismo → toxicidade grave — reduzir dose da azatioprina em 75%"
  },
  {
    grupos: [
      ["colchicina"],
      ["claritromicina","eritromicina","cetoconazol","itraconazol","fluconazol"]
    ],
    msg: "Colchicina + Inibidor CYP3A4/P-gp: aumento dos níveis de colchicina → risco de miopatia e toxicidade grave — evitar combinação"
  },
  // Fitoterápicos e suplementos comuns
  {
    grupos: [
      ["erva de são joão","erva-de-são-joão","hypericum","hipérico"],
      ["fluoxetina","sertralina","paroxetina","escitalopram","citalopram","fluvoxamina","venlafaxina","duloxetina","trazodona"]
    ],
    msg: "Erva de São João + Antidepressivo (ISRS/IRSN): risco de síndrome serotonérgica — combinação deve ser evitada"
  },
  {
    grupos: [
      ["erva de são joão","erva-de-são-joão","hypericum","hipérico"],
      ["varfarina","warfarina","acenocumarol","rivaroxabana","apixabana","dabigatrana","digoxina"]
    ],
    msg: "Erva de São João + Anticoagulante/Digoxina: indutor enzimático potente — reduz eficácia do anticoagulante/digoxina, risco de sub-dosagem"
  },
  {
    grupos: [
      ["ginkgo biloba","ginkgo"],
      ["aas","ácido acetilsalicílico","aspirina","clopidogrel","varfarina","warfarina","rivaroxabana","apixabana","dabigatrana"]
    ],
    msg: "Ginkgo biloba + Anticoagulante/Antiplaquetário: efeito antiplaquetário adicional do ginkgo — risco aumentado de sangramento"
  },
  {
    grupos: [
      ["alho","allium sativum","alho em cápsula"],
      ["varfarina","warfarina","aas","clopidogrel","rivaroxabana","apixabana"]
    ],
    msg: "Alho (suplemento) + Anticoagulante/Antiplaquetário: efeito antiplaquetário do alho — risco de sangramento com uso concomitante em altas doses"
  },
  {
    grupos: [
      ["ginseng","panax ginseng"],
      ["varfarina","warfarina"]
    ],
    msg: "Ginseng + Varfarina: pode reduzir o INR (efeito variável) — monitorar coagulação de perto se uso concomitante"
  },
  {
    grupos: [
      ["ginseng","panax ginseng"],
      ["fluoxetina","sertralina","paroxetina","escitalopram","citalopram"]
    ],
    msg: "Ginseng + ISRS: relatos de sintomas maníacos/euforia — cautela na combinação"
  },
  {
    grupos: [
      ["camomila","chamomilla","matricaria"],
      ["varfarina","warfarina","aas","clopidogrel"]
    ],
    msg: "Camomila (uso regular/concentrado) + Anticoagulante: contém cumarinas naturais — pode potencializar efeito anticoagulante"
  },
  {
    grupos: [
      ["valeriana"],
      ["diazepam","clonazepam","alprazolam","lorazepam","midazolam","zolpidem","zopiclona"]
    ],
    msg: "Valeriana + Benzodiazepínico/Z-drug: potencialização do efeito sedativo — risco aumentado de sonolência excessiva e quedas"
  },
  {
    grupos: [
      ["melatonina"],
      ["diazepam","clonazepam","alprazolam","lorazepam","midazolam","zolpidem","zopiclona","trazodona","mirtazapina"]
    ],
    msg: "Melatonina + Sedativo/Hipnótico: efeito sedativo aditivo — ajustar horários e monitorar sonolência diurna"
  },
  {
    grupos: [
      ["cálcio","carbonato de cálcio","citrato de cálcio"],
      ["ciprofloxacino","levofloxacino","moxifloxacino","doxiciclina","tetraciclina"]
    ],
    msg: "Cálcio (suplemento) + Fluorquinolona/Tetraciclina: quelação reduz absorção do antibiótico — espaçar 2h antes ou 6h depois do cálcio"
  },
  {
    grupos: [
      ["ferro","sulfato ferroso","gluconato ferroso"],
      ["levotiroxina"]
    ],
    msg: "Ferro (suplemento) + Levotiroxina: reduz absorção do hormônio tireoidiano — espaçar ao menos 4h entre as doses"
  },
  {
    grupos: [
      ["óleo de peixe","ômega 3","omega-3","óleo de peixe (ômega-3)"],
      ["varfarina","warfarina","aas","clopidogrel","rivaroxabana","apixabana"]
    ],
    msg: "Ômega-3 em altas doses + Anticoagulante/Antiplaquetário: leve efeito antiplaquetário adicional — monitorar sinais de sangramento"
  },
];

function checkBeers(nomeMedicacao) {
  if (!nomeMedicacao) return null;
  const lower = nomeMedicacao.toLowerCase();
  // Busca palavra inteira ou início de palavra para evitar falsos positivos
  const found = BEERS_LIST.find(b => {
    const regex = new RegExp(`(^|\\s|,|;|\\+|-)${b.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}`, 'i');
    return regex.test(lower);
  });
  return found || null;
}

function checkInteracoes(texto) {
  if (!texto) return [];
  const lower = texto.toLowerCase();
  const alerts = [];
  INTERACOES.forEach(({ grupos, msg }) => {
    const todosGruposPresentes = grupos.every(grupo =>
      grupo.some(drug => {
        const regex = new RegExp(`(^|\\s|,|;|\\+|-|\\()${drug.replace(/[.*+?^${}()|[\\]\\\\]/g, '\\\\$&')}(?![a-zà-öø-ÿ])`, 'i');
        return regex.test(lower);
      })
    );
    if (todosGruposPresentes) alerts.push(msg);
  });
  return alerts;
}

// ============================================================
// VERIFICAÇÃO DE DOSE MÁXIMA DIÁRIA
// ============================================================
// Extrai dose e frequência de uma linha de medicação e estima dose diária total
function extrairDoseDiaria(linha, doseUnitariaMg) {
  const lower = linha.toLowerCase();
  // Busca padrão "1-1-1", "1-0-1" etc (posologia manhã-tarde-noite)
  const mPosologia = linha.match(/(\d+(?:[,.]?\d*)?)\s*[-x]\s*(\d+(?:[,.]?\d*)?)\s*[-x]\s*(\d+(?:[,.]?\d*)?)/);
  if (mPosologia) {
    const total = parseFloat(mPosologia[1].replace(",",".")) + parseFloat(mPosologia[2].replace(",",".")) + parseFloat(mPosologia[3].replace(",","."));
    return total * doseUnitariaMg;
  }
  // Busca "Xx/dia" ou "X vezes ao dia"
  const mVezes = lower.match(/(\d+)\s*(?:x|vezes)\s*(?:ao dia|\/dia|dia)/);
  if (mVezes) {
    return parseInt(mVezes[1]) * doseUnitariaMg;
  }
  // Busca "de Xh em Xh" e calcula vezes/dia
  const mIntervalo = lower.match(/de\s*(\d+)\s*(?:em|\/)\s*(\d+)\s*h/);
  if (mIntervalo) {
    const intervalo = parseInt(mIntervalo[2]) || parseInt(mIntervalo[1]);
    if (intervalo > 0) return Math.round(24 / intervalo) * doseUnitariaMg;
  }
  // Padrão "se dor" / "se necessário" — não soma à dose fixa diária, mas alerta com dose unitária
  if (/se\s*(dor|necess[aá]rio|febre)/i.test(lower)) {
    return null; // não computa automaticamente, é uso eventual
  }
  return null; // não foi possível determinar
}

const DOSES_MAXIMAS_DIARIAS = [
  { nome: "Paracetamol", regex: /paracetamol|acetaminofeno/i, doseUnitariaMg: null, maxMg: 3000, maxMgIdoso: 3000, obs: "Reduzir para 2g/dia se hepatopatia ou etilismo" },
  { nome: "Dipirona", regex: /dipirona|metamizol/i, doseUnitariaMg: 500, maxMg: 4000, maxMgIdoso: 3000, obs: "" },
  { nome: "Tramadol", regex: /tramadol/i, doseUnitariaMg: 50, maxMg: 400, maxMgIdoso: 300, obs: "Reduzir dose em idosos e DRC" },
  { nome: "Ibuprofeno", regex: /ibuprofeno/i, doseUnitariaMg: 400, maxMg: 3200, maxMgIdoso: 1200, obs: "Evitar doses altas prolongadas em idosos — risco GI/renal/cardiovascular" },
  { nome: "Diclofenaco", regex: /diclofenaco/i, doseUnitariaMg: 50, maxMg: 150, maxMgIdoso: 100, obs: "Preferir menor dose eficaz pelo menor tempo" },
  { nome: "Amitriptilina", regex: /amitriptilina/i, doseUnitariaMg: 25, maxMg: 300, maxMgIdoso: 75, obs: "Doses altas raramente indicadas em idosos — Beers 2023" },
  { nome: "Sertralina", regex: /sertralina/i, doseUnitariaMg: 50, maxMg: 200, maxMgIdoso: 200, obs: "" },
  { nome: "Metformina", regex: /metformina/i, doseUnitariaMg: 500, maxMg: 2550, maxMgIdoso: 2000, obs: "Ajustar por TFG" },
  { nome: "Losartana", regex: /losartana/i, doseUnitariaMg: 50, maxMg: 100, maxMgIdoso: 100, obs: "" },
  { nome: "Omeprazol", regex: /omeprazol/i, doseUnitariaMg: 20, maxMg: 40, maxMgIdoso: 40, obs: "" },
  { nome: "Sinvastatina", regex: /sinvastatina/i, doseUnitariaMg: 20, maxMg: 40, maxMgIdoso: 40, obs: "Dose > 40mg tem risco aumentado de miopatia — evitar" },
  { nome: "Gabapentina", regex: /gabapentina/i, doseUnitariaMg: 300, maxMg: 3600, maxMgIdoso: 1800, obs: "Ajustar por TFG — risco de sedação e queda em doses altas" },
  { nome: "Pregabalina", regex: /pregabalina/i, doseUnitariaMg: 75, maxMg: 600, maxMgIdoso: 300, obs: "Ajustar por TFG — risco de sedação, edema e queda" },
  { nome: "Quetiapina", regex: /quetiapina/i, doseUnitariaMg: 25, maxMg: 800, maxMgIdoso: 200, obs: "Doses baixas (25-100mg) para uso geriátrico — doses altas raramente indicadas fora de psicose" },
  { nome: "Risperidona", regex: /risperidona/i, doseUnitariaMg: 1, maxMg: 16, maxMgIdoso: 2, obs: "Beers 2023 — evitar em demência; se necessário, dose mínima eficaz" },
  { nome: "Haloperidol", regex: /haloperidol/i, doseUnitariaMg: 1, maxMg: 100, maxMgIdoso: 3, obs: "Risco de EPS e prolongamento de QT — dose mínima em idosos" },
  { nome: "Mirtazapina", regex: /mirtazapina/i, doseUnitariaMg: 15, maxMg: 45, maxMgIdoso: 45, obs: "" },
  { nome: "Escitalopram", regex: /escitalopram/i, doseUnitariaMg: 10, maxMg: 20, maxMgIdoso: 10, obs: "Máximo 10mg/dia em idosos — risco de prolongamento de QT (FDA)" },
  { nome: "Citalopram", regex: /(?<!es)citalopram/i, doseUnitariaMg: 20, maxMg: 40, maxMgIdoso: 20, obs: "Máximo 20mg/dia em idosos — risco de prolongamento de QT (FDA)" },
  { nome: "Zolpidem", regex: /zolpidem/i, doseUnitariaMg: 10, maxMg: 10, maxMgIdoso: 5, obs: "Beers 2023 — evitar; se necessário, máximo 5mg" },
  { nome: "Clonazepam", regex: /clonazepam/i, doseUnitariaMg: 0.5, maxMg: 4, maxMgIdoso: 1, obs: "Beers 2023 — evitar; risco de queda, sedação, dependência" },
  { nome: "Alprazolam", regex: /alprazolam/i, doseUnitariaMg: 0.25, maxMg: 4, maxMgIdoso: 1, obs: "Beers 2023 — evitar; risco de queda e dependência" },
  { nome: "Digoxina", regex: /digoxina/i, doseUnitariaMg: 0.125, maxMg: 0.25, maxMgIdoso: 0.125, obs: "Janela terapêutica estreita — ajustar por TFG, monitorar nível sérico" },
  { nome: "Prednisona", regex: /prednisona/i, doseUnitariaMg: 5, maxMg: 60, maxMgIdoso: 20, obs: "Doses prolongadas > 5-7,5mg/dia aumentam risco de osteoporose e outros efeitos — usar menor dose eficaz" },
  { nome: "Furosemida", regex: /furosemida/i, doseUnitariaMg: 40, maxMg: 600, maxMgIdoso: 160, obs: "Doses altas aumentam risco de distúrbio eletrolítico e lesão renal" },
  { nome: "Colchicina", regex: /colchicina/i, doseUnitariaMg: 0.5, maxMg: 1.8, maxMgIdoso: 1, obs: "Ajustar por TFG — toxicidade neuromuscular em idosos" },
];

// ============================================================
// START — Screening Tool to Alert to Right Treatment (critérios europeus,
// complementares ao STOPP/Beers). Diferente dos alertas de "gap terapêutico"
// já existentes em outras telas (que cobrem FA/Osteoporose/DAC/Hipotireoidismo
// isoladamente), esta função centraliza um conjunto mais amplo de omissões
// terapêuticas potenciais com base nas comorbidades ativas — sinaliza o que
// PODE estar faltando, não substitui julgamento clínico sobre risco-benefício.
// ============================================================
function verificarOmissoesSTART(consulta, patient) {
  const meds = expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase();
  const prob = consulta.problemas || {};
  const idade = calcIdade(patient?.ident?.dn);
  const omissoes = [];

  function temMed(regex) { return regex.test(meds); }

  if (prob["FA"] && !temMed(/varfarina|warfarina|acenocumarol|rivaroxabana|apixabana|dabigatrana|edoxabana/)) {
    omissoes.push({ comorbidade: "FA", texto: "Anticoagulante oral (avaliar CHA₂DS₂-VASc e risco de sangramento antes de indicar)" });
  }
  if ((prob["DAC"] || prob["AVC"]) && !temMed(/\baas\b|ácido acetilsalicílico|aspirina|clopidogrel/)) {
    omissoes.push({ comorbidade: prob["DAC"] ? "DAC" : "AVC", texto: "Antiagregante plaquetário (AAS ou clopidogrel), salvo contraindicação" });
  }
  if (prob["IC"] && !temMed(/captopril|enalapril|lisinopril|ramipril|perindopril|losartana|valsartana|telmisartana/)) {
    omissoes.push({ comorbidade: "IC", texto: "IECA/BRA (redução de mortalidade em IC com fração de ejeção reduzida)" });
  }
  if (prob["IC"] && !temMed(/carvedilol|bisoprolol|metoprolol/)) {
    omissoes.push({ comorbidade: "IC", texto: "Betabloqueador (carvedilol/bisoprolol/metoprolol) — benefício de mortalidade em IC" });
  }
  if (prob["Osteoporose"] && !temMed(/alendronato|risedronato|zoledrônico|denosumabe|raloxifeno/)) {
    omissoes.push({ comorbidade: "Osteoporose", texto: "Terapia antirreabsortiva (bifosfonato ou denosumabe)" });
  }
  if (prob["Osteoporose"] && !temMed(/cálcio|carbonato de cálcio|colecalciferol|vitamina d/)) {
    omissoes.push({ comorbidade: "Osteoporose", texto: "Suplementação de cálcio/vitamina D" });
  }
  if (prob["Hipotireoidismo"] && !temMed(/levotiroxina/)) {
    omissoes.push({ comorbidade: "Hipotireoidismo", texto: "Levotiroxina" });
  }
  if (prob["DM2"] && !temMed(/metformina|glibenclamida|gliclazida|dapagliflozina|empagliflozina|sitagliptina|insulina/)) {
    omissoes.push({ comorbidade: "DM2", texto: "Terapia hipoglicemiante — verificar se HbA1c está fora da meta sem tratamento" });
  }
  if (prob["DPOC"] && !temMed(/salbutamol|formoterol|salmeterol|tiotrópio|budesonida|beclometasona|fluticasona/)) {
    omissoes.push({ comorbidade: "DPOC", texto: "Broncodilatador de longa duração (LABA/LAMA) ou corticoide inalatório, conforme estágio" });
  }
  if (prob["Transtorno depressivo"] && !temMed(/fluoxetina|sertralina|escitalopram|citalopram|paroxetina|venlafaxina|duloxetina|mirtazapina|amitriptilina/)) {
    omissoes.push({ comorbidade: "Transtorno depressivo", texto: "Antidepressivo, salvo se em remissão sustentada sem indicação de manutenção" });
  }
  if (prob["DAOP"] && !temMed(/\baas\b|ácido acetilsalicílico|aspirina|clopidogrel|sinvastatina|atorvastatina|rosuvastatina/)) {
    omissoes.push({ comorbidade: "DAOP", texto: "Antiagregante + estatina (redução de eventos cardiovasculares)" });
  }
  if ((prob["DAC"] || prob["AVC"] || prob["DAOP"]) && !temMed(/sinvastatina|atorvastatina|rosuvastatina|pravastatina/)) {
    omissoes.push({ comorbidade: "Doença aterosclerótica", texto: "Estatina (prevenção secundária)" });
  }

  return omissoes;
}

// ============================================================
// AJUSTE RENAL POR TFG — cruza a TFG (calculada por CKD-EPI ou extraída
// dos labs) com a lista de medicações em uso, sinalizando quais precisam
// de ajuste de dose ou estão contraindicadas conforme a faixa de função
// renal. Pontos de corte de referência (não exaustivo — checar bula/
// protocolo institucional para casos limítrofes).
// ============================================================
const AJUSTE_RENAL = [
  { nome: "Metformina", regex: /metformina/i, regras: [
    { tfgMax: 30, msg: "Metformina CONTRAINDICADA com TFG < 30 mL/min — suspender" },
    { tfgMax: 45, msg: "Metformina: reduzir dose e monitorar com TFG 30–45 mL/min; não iniciar novo tratamento" },
  ]},
  { nome: "Dabigatrana", regex: /dabigatrana/i, regras: [
    { tfgMax: 30, msg: "Dabigatrana CONTRAINDICADA com TFG < 30 mL/min — considerar trocar por anticoagulante com menor eliminação renal" },
    { tfgMax: 50, msg: "Dabigatrana: considerar redução de dose (110mg 2x/dia) com TFG 30–50 mL/min" },
  ]},
  { nome: "Rivaroxabana", regex: /rivaroxabana/i, regras: [
    { tfgMax: 15, msg: "Rivaroxabana CONTRAINDICADA com TFG < 15 mL/min" },
    { tfgMax: 50, msg: "Rivaroxabana: considerar redução de dose com TFG 15–50 mL/min (conforme indicação)" },
  ]},
  { nome: "Apixabana", regex: /apixabana/i, regras: [
    { tfgMax: 15, msg: "Apixabana: uso com cautela e TFG < 15 mL/min — avaliar risco-benefício individualizado" },
  ]},
  { nome: "Digoxina", regex: /digoxina/i, regras: [
    { tfgMax: 30, msg: "Digoxina: reduzir dose significativamente com TFG < 30 mL/min — risco de intoxicação digitálica" },
    { tfgMax: 60, msg: "Digoxina: ajustar dose com TFG 30–60 mL/min e monitorar nível sérico" },
  ]},
  { nome: "Gabapentina", regex: /gabapentina/i, regras: [
    { tfgMax: 30, msg: "Gabapentina: reduzir dose significativamente com TFG < 30 mL/min — risco de sedação/encefalopatia" },
    { tfgMax: 60, msg: "Gabapentina: ajustar dose com TFG 30–60 mL/min" },
  ]},
  { nome: "Pregabalina", regex: /pregabalina/i, regras: [
    { tfgMax: 30, msg: "Pregabalina: reduzir dose significativamente com TFG < 30 mL/min" },
    { tfgMax: 60, msg: "Pregabalina: ajustar dose com TFG 30–60 mL/min" },
  ]},
  { nome: "Espironolactona", regex: /espironolactona/i, regras: [
    { tfgMax: 30, msg: "Espironolactona: evitar ou usar com extrema cautela com TFG < 30 mL/min — risco de hipercalemia grave" },
  ]},
  { nome: "AINE", regex: /ibuprofeno|diclofenaco|naproxeno|nimesulida|cetorolaco/i, regras: [
    { tfgMax: 30, msg: "AINE em dose anti-inflamatória: evitar com TFG < 30 mL/min — risco de piora da função renal" },
  ]},
  { nome: "Sitagliptina", regex: /sitagliptina/i, regras: [
    { tfgMax: 50, msg: "Sitagliptina: reduzir dose com TFG < 50 mL/min" },
  ]},
  { nome: "Dapagliflozina/Empagliflozina", regex: /dapagliflozina|empagliflozina/i, regras: [
    { tfgMax: 20, msg: "iSGLT2: eficácia glicêmica reduzida com TFG < 20 mL/min, mas pode manter benefício cardiorrenal — reavaliar indicação" },
  ]},
  { nome: "Enoxaparina", regex: /enoxaparina/i, regras: [
    { tfgMax: 30, msg: "Enoxaparina: ajustar dose com TFG < 30 mL/min — risco de acúmulo/sangramento" },
  ]},
  { nome: "Alopurinol", regex: /alopurinol/i, regras: [
    { tfgMax: 30, msg: "Alopurinol: reduzir dose com TFG < 30 mL/min" },
  ]},
  { nome: "Tramadol", regex: /tramadol/i, regras: [
    { tfgMax: 30, msg: "Tramadol: aumentar intervalo entre doses com TFG < 30 mL/min" },
  ]},
];

function verificarAjusteRenal(medicacoesTexto, tfgVal) {
  if (!tfgVal || tfgVal <= 0) return [];
  const textoExpandido = expandirNomesComerciais(garantirString(medicacoesTexto)).toLowerCase();
  const alertas = [];
  AJUSTE_RENAL.forEach(({ nome, regex, regras }) => {
    if (!regex.test(textoExpandido)) return;
    // Usa a regra mais específica cujo corte a TFG atual ainda está abaixo (ordenadas do mais restritivo ao menos)
    const regraAplicavel = regras.find(r => tfgVal < r.tfgMax);
    if (regraAplicavel) alertas.push({ nome, msg: regraAplicavel.msg });
  });
  return alertas;
}

function verificarDoseMaximaDiaria(texto) {
  const linhas = texto.split("\n").map(l => l.trim()).filter(Boolean);
  const alertas = [];
  linhas.forEach(linha => {
    DOSES_MAXIMAS_DIARIAS.forEach(med => {
      if (!med.regex.test(linha)) return;
      // Tenta extrair a dose unitária da própria linha (ex: "750mg")
      const mDoseLinha = linha.match(/(\d+)\s*mg/i);
      const doseUnit = med.doseUnitariaMg || (mDoseLinha ? parseInt(mDoseLinha[1]) : null);
      if (!doseUnit) return;
      const doseDiaria = extrairDoseDiaria(linha, doseUnit);
      if (doseDiaria === null) return;
      if (doseDiaria > med.maxMgIdoso) {
        alertas.push({
          medicacao: linha,
          nome: med.nome,
          doseDiaria,
          maxRecomendado: med.maxMgIdoso,
          excedeAbsoluto: doseDiaria > med.maxMg,
          obs: med.obs,
        });
      }
    });
  });
  return alertas;
}

function checkAlertasEspeciais(texto, temHepatopatia) {
  if (!texto) return [];
  const lower = texto.toLowerCase();
  const alerts = [];

  function temAlgum(lista) {
    return lista.some(drug => {
      const regex = new RegExp("(^|\\s|,|;|\\+|-|\\()" + drug.replace(/[.*+?^${}()|[\\]\\\\]/g, "\\\\$&") + "(?![a-zà-öø-ÿ])", "i");
      return regex.test(lower);
    });
  }

  const IECA     = ["captopril","enalapril","lisinopril","ramipril","perindopril","benazepril","quinapril","trandolapril"];
  const BRA      = ["losartana","valsartana","irbesartana","olmesartana","telmisartana","candesartana"];
  const AINE     = ["ibuprofeno","diclofenaco","naproxeno","indometacina","piroxicam","meloxicam","nimesulida","cetorolaco","celecoxibe"];
  const DIUR     = ["furosemida","hidroclorotiazida","indapamida","clortalidona","bumetanida","espironolactona"];
  const ANTICOAG = ["varfarina","warfarina","acenocumarol","rivaroxabana","apixabana","dabigatrana","edoxabana"];
  const ANTIAGR  = ["aas","ácido acetilsalicílico","aspirina","clopidogrel","ticagrelor","prasugrel"];
  const IBP      = ["omeprazol","pantoprazol","lansoprazol","rabeprazol","esomeprazol","dexlansoprazol"];
  const BZD      = ["diazepam","clonazepam","alprazolam","lorazepam","midazolam","bromazepam","nitrazepam","zolpidem","zopiclona"];
  const BETABLOQ = ["propranolol","metoprolol","atenolol","carvedilol","bisoprolol","nebivolol"];
  const ANTIHIPER = ["captopril","enalapril","lisinopril","ramipril","losartana","valsartana","anlodipino","nifedipina","hidroclorotiazida","indapamida","furosemida","espironolactona","doxazosina","alfuzosina","clonidina","metildopa"];
  const QT_DRUGS = ["amiodarona","sotalol","haloperidol","tioridazina","clorpromazina","quetiapina","ziprasidona","metadona","azitromicina","claritromicina","eritromicina","ciprofloxacino","levofloxacino","moxifloxacino","ondansetrona","domperidona","citalopram","escitalopram","fluconazol"];

  // 1. Tríplice whammy
  if ((temAlgum(IECA) || temAlgum(BRA)) && temAlgum(AINE) && temAlgum(DIUR)) {
    alerts.push({ tipo: "danger", msg: "⚠ TRÍPLICE WHAMMY: IECA/BRA + AINE + Diurético — risco alto de insuficiência renal aguda. Monitorar função renal e evitar AINEs." });
  }

  // 2. Prolongamento de QT (≥2 fármacos)
  const qtMeds = QT_DRUGS.filter(drug => {
    const regex = new RegExp("(^|\\s|,|;|\\+|-|\\()" + drug.replace(/[.*+?^${}()|[\\]\\\\]/g, "\\\\$&"), "i");
    return regex.test(lower);
  });
  if (qtMeds.length >= 2) {
    alerts.push({ tipo: "warning", msg: "⚠ PROLONGAMENTO DE QT: " + qtMeds.length + " fármacos de risco (" + qtMeds.slice(0,3).join(", ") + (qtMeds.length > 3 ? "..." : "") + "). Risco de Torsades de Pointes — considerar ECG." });
  }

  // 3. Anticoagulação sem proteção gástrica
  if ((temAlgum(ANTICOAG) || temAlgum(ANTIAGR)) && !temAlgum(IBP)) {
    alerts.push({ tipo: "warning", msg: "⚠ ANTICOAGULAÇÃO SEM PROTEÇÃO GÁSTRICA: considerar IBP (omeprazol, pantoprazol) para reduzir risco de sangramento digestivo." });
  }

  // 4. Risco de queda por medicamentos
  const medsCaida = [];
  if (temAlgum(BETABLOQ)) medsCaida.push("betabloqueador");
  if (temAlgum(DIUR)) medsCaida.push("diurético");
  if (temAlgum(BZD)) medsCaida.push("benzodiazepínico/Z-drug");
  if (temAlgum(ANTIHIPER) && !medsCaida.includes("diurético")) medsCaida.push("anti-hipertensivo");
  if (temAlgum(["amitriptilina","nortriptilina","trazodona","mirtazapina","olanzapina","quetiapina","haloperidol"])) medsCaida.push("psicotrópico");
  if (medsCaida.length >= 2) {
    alerts.push({ tipo: "warning", msg: "⚠ RISCO DE QUEDA POR MEDICAMENTOS: " + medsCaida.join(", ") + ". Revisar doses, horários e necessidade — especialmente se histórico de quedas." });
  }

  // 5. DUPLICIDADE DE CLASSE
  const CLASSES = [
    { nome: "betabloqueador", lista: ["propranolol","metoprolol","atenolol","carvedilol","bisoprolol","nebivolol","acebutolol","esmolol"] },
    { nome: "IECA", lista: ["captopril","enalapril","lisinopril","ramipril","perindopril","benazepril","quinapril","trandolapril","fosinopril"] },
    { nome: "BRA", lista: ["losartana","valsartana","irbesartana","olmesartana","telmisartana","candesartana","azilsartana"] },
    { nome: "IBP", lista: ["omeprazol","pantoprazol","lansoprazol","rabeprazol","esomeprazol","dexlansoprazol"] },
    { nome: "estatina", lista: ["sinvastatina","atorvastatina","rosuvastatina","pravastatina","lovastatina","fluvastatina","pitavastatina"] },
    { nome: "ISRS", lista: ["fluoxetina","sertralina","paroxetina","escitalopram","citalopram","fluvoxamina"] },
    { nome: "BCC di-hidropiridínico", lista: ["anlodipino","nifedipina","felodipino","lercanidipino","lacidipino","amlodipino"] },
    { nome: "diurético tiazídico", lista: ["hidroclorotiazida","indapamida","clortalidona","bendroflumetiazida"] },
    { nome: "anticoagulante", lista: ["varfarina","warfarina","acenocumarol","rivaroxabana","apixabana","dabigatrana","edoxabana"] },
    { nome: "antiplaquetário", lista: ["aas","ácido acetilsalicílico","aspirina","clopidogrel","ticagrelor","prasugrel","ticlopidina"] },
    { nome: "opioide", lista: ["morfina","codeína","tramadol","oxicodona","fentanil","buprenorfina","metadona","hidromorfona","meperidina"] },
    { nome: "antipsicótico", lista: ["haloperidol","risperidona","quetiapina","olanzapina","aripiprazol","clozapina","ziprasidona","amisulprida"] },
    { nome: "AINE", lista: ["ibuprofeno","diclofenaco","naproxeno","indometacina","piroxicam","meloxicam","nimesulida","cetorolaco","celecoxibe"] },
    { nome: "benzodiazepínico", lista: ["diazepam","clonazepam","alprazolam","lorazepam","midazolam","bromazepam","nitrazepam","clobazam"] },
    { nome: "iSGLT2", lista: ["dapagliflozina","empagliflozina","canagliflozina","ertugliflozina"] },
    { nome: "inibidor DPP-4", lista: ["sitagliptina","alogliptina","saxagliptina","linagliptina","vildagliptina"] },
  ];
  CLASSES.forEach(({ nome, lista }) => {
    const encontrados = lista.filter(drug => {
      const regex = new RegExp("(^|\\s|,|;|\\+|-|\\()" + drug.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "i");
      return regex.test(lower);
    });
    if (encontrados.length >= 2) {
      alerts.push({ tipo: "warning", msg: `⚠ DUPLICIDADE DE CLASSE (${nome.toUpperCase()}): ${encontrados.join(" + ")} detectados. Revisar necessidade — duplicidade raramente justificada.` });
    }
  });

  // 6. FUNÇÃO HEPÁTICA — drogas de alto metabolismo hepático (alertas mais
  // específicos quando o paciente tem DHC/hepatopatia conhecida; alertas gerais
  // de cautela para os demais, já que essas drogas merecem atenção hepática
  // básica mesmo sem diagnóstico prévio)
  const HEPATOTOXICOS = [
    { drugs: ["paracetamol","acetaminofeno"], msg: "Paracetamol: limite ≤ 2g/dia em hepatopatia (≤ 0,5–1g em cirrose grave) — hepatotóxico em doses altas" },
    { drugs: ["sinvastatina","atorvastatina","lovastatina"], msg: "Estatina: contraindicada em hepatopatia ativa (transaminases > 3x LSN) — monitorar TGO/TGP" },
    { drugs: ["metformina"], msg: "Metformina: suspender em cirrose grave (Child C) — risco de acidose lática" },
    { drugs: ["varfarina","warfarina","acenocumarol"], msg: "Anticoagulante oral: INR instável em hepatopatia — monitorar INR com maior frequência" },
    { drugs: ["amiodarona"], msg: "Amiodarona: hepatotóxica — dosar TGO/TGP a cada 6 meses" },
    { drugs: ["isoniazida"], msg: "Isoniazida: alto potencial hepatotóxico — monitorar transaminases mensalmente" },
    { drugs: ["fluconazol","cetoconazol","itraconazol"], msg: "Antifúngico azólico: hepatotóxico — monitorar função hepática" },
  ];
  HEPATOTOXICOS.forEach(({ drugs, msg }) => {
    if (temAlgum(drugs)) {
      const prefixo = temHepatopatia ? "⚠ ATENÇÃO HEPÁTICA (paciente com DHC/hepatopatia conhecida): " : "ℹ ATENÇÃO HEPÁTICA: ";
      alerts.push({ tipo: temHepatopatia ? "warning" : "info", msg: prefixo + msg });
    }
  });

  return alerts;
}

// RadioToggle — permite clicar novamente para desmarcar
function RadioToggle({ value, onChange, options }) {
  return (
    <div style={{ display: "flex", gap: "8px", flexWrap: "wrap" }}>
      {options.map(opt => {
        const val = typeof opt === "string" ? opt : opt.value;
        const label = typeof opt === "string" ? opt : opt.label;
        const selecionado = value === val;
        return (
          <label
            key={val}
            onClick={() => onChange(selecionado ? "" : val)}
            style={{
              display: "flex", alignItems: "center", gap: "6px",
              cursor: "pointer", fontSize: "13px",
              padding: "4px 10px", borderRadius: "20px",
              background: selecionado ? "var(--color-background-info)" : "var(--color-background-secondary)",
              border: `1px solid ${selecionado ? "var(--color-border-info)" : "var(--color-border-tertiary)"}`,
              color: selecionado ? "var(--color-text-info)" : "var(--color-text-primary)",
              userSelect: "none",
            }}
          >
            <span style={{
              width: "14px", height: "14px", borderRadius: "50%",
              border: `2px solid ${selecionado ? "var(--color-border-info)" : "var(--color-border-secondary)"}`,
              background: selecionado ? "var(--color-border-info)" : "transparent",
              flexShrink: 0, display: "inline-block",
            }} />
            {label}
          </label>
        );
      })}
    </div>
  );
}


// ============================================================
// VALIDAÇÃO DE TIPOS EM RUNTIME — checagens leves nos pontos de
// entrada de dados mais propensos a erro (string vs array, etc.)
// ============================================================
function garantirString(valor, fallback = "") {
  if (typeof valor === "string") return valor;
  if (Array.isArray(valor)) return valor.join("\n"); // recupera de forma segura se vier array por engano
  if (valor === null || valor === undefined) return fallback;
  return String(valor);
}

function garantirArray(valor, fallback = []) {
  if (Array.isArray(valor)) return valor;
  if (typeof valor === "string" && valor.trim()) return valor.split("\n").filter(l => l.trim());
  return fallback;
}

function garantirObjeto(valor, fallback = {}) {
  if (valor && typeof valor === "object" && !Array.isArray(valor)) return valor;
  return fallback;
}

// ============================================================
// ACESSO SEGURO A STORAGE — navegadores em modo privado, políticas
// corporativas ou iframes restritos podem bloquear localStorage/
// sessionStorage, lançando erro. Essas funções nunca derrubam o app.
// ============================================================
function storageGet(storage, key, fallback = null) {
  try {
    const v = storage.getItem(key);
    return v !== null ? v : fallback;
  } catch (e) {
    console.warn(`Storage indisponível (getItem ${key}):`, e.message);
    return fallback;
  }
}
function storageSet(storage, key, value) {
  try {
    storage.setItem(key, value);
    return true;
  } catch (e) {
    console.warn(`Storage indisponível (setItem ${key}):`, e.message);
    return false;
  }
}
function storageRemove(storage, key) {
  try {
    storage.removeItem(key);
  } catch (e) {
    console.warn(`Storage indisponível (removeItem ${key}):`, e.message);
  }
}

function calcIMC(peso, altura) {
  // Aceita vírgula decimal ("1,70", "70,5") — parseFloat("1,70") devolvia 1 e o IMC saía 70.
  const p = parseFloat(String(peso == null ? "" : peso).replace(",", "."));
  let a = parseFloat(String(altura == null ? "" : altura).replace(",", "."));
  if (!p || !a) return null;
  // Altura digitada em centímetros (ex: 170) é convertida para metros
  if (a > 3 && a <= 250) a = a / 100;
  // Valores fora de faixa fisiológica não geram IMC (evita 0.0 ou valores absurdos)
  if (p <= 0 || a < 0.5 || a > 2.5) return null;
  return (p / (a * a)).toFixed(1);
}

function calcIdade(dn) {
  if (!dn) return null;
  // Força interpretação em horário local (evita o "Date('AAAA-MM-DD')" ser lido como
  // UTC meia-noite, o que em fusos negativos como o do Brasil pode voltar a data um dia
  // e gerar erro de 1 ano perto do aniversário).
  const birth = new Date(dn + "T00:00:00");
  if (isNaN(birth.getTime())) return null;
  const today = new Date();
  let age = today.getFullYear() - birth.getFullYear();
  const m = today.getMonth() - birth.getMonth();
  if (m < 0 || (m === 0 && today.getDate() < birth.getDate())) age--;
  return age >= 0 ? age : null;
}

function uid() {
  return 'p_' + Date.now() + '_' + Math.random().toString(36).slice(2, 9);
}

// Normaliza um valor de data que pode ser "AAAA-MM-DD" (data completa) ou só "AAAA"
// (ano aproximado, usado quando a data exata da vacina não é conhecida) para uma
// data completa utilizável em cálculos (assume 1º de julho — meio do ano — como aproximação).
function normalizarDataOuAno(v) {
  if (!v) return "";
  if (/^\d{4}$/.test(v)) return v + "-07-01";
  return v;
}
function ehAnoApenas(v) {
  return /^\d{4}$/.test(v || "");
}

// Data local "AAAA-MM-DD". O padrão new Date().toISOString().slice(0,10) devolve a data em UTC: no Brasil
// (UTC-3), a partir das 21h a consulta nova nascia com a data de AMANHÃ (e a falta idem).
function dataLocalISO(d) {
  const x = d instanceof Date ? d : new Date();
  const pad = n => String(n).padStart(2, "0");
  return x.getFullYear() + "-" + pad(x.getMonth() + 1) + "-" + pad(x.getDate());
}

function fmtDate(iso) {
  if (!iso) return "";
  if (ehAnoApenas(iso)) return `~${iso}`; // ano aproximado, sem dia/mês conhecido
  try {
    // Datas puras "AAAA-MM-DD" (sem horário) são interpretadas pelo JS como UTC meia-noite;
    // em fusos negativos (como o do Brasil) isso faz a data exibida "voltar" um dia.
    // Forçar horário local resolve. Se vier um valor já com horário (ex: timestamp completo),
    // o "T00:00:00" extra é ignorado por já haver um "T" na string.
    const temHorario = iso.includes("T");
    const d = new Date(temHorario ? iso : iso + "T00:00:00");
    return d.toLocaleDateString("pt-BR", { day: "2-digit", month: "2-digit", year: "numeric" });
  } catch (e) { return iso; }
}

function fmtDateShort() {
  const d = new Date();
  return d.toLocaleDateString("pt-BR");
}

const RECEITA_BLOCOS = [
  { categoria: "PARA REFLUXO / ESTÔMAGO", itens: [
    { nome: "PANTOPRAZOL 40MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ, EM JEJUM, 30 MINUTOS ANTES DO CAFÉ DA MANHÃ." },
    { nome: "LUFTAGASTROPRO SUSPENSÃO ORAL", qtd: "01 FRASCO", posologia: "TOMAR 10ML APÓS AS 3 PRINCIPAIS REFEIÇÕES E ANTES DE DORMIR SE SINTOMAS DE REFLUXO." },
  ]},
  { categoria: "PARA TIREÓIDE", itens: [
    { nome: "PURAN T4 25MCG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ, EM JEJUM, 30 MINUTOS ANTES DO CAFÉ DA MANHÃ. NÃO TOMAR JUNTO COM CÁLCIO, FERRO OU ANTIÁCIDOS. SE USAR OMEPRAZOL/PANTOPRAZOL: TOMAR PRIMEIRO PURAN, ESPERAR 30 MINUTOS PARA TOMAR OMEPRAZOL/PANTOPRAZOL E DEPOIS MAIS 30 MINUTOS PARA ALIMENTAÇÃO." },
  ]},
  { categoria: "PARA DIABETES", itens: [
    { nome: "GLIFAGE XR 500MG", qtd: "60CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO APÓS CAFÉ DA MANHÃ E JANTAR." },
    { nome: "FORXIGA (DAPAGLIFLOZINA) 10MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ." },
  ]},
  { categoria: "PARA PRESSÃO ALTA / CORAÇÃO", itens: [
    { nome: "LOSARTANA 50MG", qtd: "60CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ E À NOITE." },
    { nome: "ENALAPRIL 5MG", qtd: "60CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ E À NOITE." },
    { nome: "ANLODIPINO 10MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À NOITE." },
    { nome: "HIDROCLOROTIAZIDA 25MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ." },
    { nome: "SUCCINATO DE METOPROLOL 25MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ." },
    { nome: "ESPIRONOLACTONA 25MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À TARDE." },
    { nome: "AAS 100MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO APÓS ALMOÇO." },
    { nome: "CLOPIDOGREL 75MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO APÓS ALMOÇO." },
    { nome: "APIXABANA 5MG", qtd: "60CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ E À NOITE. Usar 2,5 mg VO 12/12h se ≥2: Idade ≥ 80 anos, Peso ≤ 60 kg, Creatinina ≥ 1,5 mg/dL" },
  ]},
  { categoria: "PARA COLESTEROL ALTO", itens: [
    { nome: "SINVASTATINA 40MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À NOITE." },
    { nome: "ROSUVASTATINA 20MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À NOITE." },
    { nome: "EZETIMIBA 10MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À NOITE." },
  ]},
  { categoria: "PARA PRÓSTATA", itens: [
    { nome: "TANSULOSINA 0,4MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À NOITE." },
    { nome: "TANSULOSINA 0,4MG + DUTASTERIDA 0,5MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À NOITE." },
  ]},
  { categoria: "PARA BEXIGA / INCONTINÊNCIA URINÁRIA", itens: [
    { nome: "MIRABEGRONA 25MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À NOITE." },
  ]},
  { categoria: "PARA PRISÃO DE VENTRE / CONSTIPAÇÃO", itens: [
    { nome: "TAMARINE FIBRAS", qtd: "01 CAIXA", posologia: "DISSOLVER 01 MEDIDOR PRÓPRIO EM 200ML DE ÁGUA OU OUTROS LÍQUIDOS/ALIMENTOS (SUCO, IOGURTE, PURÊ). TOMAR 1 VEZ AO DIA, DE PREFERÊNCIA PELA MANHÃ. INGERIR 2-3L DE ÁGUA MINERAL DIARIAMENTE. OBS: DOSE MÁXIMA = 03 MEDIDORES/DIA." },
    { nome: "MUVINLAX", qtd: "01 CAIXA", posologia: "DILUIR 01 SACHÊ EM 125ML DE ÁGUA, CHÁ OU SUCO, À NOITE. INGERIR 2-3L DE ÁGUA MINERAL DIARIAMENTE. SUSPENDER MOMENTANEAMENTE SE DIARREIA." },
    { nome: "LACTULOSE 667 MG/ML", qtd: "01 CAIXA", posologia: "TOMAR 15ML, VIA ORAL, DE 12 EM 12 HORAS. INGERIR 2-3L DE ÁGUA MINERAL DIARIAMENTE. SUSPENDER MOMENTANEAMENTE SE DIARREIA." },
    { nome: "BISACODIL 5MG", qtd: "01 CAIXA", posologia: "TOMAR 01 COMPRIMIDO À NOITE. INGERIR 2-3L DE ÁGUA MINERAL DIARIAMENTE. SUSPENDER MOMENTANEAMENTE SE DIARREIA." },
  ]},
  { categoria: "PARA HEMORRÓIDA", usoTopico: true, itens: [
    { nome: "PROCTYL POMADA RETAL", qtd: "01 FRASCO", posologia: "APLICAR NA REGIÃO AFETADA, MASSAGEANDO O LOCAL, 2 VEZES AO DIA, ATÉ MELHORA DOS SINTOMAS." },
  ]},
  { categoria: "PARA OSTEOPOROSE", itens: [
    { nome: "COLECALCIFEROL (VITAMINA D) 50.000 UI", qtd: "8 COMPRIMIDOS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ, 1 VEZ POR SEMANA, POR 8 SEMANAS. APÓS, TROCAR PARA DOSAGEM DE 10.000 UI." },
    { nome: "COLECALCIFEROL (VITAMINA D) 10.000 UI", qtd: "4 COMPRIMIDOS/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ, 1 VEZ POR SEMANA. CONTÍNUO." },
    { nome: "CARBONATO DE CÁLCIO 500MG", qtd: "60CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO JUNTO AO CAFÉ DA MANHÃ E JANTAR." },
    { nome: "ALENDRONATO DE SÓDIO 70MG", qtd: "4 COMPRIMIDOS/MÊS", posologia: "TOMAR 1 COMPRIMIDO 1 VEZ POR SEMANA, EM JEJUM, COM COPO DE ÁGUA FERVIDA CHEIO (250ML). ESPERAR 30 MINUTOS PARA TOMAR CAFÉ DA MANHÃ. NÃO DEITAR POR PELO MENOS 2 HORAS APÓS USO." },
    { nome: "RISEDRONATO DE SÓDIO 150MG", qtd: "1 COMPRIMIDO/MÊS", posologia: "TOMAR 1 COMPRIMIDO 1 VEZ POR MÊS, EM JEJUM, COM COPO DE ÁGUA FERVIDA CHEIO (250ML). ESPERAR 30 MINUTOS PARA TOMAR CAFÉ DA MANHÃ. NÃO DEITAR POR PELO MENOS 2 HORAS APÓS USO." },
    { nome: "DENOSUMABE 60MG/ML", qtd: "1 UNIDADE/SEMESTRE", via: "USO SUBCUTÂNEO", posologia: "APLICAR 1 UNIDADE, VIA SUBCUTÂNEA EM BRAÇO, COXA OU ABDOME, 1 VEZ A CADA 6 MESES, POR TOTAL DE 3 ANOS. NÃO INTERROMPER MEDICAÇÃO DURANTE TRATAMENTO." },
    { nome: "TERIPARATIDA 20MCG", qtd: "30 UNIDADES/MÊS", posologia: "APLICAR 1 UNIDADE, VIA SUBCUTÂNEA EM COXA OU ABDOME, 1 VEZ AO DIA, POR TOTAL DE 2 ANOS." },
    { nome: "ÁCIDO ZOLEDRÔNICO 5MG", qtd: "1 UNIDADE/ANO", via: "USO ENDOVENOSO", posologia: "APLICAR 1 AMPOLA + 100ML SF 0,9%, EV, CORRER EM 30 MINUTOS. DOSE ANUAL. TOTAL DE 3 ANOS. É COMUM SENTIR SINTOMAS SEMELHANTES À QUADRO GRIPAL 24-72 HORAS APÓS APLICAÇÃO DA MEDICAÇÃO." },
  ]},
  { categoria: "PARA DEPRESSÃO / ANSIEDADE / INSÔNIA", itens: [
    { nome: "DULOXETINA 30MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ." },
    { nome: "TRAZODONA 50MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À NOITE." },
    { nome: "MIRTAZAPINA 15MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À NOITE." },
    { nome: "SERTRALINA 25MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ." },
    { nome: "ESCITALOPRAM 10MG", qtd: "30CP/MÊS", posologia: "TOMAR MEIO COMPRIMIDO PELA MANHÃ POR 7 DIAS. APÓS, TOMAR 1 COMPRIMIDO PELA MANHÃ." },
  ]},
  { categoria: "PARA VARIZES", itens: [
    { nome: "DIOSMIN 450 + 50MG", qtd: "60 CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ E À NOITE." },
  ]},
  { categoria: "PARA DOENÇA ARTERIAL OBSTRUTIVA PERIFÉRICA NAS PERNAS", itens: [
    { nome: "CILOSTAZOL 100MG", qtd: "60 CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ E À NOITE." },
    { nome: "AAS 100MG", qtd: "30 CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO APÓS ALMOÇO." },
    { nome: "CLOPIDOGREL 75MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO APÓS ALMOÇO." },
    { nome: "ROSUVASTATINA 20MG", qtd: "30CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À NOITE." },
  ]},
  { categoria: "PARA DEMÊNCIA", itens: [
    { nome: "DONEPEZILA 5MG", qtd: "30 CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO À NOITE." },
    { nome: "MEMANTINA 10MG", qtd: "30 CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO PELA MANHÃ." },
  ]},
  { categoria: "PARA DOENÇA DE PARKINSON / PARKINSONISMO", itens: [
    { nome: "PROLOPA 100/25MG", qtd: "90 CP/MÊS", posologia: "TOMAR 1 COMPRIMIDO, PELA MANHÃ, À TARDE E À NOITE, 30 MINUTOS ANTES DAS REFEIÇÕES OU 2 HORAS APÓS REFEIÇÕES." },
  ]},
  { categoria: "PARA DOR", itens: [
    { nome: "DIPIRONA 1G", qtd: "01 CAIXA", via: "USO ORAL", posologia: "TOMAR 1 COMPRIMIDO ATÉ DE 6/6 HORAS SE DOR." },
    { nome: "CAPSAICINA 0,025%", qtd: "1 UNIDADE", via: "USO TÓPICO", posologia: "APLICAR EM REGIÃO DOLOROSA, 3 VEZES AO DIA, SE DOR. LAVAR AS MÃOS APÓS APLICAÇÃO. A SENSAÇÃO DE ARDOR INICIAL É ESPERADA." },
  ]},
  { categoria: "PARA NÁUSEAS/VÔMITOS/DOR ABDOMINAL", itens: [
    { nome: "ONDANSETRONA 8MG", qtd: "01 CAIXA", posologia: "TOMAR 1 COMPRIMIDO ATÉ DE 8/8 HORAS SE NÁUSEAS OU VÔMITOS." },
    { nome: "BUSCOPAN COMPOSTO", qtd: "01 CAIXA", posologia: "TOMAR 1 COMPRIMIDO ATÉ DE 8/8 HORAS SE DOR ABDOMINAL." },
    { nome: "LUFTAL 125MG", qtd: "01 CAIXA", posologia: "TOMAR 1 COMPRIMIDO ATÉ DE 8/8 HORAS SE EMPACHAMENTO OU GASES." },
  ]},
  { categoria: "PARA PULMÃO", usoInalatorio: true, itens: [
    { nome: "ALÊNIA 6/200MCG", qtd: "1 UNIDADE", posologia: "ASPIRAR 1 CÁPSULA DE 12/12 HORAS. LAVAR A BOCA E ESCOVAR OS DENTES APÓS USO." },
    { nome: "SERETIDE DISKUS 50-250MCG", qtd: "1 UNIDADE", posologia: "ASPIRAR 1 DOSE DE 12/12 HORAS. LAVAR A BOCA E ESCOVAR OS DENTES APÓS USO." },
    { nome: "RELVAR 100-25MCG", qtd: "1 UNIDADE", posologia: "ASPIRAR 1 DOSE 1 VEZ AO DIA. LAVAR A BOCA E ESCOVAR OS DENTES APÓS USO." },
    { nome: "SPIRIVA 2,5MCG", qtd: "1 UNIDADE", posologia: "ASPIRAR 2 DOSES 1 VEZ AO DIA." },
    { nome: "SPIOLTO 2,5/2,5MCG", qtd: "1 UNIDADE", posologia: "ASPIRAR 2 DOSES 1 VEZ AO DIA." },
    { nome: "TRIMBOW 100/6/12,5 MCG", qtd: "1 UNIDADE", posologia: "ASPIRAR 2 JATOS DE 12/12 HORAS. LAVAR A BOCA E ESCOVAR OS DENTES APÓS USO." },
    { nome: "TRELLEGY 92/55/22 MCG", qtd: "1 UNIDADE", posologia: "ASPIRAR 1 DOSE 1 VEZ AO DIA. LAVAR A BOCA E ESCOVAR OS DENTES APÓS USO." },
  ]},
];

const EXAMES_LABORATORIAIS_PADRAO = [
  "HEMOGRAMA COMPLETO","PCR","UREIA E CREATININA","SÓDIO, POTÁSSIO, CLORO, MAGNÉSIO, FÓSFORO, CÁLCIO","BICARBONATO","PTH",
  "TGO, TGP","BILIRRUBINA TOTAL E FRAÇÕES","TP","TTPA, FIBRINOGÊNIO","FOSFATASE ALCALINA E GGT","AMILASE, LIPASE",
  "ÁCIDO ÚRICO","PROTEÍNA TOTAL E FRAÇÕES","GLICEMIA DE JEJUM","HEMOGLOBINA GLICADA","COLESTEROL TOTAL E FRAÇÕES",
  "TRIGLICERÍDEOS","TSH, T4 LIVRE","VITAMINA B12","ÁCIDO FÓLICO","VITAMINA D","CPK","RETICULÓCITOS","FERRO","FERRITINA",
  "IST","TIBIC","DHL","ELETROFORESE DE PROTEÍNAS","ANTI-HIV","ANTI-HBS","HBSAG","ANTI HBC IGG E IGM","ANTI HCV","VDRL",
  "PSA LIVRE E TOTAL","SUMÁRIO DE URINA","RELAÇÃO ALBUMINA CREATININA - URINA ISOLADA","UROCULTURA"
];

// ============================================================
// VERSIONAMENTO DE SCHEMA — evita que consultas antigas quebrem
// quando novos campos/estruturas são adicionados ao sistema.
// ============================================================
// Aumentar SCHEMA_VERSION_ATUAL sempre que um campo mudar de tipo/formato
// (ex: string → array) e adicionar uma migração correspondente abaixo.
const SCHEMA_VERSION_ATUAL = 2;

// Cada migração recebe a consulta e retorna a versão corrigida.
// Migrações são aplicadas em sequência a partir da versão salva nos dados.
const MIGRACOES_CONSULTA = {
  // v0/v1 → v2: rastreioGeral/rastreioEspecifico passaram de "registro único"
  // para "array de registros" (permitindo múltiplos exames do mesmo tipo)
  2: (c) => {
    function paraArray(obj) {
      if (!obj) return obj;
      const novo = {};
      Object.keys(obj).forEach(k => {
        const v = obj[k];
        novo[k] = Array.isArray(v) ? v : (v && (v.data || v.resultado) ? [{ id: uid(), ...v }] : []);
      });
      return novo;
    }
    if (c.rastreioGeral && Object.values(c.rastreioGeral).some(v => v && !Array.isArray(v))) {
      c.rastreioGeral = paraArray(c.rastreioGeral);
    }
    if (c.rastreioEspecifico && Object.values(c.rastreioEspecifico).some(v => v && !Array.isArray(v))) {
      c.rastreioEspecifico = paraArray(c.rastreioEspecifico);
    }
    return c;
  },
};

// Aplica todas as migrações pendentes numa consulta, na ordem, e atualiza a versão salva.
function migrarConsulta(consulta) {
  if (!consulta || typeof consulta !== 'object') return consulta;
  let versaoAtual = consulta._schemaVersion || 0;
  let c = consulta;
  while (versaoAtual < SCHEMA_VERSION_ATUAL) {
    versaoAtual++;
    const migracao = MIGRACOES_CONSULTA[versaoAtual];
    if (migracao) {
      try {
        c = migracao(c);
      } catch (e) {
        console.error(`Falha na migração de schema v${versaoAtual}`, e);
      }
    }
  }
  c._schemaVersion = SCHEMA_VERSION_ATUAL;
  return c;
}

// Aplica a migração em todas as consultas de um paciente
function migrarPaciente(patient) {
  if (!patient || !Array.isArray(patient.consultas)) return patient;
  const precisaMigrar = patient.consultas.some(c => (c._schemaVersion || 0) < SCHEMA_VERSION_ATUAL);
  if (!precisaMigrar) return patient;
  return { ...patient, consultas: patient.consultas.map(migrarConsulta) };
}

function emptyConsulta(base) {
  if (base) {
    const copy = JSON.parse(JSON.stringify(base));
    // Guarda snapshot dos dados herdados da consulta anterior (antes de qualquer edição)
    // para permitir identificar na impressão o que foi mantido vs. o que foi editado nesta consulta.
    copy._dadosHerdados = JSON.parse(JSON.stringify(base));
    delete copy._dadosHerdados._dadosHerdados; // evita aninhamento recursivo
    copy.id = uid();
    copy.data = dataLocalISO();
    copy.createdAt = new Date().toISOString();
    copy.updatedAt = new Date().toISOString();
    copy.pendenciasConsultaAtual = "";
    copy._schemaVersion = SCHEMA_VERSION_ATUAL; // nova consulta já nasce na versão mais atual
    // Zera apenas os sinais vitais — mantém o restante do exame físico
    if (copy.exameFisico) {
      copy.exameFisico.paSentado = "";
      copy.exameFisico.paEmPe = "";
      copy.exameFisico.fc = "";
      copy.exameFisico.fr = "";
      copy.exameFisico.sato2 = "";
      copy.exameFisico.temp = "";
      copy.exameFisico.peso = "";
      copy.exameFisico.hgt = "";
    }
    return copy;
  }
  return {
    id: uid(),

    data: dataLocalISO(),
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString(),
    problemas: {},
    problemasNotas: {},
    problemasCustom: [],
    antecedentes: { tabagismo: "", tabagismoInicio: "", tabagismoCessou: "", macosDia: "", macosAno: "", etilismo: "", etilismoTipo: "", etilismoFrequencia: "", etilismoInicio: "", etilismoCessou: "", cirurgias: "", internamentos: "", alergias: "", historicoFamiliar: "" },
    medicacoesTexto: "",
    medicacoesPrevias: "",
    queixas: "",
    aga: {
      aivd: {"Telefone":true,"Transporte":true,"Compras":true,"Preparar refeições":true,"Tarefas domésticas":true,"Trabalhos manuais":true,"Lavar roupas":true,"Medicações":true,"Finanças":true},
      abvd: {"Banho":true,"Vestir-se":true,"Higiene pessoal":true,"Transferência":true,"Continência":true,"Alimentação":true},
      marcha: "", dispositivo: "",
      quedas: "", quedasNum: "", quedasDescricao: "", fraturas: "nao", fraturasDescricao: "", tce: "nao", tceDescricao: "",
      frail: {}, semQueixasCognitivas: false, queixasCognitivasDescricao: "", minicog: "", meem: "", moca: "",
      semQueixasHumor: false, queixasHumorDescricao: "", phq9: "",
      semQueixasSono: false, roncos: "", sonolenciaDiurna: "", higieneSono: "",
      visao: "", visaoLentes: "", audicao: "", audicaoAparelho: "",
      incontinenciaUrinaria: "", incontinenciaUrinariaDes: "", incontinenciaFecal: "", incontinenciaFecalDes: "", constipacao: "", constipacaoDescricao: "",
      peso: "", pesoHabitual: "", altura: "", perdaPeso: "", perdaPesoKg: "", perdaPesoTempo: "",
      apetite: "", disfagia: "", disfagiaDieta: "",
      problemasDentarios: "", problemasDentariosDes: "", proteseDentaria: "",
      testeForca: "", circPanturrilha: "",
      atividadeFisica: "",
      sonoObservacoes: "",
    },
    vacinas: {},
    rastreioGeral: {},
    rastreioEspecifico: {},
    exameFisico: {
      paSentado: "", paEmPe: "", fc: "", fr: "", sato2: "", temp: "",
      geral: "EG bom, consciente, orientado, eupneico, corado, hidratado, anictérico, acianótico, afebril ao toque.",
      acv: "RCR em 2T, BNF, S/S.",
      ar: "MV+ em AHT, S/RA.",
      abd: "Semigloboso, depressível, normotimpânico, indolor à palpação, sem VMG ou massas palpáveis, RHA+.",
      ext: "Sem edemas, TEC 2s, panturrilhas livres.",
      sn: "Glasgow 15, PIFR, sem déficits focais.",
      pele: "",
    },
    labsTexto: "",
    imagemTexto: "",
    plano: { ajuste: "", solicito: "", orientacoes: "", encaminhamentos: "", retorno: "" },
    pendencias: [],
    pendenciasConsultaAtual: "",
    docs: {
      receitas: [],
      receitasEspeciais: [],
      examesSimplesLista: [],
      examesEspeciais: [],
      vacinacao: { selecionados: { "Influenza": true, "COVID-19": true, "Pneumocócica": true, "dT/dTpa": true, "Hepatite B": true, "Vírus sincicial respiratório (VSR)": true, "Herpes-zóster (VZR recombinante)": true } },
    },
  };
}

function emptyPatient() {
  return {
    id: uid(),
    createdAt: new Date().toISOString(),
    updatedAt: new Date().toISOString(),
    ident: { prontuario: "", nome: "", cpf: "", sexo: "", dn: "", maeNome: "", natural: "", procedente: "", profissao: "", escolaridade: "", estadoCivil: "", religiao: "", acompanhante: "", cuidador: "", moraCom: "", podeContarCom: "", telefone: "" },
    consultas: [emptyConsulta()],
  };
}

const TABS = [
  { id: "ident", label: "Identificação", icon: "ti-id" },
  { id: "problemas", label: "Lista de problemas", icon: "ti-list-check" },
  { id: "antecedentes", label: "Antecedentes", icon: "ti-history" },
  { id: "medicacoes", label: "Medicações", icon: "ti-pill" },
  { id: "queixas", label: "Queixas", icon: "ti-message" },
  { id: "aga", label: "AGA", icon: "ti-clipboard-heart" },
  { id: "vacinas", label: "Vacinas", icon: "ti-vaccine" },
  { id: "exame", label: "Exame físico", icon: "ti-stethoscope" },
  { id: "exames", label: "Exames / Prevenção", icon: "ti-flask" },
  { id: "plano", label: "Plano", icon: "ti-target-arrow" },
];



function Field({ label, children, hint, compact }) {
  return (
    <div style={{ marginBottom: compact ? "8px" : "14px" }}>
      <label style={{ display: "block", fontSize: "13px", fontWeight: 500, color: "var(--color-text-secondary)", marginBottom: compact ? "2px" : "4px" }}>{label}</label>
      {children}
      {hint && <div style={{ fontSize: "12px", color: "var(--color-text-tertiary)", marginTop: compact ? "2px" : "4px" }}>{hint}</div>}
    </div>
  );
}

function Row({ children, cols, compact }) {
  return <div style={{ display: "grid", gridTemplateColumns: cols || "repeat(auto-fit, minmax(180px, 1fr))", gap: compact ? "8px" : "12px" }}>{children}</div>;
}

function SectionCard({ title, icon, children, defaultOpen, compact }) {
  const [open, setOpen] = useState(defaultOpen !== false);
  return (
    <div style={{ border: "0.5px solid var(--color-border-tertiary)", borderRadius: "12px", marginBottom: compact ? "8px" : "12px", background: "var(--color-background-primary)" }}>
      <button onClick={() => setOpen(!open)} style={{ width: "100%", display: "flex", alignItems: "center", justifyContent: "space-between", padding: compact ? "8px 14px" : "12px 16px", background: "transparent", border: "none", cursor: "pointer", textAlign: "left" }}>
        <span style={{ display: "flex", alignItems: "center", gap: "8px", fontWeight: 500, fontSize: "15px" }}>
          {icon && <i className={"ti " + icon} style={{ fontSize: "18px" }} aria-hidden="true"></i>}
          {title}
        </span>
        <i className={"ti " + (open ? "ti-chevron-up" : "ti-chevron-down")} style={{ fontSize: "16px", color: "var(--color-text-tertiary)" }} aria-hidden="true"></i>
      </button>
      {open && <div style={{ padding: compact ? "0 14px 10px" : "0 16px 16px" }}>{children}</div>}
    </div>
  );
}

function Pill({ children, color }) {
  const c = color || "gray";
  return <span style={{ display: "inline-flex", alignItems: "center", gap: "4px", fontSize: "12px", padding: "2px 10px", borderRadius: "8px", background: `var(--color-background-${c})`, color: `var(--color-text-${c})`, fontWeight: 500 }}>{children}</span>;
}

function Alert({ type, children }) {
  const colors = { danger: "danger", warning: "warning", info: "info", success: "success" };
  const c = colors[type] || "info";
  const icons = { danger: "ti-alert-triangle", warning: "ti-alert-circle", info: "ti-info-circle", success: "ti-check" };
  return (
    <div style={{ display: "flex", gap: "8px", alignItems: "flex-start", padding: "10px 12px", borderRadius: "8px", background: `var(--color-background-${c})`, color: `var(--color-text-${c})`, fontSize: "13px", marginBottom: "10px" }}>
      <i className={"ti " + icons[type]} style={{ fontSize: "16px", marginTop: "1px", flexShrink: 0 }} aria-hidden="true"></i>
      <span>{children}</span>
    </div>
  );
}

function RadioGroup({ value, onChange, options, name }) {
  return (
    <div style={{ display: "flex", gap: "10px", flexWrap: "wrap" }}>
      {options.map(opt => {
        const selecionado = value === opt.value;
        return (
          <label
            key={opt.value}
            onClick={e => { e.preventDefault(); onChange(selecionado ? "" : opt.value); }}
            style={{
              display: "flex", alignItems: "center", gap: "6px",
              fontSize: "14px", cursor: "pointer",
              padding: "4px 12px", borderRadius: "20px",
              background: selecionado ? "var(--color-background-info)" : "var(--color-background-secondary)",
              border: `1px solid ${selecionado ? "var(--color-border-info)" : "var(--color-border-tertiary)"}`,
              color: selecionado ? "var(--color-text-info)" : "var(--color-text-primary)",
              userSelect: "none", transition: "all 0.15s",
            }}
          >
            <span style={{
              width: "14px", height: "14px", borderRadius: "50%", flexShrink: 0,
              border: `2px solid ${selecionado ? "var(--color-border-info)" : "var(--color-border-secondary)"}`,
              background: selecionado ? "var(--color-border-info)" : "transparent",
              display: "inline-block",
            }} />
            {opt.label}
          </label>
        );
      })}
    </div>
  );
}

// ============================================================
// BANCO DE MEDICAÇÕES FAVORITAS — combinações frequentes (salvo no Google Sheets)
// ============================================================
function FavoritosMedicacoes({ onInserir }) {
  const [favoritos, setFavoritos] = useState([]);
  const [carregando, setCarregando] = useState(true);
  const [showAdd, setShowAdd] = useState(false);
  const [gerenciando, setGerenciando] = useState(false);
  const [novoNome, setNovoNome] = useState("");
  const [novoTexto, setNovoTexto] = useState("");
  const [salvando, setSalvando] = useState(false);
  const [removendoId, setRemovendoId] = useState(null);

  useEffect(() => {
    let ativo = true;
    listarFavoritosMedicacoes()
      .then(lista => { if (ativo) setFavoritos(lista); })
      .catch(e => console.error("Erro ao carregar favoritos:", e))
      .finally(() => { if (ativo) setCarregando(false); });
    return () => { ativo = false; };
  }, []);

  async function adicionar() {
    if (!novoNome.trim() || !novoTexto.trim()) return;
    setSalvando(true);
    const novoFavorito = { id: uid(), nome: novoNome.trim(), texto: novoTexto.trim(), createdAt: new Date().toISOString() };
    // Atualiza a UI otimisticamente
    setFavoritos(prev => [...prev, novoFavorito]);
    setNovoNome(""); setNovoTexto(""); setShowAdd(false);
    try {
      await salvarFavoritoMedicacao(novoFavorito);
    } catch (e) {
      console.error("Erro ao salvar favorito:", e);
      alert("Erro ao salvar combinação. Tente novamente.");
    }
    setSalvando(false);
  }

  async function remover(id, nome) {
    if (!confirm(`Apagar a combinação "${nome}"? Esta ação não pode ser desfeita.`)) return;
    setRemovendoId(id);
    setFavoritos(prev => prev.filter(f => f.id !== id));
    try {
      await removerFavoritoMedicacao(id);
    } catch (e) {
      console.error("Erro ao remover favorito:", e);
      alert("Erro ao apagar a combinação. Tente novamente.");
    }
    setRemovendoId(null);
  }

  return (
    <div style={{ marginBottom: "16px", border: "0.5px solid var(--color-border-tertiary)", borderRadius: "8px", padding: "12px" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "8px" }}>
        <div style={{ fontSize: "13px", fontWeight: 600, display: "flex", alignItems: "center", gap: "6px" }}>
          <i className="ti ti-star" style={{ color: "var(--color-text-warning)" }} aria-hidden="true"></i>
          Combinações favoritas
        </div>
        <div style={{ display: "flex", gap: "6px" }}>
          {favoritos.length > 0 && (
            <button
              onClick={() => setGerenciando(!gerenciando)}
              style={{
                fontSize: "12px", padding: "3px 8px", display: "flex", alignItems: "center", gap: "4px",
                background: gerenciando ? "var(--color-background-danger)" : "transparent",
                color: gerenciando ? "var(--color-text-danger)" : undefined,
              }}
            >
              <i className={gerenciando ? "ti ti-check" : "ti ti-trash"} aria-hidden="true"></i>
              {gerenciando ? "Concluir" : "Apagar combinações"}
            </button>
          )}
          <button onClick={() => setShowAdd(!showAdd)} style={{ fontSize: "12px", padding: "3px 8px", display: "flex", alignItems: "center", gap: "4px" }}>
            <i className="ti ti-plus" aria-hidden="true"></i>{showAdd ? "Cancelar" : "Salvar nova"}
          </button>
        </div>
      </div>

      {showAdd && (
        <div style={{ marginBottom: "10px", padding: "10px", background: "var(--color-background-secondary)", borderRadius: "8px" }}>
          <Field label="Nome da combinação (ex: Esquema HAS padrão)">
            <input value={novoNome} onChange={e => setNovoNome(e.target.value)} placeholder="Ex: Esquema DM2 inicial" />
          </Field>
          <Field label="Medicações (uma por linha)">
            <textarea rows={3} value={novoTexto} onChange={e => setNovoTexto(e.target.value)} placeholder={"Metformina 850mg - 1cp 2x/dia\nDapagliflozina 10mg - 1cp/dia"} />
          </Field>
          <button onClick={adicionar} disabled={salvando} style={{ fontSize: "12px", display: "flex", alignItems: "center", gap: "4px" }}>
            <i className={salvando ? "ti ti-loader-2" : "ti ti-device-floppy"} aria-hidden="true"></i>{salvando ? "Salvando..." : "Salvar combinação"}
          </button>
        </div>
      )}

      {carregando && (
        <div style={{ fontSize: "12px", color: "var(--color-text-tertiary)" }}>Carregando combinações salvas...</div>
      )}

      {!carregando && favoritos.length === 0 && !showAdd && (
        <div style={{ fontSize: "12px", color: "var(--color-text-tertiary)" }}>
          Nenhuma combinação salva ainda. Clique em "Salvar nova" para criar atalhos de prescrições frequentes.
        </div>
      )}

      {gerenciando && favoritos.length > 0 && (
        <div style={{ marginBottom: "8px", padding: "8px 10px", background: "var(--color-background-danger)", borderRadius: "6px", fontSize: "12px", color: "var(--color-text-danger)" }}>
          <i className="ti ti-info-circle" aria-hidden="true"></i> Clique no ✕ ao lado de cada combinação para apagá-la definitivamente.
        </div>
      )}

      <div style={{ display: "flex", flexWrap: "wrap", gap: "6px" }}>
        {favoritos.map(f => (
          <div
            key={f.id}
            style={{
              display: "flex", alignItems: "center", gap: "6px",
              background: gerenciando ? "#fdeaea" : "var(--color-background-info)",
              border: `1px solid ${gerenciando ? "#e53935" : "var(--color-border-info)"}`,
              borderRadius: "16px", padding: gerenciando ? "3px 3px 3px 12px" : "3px 6px 3px 12px",
              opacity: removendoId === f.id ? 0.5 : 1,
            }}
          >
            <button
              onClick={() => gerenciando ? null : onInserir(f.texto)}
              title={f.texto}
              disabled={gerenciando}
              style={{
                fontSize: "12px",
                color: gerenciando ? "#333" : "var(--color-text-info)",
                background: "none", border: "none", cursor: gerenciando ? "default" : "pointer", padding: 0,
              }}
            >
              {f.nome}
            </button>
            {gerenciando ? (
              <button
                onClick={() => remover(f.id, f.nome)}
                title="Apagar esta combinação"
                disabled={removendoId === f.id}
                style={{
                  background: "#e53935", border: "none", cursor: "pointer",
                  display: "flex", alignItems: "center", justifyContent: "center",
                  width: "20px", height: "20px", borderRadius: "50%", flexShrink: 0,
                  color: "#fff", fontSize: "13px", fontWeight: 700, lineHeight: 1,
                }}
              >
                ✕
              </button>
            ) : (
              <button
                onClick={() => remover(f.id, f.nome)}
                title="Apagar esta combinação"
                disabled={removendoId === f.id}
                style={{ background: "none", border: "none", cursor: "pointer", padding: "2px", display: "flex", fontSize: "12px" }}
              >
                <i className="ti ti-x" style={{ fontSize: "12px", color: "var(--color-text-tertiary)" }} aria-hidden="true"></i>
              </button>
            )}
          </div>
        ))}
      </div>
      <div style={{ fontSize: "10px", color: "var(--color-text-tertiary)", marginTop: "8px" }}>
        <i className="ti ti-cloud" aria-hidden="true"></i> Salvo no Google Sheets — disponível em qualquer dispositivo
      </div>
    </div>
  );
}

// Copia texto para a área de transferência (Clipboard API, com fallback execCommand).
// Retorna true/false. Compartilhado pelo botão da pré-visualização e pelo botão da barra principal.
async function copiarTextoParaClipboard(texto) {
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(texto);
      return true;
    }
    throw new Error('clipboard API indisponível');
  } catch (e) {
    try {
      const textarea = document.createElement('textarea');
      textarea.value = texto;
      textarea.style.position = 'fixed';
      textarea.style.left = '-9999px';
      document.body.appendChild(textarea);
      textarea.select();
      const ok = document.execCommand('copy');
      document.body.removeChild(textarea);
      return ok !== false;
    } catch (e2) {
      return false;
    }
  }
}

// Gera o texto da "consulta completa" (idêntico ao da versão de impressão) SEM abrir a
// pré-visualização: renderiza ConsultaCompletaPrint fora da tela, lê o texto e descarta.
// Vale igualmente para CEMPRE e Residência (mesmo componente; o cabeçalho muda conforme o ambulatório).
function gerarTextoConsultaCompleta(patient, consulta, ambulatorio, nomeAmbulatorioSelecionado) {
  const container = document.createElement('div');
  container.style.cssText = 'position:fixed;left:-99999px;top:0;width:720px;background:#fff;color:#111;';
  document.body.appendChild(container);
  const root = createRoot(container);
  try {
    flushSync(() => {
      root.render(
        <ConsultaCompletaPrint patient={patient} consulta={consulta} onClose={() => {}} ambulatorio={ambulatorio} nomeAmbulatorioSelecionado={nomeAmbulatorioSelecionado} />
      );
    });
    const conteudo = container.querySelector('#print-content');
    return conteudo ? (conteudo.innerText || conteudo.textContent || '') : '';
  } finally {
    root.unmount();
    document.body.removeChild(container);
  }
}

function PrintShell({ title, children, onClose, fileName, patient, consulta }) {
  const [copiado, setCopiado] = useState(false);

  async function handleCopiarTexto() {
    const conteudo = document.getElementById('print-content');
    if (!conteudo) { alert('Conteúdo não encontrado para copiar.'); return; }
    const texto = conteudo.innerText || conteudo.textContent || '';
    const ok = await copiarTextoParaClipboard(texto);
    if (ok) { setCopiado(true); setTimeout(() => setCopiado(false), 2000); }
    else alert('Não foi possível copiar automaticamente. Selecione o texto manualmente e copie (Ctrl+C).');
  }

  function handlePrint() {
    const titleAnterior = document.title;
    if (fileName) document.title = fileName;
    window.print();
    document.title = titleAnterior;
  }

  async function handlePrintEDrive() {
    if (!patient || !consulta) { handlePrint(); return; }
    const nomePaciente = patient.ident?.nome || 'Paciente';
    const hoje = new Date().toLocaleDateString('pt-BR');
    const salvar = confirm('Deseja salvar também no Google Drive como PDF?\n\nPasta: PRONTUÁRIO CEMPRE - PACIENTES BRUNA / ' + nomePaciente.toUpperCase());

    handlePrint();
    if (!salvar) return;

    try {
      async function carregarScript(src) {
        if (document.querySelector(`script[src="${src}"]`)) return;
        return new Promise((res, rej) => {
          const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = rej;
          document.head.appendChild(s);
        });
      }
      await carregarScript('https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js');
      await carregarScript('https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js');

      const conteudo = document.getElementById('print-content');
      if (!conteudo) { alert('Conteúdo não encontrado'); return; }

      alert('Gerando PDF... Aguarde.');

      // Cria um iframe oculto com largura A4 (794px = 210mm a 96dpi)
      const iframe = document.createElement('iframe');
      iframe.style.cssText = 'position:fixed;left:-9999px;top:0;width:794px;height:auto;border:none;';
      document.body.appendChild(iframe);

      // Copia estilos da página principal
      const estilos = Array.from(document.styleSheets)
        .map(ss => { try { return Array.from(ss.cssRules).map(r => r.cssText).join('\n'); } catch(e) { return ''; } })
        .join('\n');

      iframe.contentDocument.open();
      iframe.contentDocument.write(`<!DOCTYPE html><html><head>
        <meta charset="UTF-8">
        <style>
          ${estilos}
          body { margin: 12mm; font-size: 11px; width: 186mm; background: white; color: black; }
          * { -webkit-print-color-adjust: exact; }
        </style>
      </head><body>${conteudo.innerHTML}</body></html>`);
      iframe.contentDocument.close();

      // Aguarda o iframe renderizar
      await new Promise(r => setTimeout(r, 800));

      const iframeBody = iframe.contentDocument.body;

      const canvas = await window.html2canvas(iframeBody, {
        scale: 2,
        useCORS: true,
        logging: false,
        backgroundColor: '#ffffff',
        width: 794,
        windowWidth: 794,
      });

      document.body.removeChild(iframe);

      const { jsPDF } = window.jspdf;
      const pdf = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });

      const pageW = 210, pageH = 297, margin = 12;
      const contentW = pageW - margin * 2;
      const contentH = pageH - margin * 2;
      const canvasH = (canvas.height / canvas.width) * contentW;

      let srcY = 0;
      let page = 0;
      while (srcY < canvasH) {
        if (page > 0) pdf.addPage();
        const sliceH = Math.min(canvasH - srcY, contentH);
        const sliceHpx = (sliceH / canvasH) * canvas.height;
        const srcYpx = (srcY / canvasH) * canvas.height;
        const sliceCanvas = document.createElement('canvas');
        sliceCanvas.width = canvas.width;
        sliceCanvas.height = Math.ceil(sliceHpx);
        const ctx = sliceCanvas.getContext('2d');
        ctx.fillStyle = '#fff';
        ctx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
        ctx.drawImage(canvas, 0, srcYpx, canvas.width, sliceHpx, 0, 0, canvas.width, sliceHpx);
        pdf.addImage(sliceCanvas.toDataURL('image/jpeg', 0.95), 'JPEG', margin, margin, contentW, sliceH);
        srcY += contentH;
        page++;
      }

      const nomeArq = 'CONSULTA - ' + nomePaciente.replace(/[^a-zA-ZÀ-ÿ0-9 ]/g, '').trim() + ' ' + hoje.replace(/\//g, '-') + '.pdf';
      const pdfBlob = pdf.output('blob');

      const result = await salvarNoDrive(pdfBlob, nomePaciente, nomeArq);
      if (result.ok) {
        if (confirm('PDF salvo no Drive!\nPasta: PRONTUÁRIO CEMPRE - PACIENTES BRUNA / ' + nomePaciente.toUpperCase() + '\n\nClicar em OK para abrir?')) {
          window.open(result.link, '_blank');
        }
      } else {
        alert('Erro ao salvar no Drive: ' + result.error);
      }
    } catch(e) {
      alert('Erro ao gerar PDF: ' + e.message);
    }
  }
  return (
    <div id="print-shell-overlay" style={{ position: "fixed", inset: 0, zIndex: 50 }}>
      <style>{`
        @media print {
          #app-main-content { display: none !important; }
          #print-shell-overlay {
            position: static !important;
            inset: auto !important;
          }
          #print-shell-backdrop {
            position: static !important;
            min-height: 0 !important;
            background: none !important;
            padding: 0 !important;
            display: block !important;
            overflow: visible !important;
          }
          #print-shell-card {
            max-width: 100% !important;
            width: 100% !important;
            border-radius: 0 !important;
            box-shadow: none !important;
            margin: 0 !important;
          }
          #print-shell-toolbar { display: none !important; }
          #print-shell-content {
            padding: 6px 10px !important;
          }
          #print-shell-content, #print-shell-content * {
            font-size: 9px !important;
            line-height: 1.3 !important;
          }
        }
      `}</style>
      <div id="print-shell-backdrop" style={{ minHeight: "100vh", background: "rgba(0,0,0,0.45)", display: "flex", alignItems: "flex-start", justifyContent: "center", padding: "24px 12px", overflowY: "auto" }}>
        <div id="print-shell-card" style={{ background: "#ffffff", color: "#111111", width: "100%", maxWidth: "680px", borderRadius: "12px", padding: "0", boxSizing: "border-box" }}>
          <div id="print-shell-toolbar" style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "12px 16px", borderBottom: "1px solid #e0e0e0" }}>
            <div style={{ fontWeight: 500, fontSize: "14px", color: "#333" }}>Pré-visualização — {title}</div>
            <div style={{ display: "flex", gap: "8px" }}>
              <button onClick={handlePrintEDrive} style={{ fontSize: "13px", padding: "5px 12px", border: "1px solid #4285f4", borderRadius: "6px", background: "#e8f0fe", color: "#1a73e8", cursor: "pointer", marginRight: "6px" }}>
                🖨️+Drive
              </button>
              <button onClick={handlePrint} style={{ fontSize: "13px", padding: "5px 12px", border: "1px solid #ccc", borderRadius: "6px", background: "#f5f5f5", cursor: "pointer" }}>
                <i className="ti ti-printer" aria-hidden="true" style={{ marginRight: "4px" }}></i>Imprimir
              </button>
              <button onClick={handleCopiarTexto} title="Copiar todo o texto deste documento para colar em outro lugar (e-mail, WhatsApp, outro sistema...)" style={{ fontSize: "13px", padding: "5px 12px", border: copiado ? "1px solid #1e7e34" : "1px solid #ccc", borderRadius: "6px", background: copiado ? "#e6f4ea" : "#f5f5f5", color: copiado ? "#1e7e34" : "#111", cursor: "pointer" }}>
                <i className={"ti " + (copiado ? "ti-check" : "ti-copy")} aria-hidden="true" style={{ marginRight: "4px" }}></i>{copiado ? "Copiado!" : "Copiar texto"}
              </button>
              <button onClick={onClose} style={{ fontSize: "13px", padding: "5px 12px", border: "1px solid #ccc", borderRadius: "6px", background: "#f5f5f5", cursor: "pointer" }}>
                <i className="ti ti-x" aria-hidden="true"></i>
              </button>
            </div>
          </div>
          <div id="print-shell-content" style={{ padding: "28px 32px", fontFamily: "Arial, sans-serif", fontSize: "13px", lineHeight: 1.45, color: "#111" }}>
            {children}
          </div>
        </div>
      </div>
    </div>
  );
}

function DocHeader({ title }) {
  return (
    <div style={{ marginBottom: "18px" }}>
      <div style={{ display: "flex", alignItems: "center", gap: "10px", marginBottom: "10px" }}>
        <div style={{ width: "34px", height: "34px", borderRadius: "4px", background: "#1F4E79", color: "#fff", display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 700, fontSize: "13px" }}>HSE</div>
        <div style={{ fontSize: "11px", color: "#555" }}>Hospital dos Servidores do Estado</div>
      </div>
      <div style={{ textAlign: "center", fontWeight: 700, fontSize: "14px", letterSpacing: "0.3px" }}>{title}</div>
    </div>
  );
}

function DocFooter() {
  return (
    <div style={{ marginTop: "26px", paddingTop: "8px", borderTop: "1px solid #ddd", textAlign: "center", fontSize: "10px", color: "#666" }}>
      Av. Conselheiro Rosa e Silva, 36 - Aflitos - Recife - PE<br />
      CNPJ nº 11944899/0001-17 Telefone: 3183-4500
    </div>
  );
}

export default function App() {
  // ============================================================
  // REGISTRO DO SERVICE WORKER — habilita visualização offline de
  // prontuários já abertos anteriormente (não permite edição offline
  // além do que a fila de sincronização já cobre).
  // ============================================================
  useEffect(() => {
    if (typeof navigator !== 'undefined' && 'serviceWorker' in navigator) {
      navigator.serviceWorker.register('/sw.js').catch((e) => {
        console.warn('Service Worker não pôde ser registrado (visualização offline indisponível):', e.message);
      });
    }
  }, []);

  const [autenticado, setAutenticado] = useState(() => storageGet(sessionStorage, 'auth') === '1');
  const [ambulatorio, setAmbulatorio] = useState(() => storageGet(sessionStorage, 'ambulatorio', null));
  const [nomeAmbResidencia, setNomeAmbResidencia] = useState(() => storageGet(localStorage, 'nomeAmbResidencia', ''));
  const [opcoesAmbResidencia, setOpcoesAmbResidencia] = useState(() => {
    try {
      const raw = storageGet(localStorage, 'opcoes_amb_residencia');
      return raw ? JSON.parse(raw) : ["Enfermaria", "Ambulatório", "Pronto Atendimento", "Interconsulta"];
    } catch { return ["Enfermaria", "Ambulatório", "Pronto Atendimento", "Interconsulta"]; }
  });

  function atualizarNomeAmbResidencia(valor) {
    setNomeAmbResidencia(valor);
    storageSet(localStorage, 'nomeAmbResidencia', valor);
  }

  function adicionarOpcaoAmbResidencia(novaOpcao) {
    if (!novaOpcao.trim() || opcoesAmbResidencia.includes(novaOpcao.trim())) return;
    const novasOpcoes = [...opcoesAmbResidencia, novaOpcao.trim()];
    setOpcoesAmbResidencia(novasOpcoes);
    storageSet(localStorage, 'opcoes_amb_residencia', JSON.stringify(novasOpcoes));
    atualizarNomeAmbResidencia(novaOpcao.trim());
  }

  const [zoomNivel, setZoomNivel] = useState(() => parseFloat(storageGet(localStorage, 'prontuario_zoom')) || 0.88);
  const [avisoInatividade, setAvisoInatividade] = useState(false);

  function ajustarZoom(delta) {
    setZoomNivel(prev => {
      const novo = Math.min(1.15, Math.max(0.65, Math.round((prev + delta) * 100) / 100));
      storageSet(localStorage, 'prontuario_zoom', String(novo));
      return novo;
    });
  }

  // ============================================================
  // TIMEOUT DE SESSÃO POR INATIVIDADE — relevante em computador
  // compartilhado (ex: estação de trabalho da enfermaria/ambulatório)
  // ============================================================
  const TEMPO_AVISO_MS = 10 * 60 * 1000;      // avisa após 10 min parado
  const TEMPO_LOGOUT_MS = 15 * 60 * 1000;     // desloga após 15 min parado
  const ultimaAtividade = useRef(Date.now());

  useEffect(() => {
    if (!autenticado) return;

    function registrarAtividade() {
      ultimaAtividade.current = Date.now();
      setAvisoInatividade(false);
    }

    const eventos = ['mousedown', 'keydown', 'touchstart', 'scroll'];
    eventos.forEach(ev => window.addEventListener(ev, registrarAtividade, { passive: true }));

    const intervalo = setInterval(() => {
      const inativoHa = Date.now() - ultimaAtividade.current;
      if (inativoHa >= TEMPO_LOGOUT_MS) {
        storageRemove(sessionStorage, 'auth');
        storageRemove(sessionStorage, 'ambulatorio');
        setAutenticado(false);
        setAmbulatorio(null);
        setAvisoInatividade(false);
      } else if (inativoHa >= TEMPO_AVISO_MS) {
        setAvisoInatividade(true);
      }
    }, 15000); // checa a cada 15s

    return () => {
      eventos.forEach(ev => window.removeEventListener(ev, registrarAtividade));
      clearInterval(intervalo);
    };
  }, [autenticado]);
  const [senhaDigitada, setSenhaDigitada] = useState('');
  const [erroSenha, setErroSenha] = useState(false);
  const [patients, setPatients] = useState(null);
  const [activeId, setActiveId] = useState(null);
  const [activeConsultaId, setActiveConsultaId] = useState(null);
  const [view, setView] = useState("list");
  const [mode, setMode] = useState("prontuario");
  const [activeTab, setActiveTab] = useState("ident");
  const [saveStatus, setSaveStatus] = useState("idle");
  const [search, setSearch] = useState("");
  const [printDoc, setPrintDoc] = useState(null);
  const [consultaCopiada, setConsultaCopiada] = useState(false);
  const [loadError, setLoadError] = useState(null);
  const [showPrescricaoHeader, setShowPrescricaoHeader] = useState(false);
  const [gerandoExames, setGerandoExames] = useState(false);
  const [medicacoesSelecionadasHeader, setMedicacoesSelecionadasHeader] = useState([]);
  const [medicacoesAdicionaisHeader, setMedicacoesAdicionaisHeader] = useState("");
  const [showReceitaControlada, setShowReceitaControlada] = useState(false);
  const [prescricaoCtrlTexto, setPrescricaoCtrlTexto] = useState("");
  const [medsEmUsoHeader, setMedsEmUsoHeader] = useState([]);
  const [showExamesModal, setShowExamesModal] = useState(false);
  const [itensExames, setItensExames] = useState([]);
  const [gerandoReceitaControlada, setGerandoReceitaControlada] = useState(false);
  const [medicoNomeCtrl, setMedicoNomeCtrl] = useState(() => storageGet(localStorage, 'medicoNomeReceitaControlada', ''));
  const [medicoCrmCtrl, setMedicoCrmCtrl] = useState(() => storageGet(localStorage, 'medicoCrmReceitaControlada', ''));
  function salvarMedicoNomeCtrl(v) { setMedicoNomeCtrl(v); storageSet(localStorage, 'medicoNomeReceitaControlada', v); }
  function salvarMedicoCrmCtrl(v) { setMedicoCrmCtrl(v); storageSet(localStorage, 'medicoCrmReceitaControlada', v); }

  const saveTimers = useRef({});

  // Pré-carrega JSZip e os modelos Word assim que o usuário entra: a primeira geração fica instantânea.
  useEffect(() => {
    if (!autenticado) return;
    carregarJSZip().catch(() => {});
    ['/receitas.docx', '/exames.docx', '/receita_controlada.docx'].forEach(u => { buscarModeloDocx(u); });
  }, [autenticado]);

  const [recarregarTick, setRecarregarTick] = useState(0);

  useEffect(() => {
    if (!autenticado || !ambulatorio) return;
    // Guarda contra resposta antiga: se o usuário trocar de ambulatório (ou pedir nova carga)
    // enquanto uma requisição ainda está em andamento, a resposta atrasada é descartada — antes,
    // ela podia sobrescrever a lista do ambulatório atual (pacientes "sumindo" ou aparecendo na
    // aba errada, com risco de salvar o paciente na planilha errada ao editar).
    let cancelado = false;
    setPatients(null); // reset ao trocar ambulatório
    setLoadError(null);
    (async () => {
      try {
        const listBruta = await listPatients(ambulatorio);
        if (cancelado) return;
        // Aplica migração de schema formal (versionada) antes de qualquer outra migração ad-hoc
        const list = listBruta.map(migrarPaciente);
        let anyMigrated = false;
        const migrated = list.map(p => {
          if (p.consultas) return p;
          anyMigrated = true;
          const { id, createdAt, updatedAt, ident, ...rest } = p;
          return { id, createdAt, updatedAt, ident, consultas: [{ id: uid(), data: (createdAt || new Date().toISOString()).slice(0,10), createdAt: createdAt || new Date().toISOString(), updatedAt: updatedAt || new Date().toISOString(), ...rest }] };
        });

        // Expurgo automático: pacientes excluídos há mais de 30 dias somem de vez;
        // consultas excluídas há mais de 30 dias são removidas do array de consultas.
        const TRINTA_DIAS_MS = 30 * 24 * 60 * 60 * 1000;
        const agora = Date.now();
        const expurgados = [];
        const limpos = migrated
          .filter(p => {
            if (p.deletedAt && (agora - new Date(p.deletedAt).getTime()) > TRINTA_DIAS_MS) {
              expurgados.push({ type: "patient", id: p.id });
              return false;
            }
            return true;
          })
          .map(p => {
            const consultasLimpas = (p.consultas || []).filter(c => {
              if (c.deletedAt && (agora - new Date(c.deletedAt).getTime()) > TRINTA_DIAS_MS) return false;
              return true;
            });
            if (consultasLimpas.length !== (p.consultas || []).length) {
              const atualizado = { ...p, consultas: consultasLimpas, updatedAt: new Date().toISOString() };
              savePatient(atualizado, ambulatorio).catch(e => console.error("Falha ao expurgar consultas antigas", e));
              return atualizado;
            }
            return p;
          });

        // Migração: rastreioGeral/rastreioEspecifico passaram de "um registro único por exame"
        // para "lista de registros por exame" (suporte a múltiplas datas/resultados ao longo do tempo).
        function migrarParaArray(obj) {
          if (!obj) return {};
          const novo = {};
          Object.keys(obj).forEach(chave => {
            const valor = obj[chave];
            if (Array.isArray(valor)) {
              novo[chave] = valor;
            } else if (valor && (valor.data || valor.resultado)) {
              novo[chave] = [{ id: uid(), data: valor.data || "", resultado: valor.resultado || "" }];
            } else {
              novo[chave] = [];
            }
          });
          return novo;
        }
        let algumMigradoRastreio = false;
        const comRastreioMigrado = limpos.map(p => {
          let mudouPaciente = false;
          const consultasMigradas = (p.consultas || []).map(c => {
            const precisaMigrarRg = c.rastreioGeral && Object.values(c.rastreioGeral).some(v => v && !Array.isArray(v));
            const precisaMigrarRe = c.rastreioEspecifico && Object.values(c.rastreioEspecifico).some(v => v && !Array.isArray(v));
            if (precisaMigrarRg || precisaMigrarRe) {
              mudouPaciente = true;
              algumMigradoRastreio = true;
              return { ...c, rastreioGeral: migrarParaArray(c.rastreioGeral), rastreioEspecifico: migrarParaArray(c.rastreioEspecifico) };
            }
            return c;
          });
          if (mudouPaciente) {
            const atualizado = { ...p, consultas: consultasMigradas };
            savePatient(atualizado, ambulatorio).catch(e => console.error("Falha ao migrar rastreio para array", e));
            return atualizado;
          }
          return p;
        });

        // Saneamento: campos de data de vacina com ano fora de uma faixa plausível
        // (ex: salvos por um bug de cálculo anterior) são limpos automaticamente.
        function dataPlausivel(s) {
          if (!s) return true;
          const ano = parseInt(String(s).slice(0, 4), 10);
          return !isNaN(ano) && ano >= 2015 && ano <= 2100;
        }

        // Migração: a Receita passou de "um único conjunto de campos por consulta"
        // para "lista de receitas", permitindo gerar mais de uma receita por consulta.
        let algumMigradoReceita = false;
        const comReceitasMigradas = comRastreioMigrado.map(p => {
          let mudouPaciente = false;
          const consultasMigradas = (p.consultas || []).map(c => {
            const docs = c.docs || {};
            const temConteudo = (obj) => obj && typeof obj === "object" && Object.keys(obj).length > 0;
            const temCamposAntigosPresentes = "receitaSelecionados" in docs || "receitaItensEditados" in docs || "receitaExtras" in docs || "receitaTitulosEditados" in docs;
            const temFormatoAntigo = temConteudo(docs.receitaSelecionados) || temConteudo(docs.receitaItensEditados) || (docs.receitaExtras && docs.receitaExtras.trim()) || temConteudo(docs.receitaTitulosEditados);
            const jaTemArray = Array.isArray(docs.receitas);
            if (temFormatoAntigo && !jaTemArray) {
              mudouPaciente = true;
              algumMigradoReceita = true;
              const receitaMigrada = {
                id: uid(),
                nome: "Receita 1",
                selecionados: docs.receitaSelecionados || {},
                itensEditados: docs.receitaItensEditados || {},
                extras: docs.receitaExtras || "",
                titulosEditados: docs.receitaTitulosEditados || {},
              };
              const { receitaSelecionados, receitaItensEditados, receitaExtras, receitaTitulosEditados, ...restoDocs } = docs;
              return { ...c, docs: { ...restoDocs, receitas: [receitaMigrada] } };
            }
            if (temCamposAntigosPresentes && !jaTemArray) {
              // Campos antigos existem mas estão vazios (consulta nunca usou a receita) — só limpa.
              mudouPaciente = true;
              const { receitaSelecionados, receitaItensEditados, receitaExtras, receitaTitulosEditados, ...restoDocs } = docs;
              return { ...c, docs: { ...restoDocs, receitas: [] } };
            }
            if (!jaTemArray) {
              return { ...c, docs: { ...docs, receitas: [] } };
            }
            return c;
          });
          if (mudouPaciente) {
            const atualizado = { ...p, consultas: consultasMigradas };
            savePatient(atualizado, ambulatorio).catch(e => console.error("Falha ao migrar receitas para array", e));
            return atualizado;
          }
          return p;
        });

        // Migração genérica: Receita Especial, Exame Simples e Exame Especial também
        // passaram de "um único documento por consulta" para "lista de documentos",
        // permitindo gerar mais de um de cada por consulta.
        function migrarDocUnicoParaLista(docs, campoAntigo, campoNovo, nomeBase, defaults) {
          const valorAntigo = docs[campoAntigo];
          const jaTemArray = Array.isArray(docs[campoNovo]);
          if (jaTemArray) return null;
          const temConteudoReal = valorAntigo && typeof valorAntigo === "object" &&
            Object.entries(valorAntigo).some(([k, v]) => {
              const padrao = defaults[k];
              return v !== undefined && v !== padrao && (typeof v === "string" ? v.trim() !== "" && v !== padrao : true);
            });
          if (temConteudoReal) {
            return [{ id: uid(), nome: `${nomeBase} 1`, ...defaults, ...valorAntigo }];
          }
          return [];
        }
        let algumMigradoDocsUnicos = false;
        const comDocsUnicosMigrados = comReceitasMigradas.map(p => {
          let mudouPaciente = false;
          const consultasMigradas = (p.consultas || []).map(c => {
            const docs = c.docs || {};
            const reEspecialLista = migrarDocUnicoParaLista(docs, "receitaEspecial", "receitasEspeciais", "Receita especial",
              { medicoNome: "", crm: "", crmUf: "PE", crmNum: "", enderecoMedico: "", cidadeMedico: "Recife", ufMedico: "PE", prescricao: "" });
            const exSimplesLista = migrarDocUnicoParaLista(docs, "examesSimples", "examesSimplesLista", "Exame simples",
              { texto: EXAMES_LABORATORIAIS_PADRAO.join("\n") });
            const exEspecialLista = migrarDocUnicoParaLista(docs, "examesEspecial", "examesEspeciais", "Exame especial",
              { registro: "", enf: "", leito: "", setorSolicitante: "GERIATRIA", examesRealizados: "", dadosClinicos: "", hipoteseDiagnostica: "", exameSolicitado: "", carater: "rotina", observacoes: "" });
            if (reEspecialLista === null && exSimplesLista === null && exEspecialLista === null) return c;
            mudouPaciente = true;
            algumMigradoDocsUnicos = true;
            const { receitaEspecial, examesSimples, examesEspecial, ...restoDocs } = docs;
            return {
              ...c,
              docs: {
                ...restoDocs,
                receitasEspeciais: reEspecialLista !== null ? reEspecialLista : (docs.receitasEspeciais || []),
                examesSimplesLista: exSimplesLista !== null ? exSimplesLista : (docs.examesSimplesLista || []),
                examesEspeciais: exEspecialLista !== null ? exEspecialLista : (docs.examesEspeciais || []),
              },
            };
          });
          if (mudouPaciente) {
            const atualizado = { ...p, consultas: consultasMigradas };
            savePatient(atualizado, ambulatorio).catch(e => console.error("Falha ao migrar documentos únicos para lista", e));
            return atualizado;
          }
          return p;
        });

        let algumSaneado = false;
        const sanitizados = comDocsUnicosMigrados.map(p => {
          let mudouPaciente = false;
          const consultasSaneadas = (p.consultas || []).map(c => {
            if (!c.vacinas) return c;
            let mudouConsulta = false;
            const vacinasLimpas = {};
            Object.keys(c.vacinas).forEach(nomeVacina => {
              const campos = c.vacinas[nomeVacina] || {};
              const camposLimpos = {};
              Object.keys(campos).forEach(campo => {
                if (dataPlausivel(campos[campo])) {
                  camposLimpos[campo] = campos[campo];
                } else {
                  mudouConsulta = true;
                }
              });
              vacinasLimpas[nomeVacina] = camposLimpos;
            });
            if (mudouConsulta) { mudouPaciente = true; algumSaneado = true; return { ...c, vacinas: vacinasLimpas }; }
            return c;
          });
          if (mudouPaciente) {
            const atualizado = { ...p, consultas: consultasSaneadas };
            savePatient(atualizado, ambulatorio).catch(e => console.error("Falha ao sanear datas de vacina", e));
            return atualizado;
          }
          return p;
        });

        if (cancelado) return;
        setPatients(sanitizados);
        if (anyMigrated) {
          sanitizados.forEach(p => { savePatient(p, ambulatorio).catch(e => console.error("Falha ao persistir migração", e)); });
        }
        expurgados.forEach(({ id }) => { apiDeletePatient(id, ambulatorio).catch(e => console.error("Falha ao expurgar paciente antigo", e)); });
      } catch (e) {
        if (cancelado) return;
        console.error(e);
        setLoadError(e.message);
        setPatients([]);
      }
    })();
    return () => { cancelado = true; };
  }, [autenticado, ambulatorio, recarregarTick]);

  const [lastSaved, setLastSaved] = useState(null);
  const [filaSincronizacaoQtd, setFilaSincronizacaoQtd] = useState(0);
  const [statusConexao, setStatusConexao] = useState(() => (typeof navigator !== 'undefined' && navigator.onLine === false) ? 'offline' : 'online');

  // ============================================================
  // FILA DE SINCRONIZAÇÃO — se o save falhar (sem internet), guarda a
  // mudança no localStorage e tenta reenviar quando a conexão voltar.
  // ============================================================
  const FILA_KEY = 'prontuario_fila_sincronizacao';

  function lerFila() {
    try {
      const raw = localStorage.getItem(FILA_KEY);
      return raw ? JSON.parse(raw) : [];
    } catch { return []; }
  }

  function gravarFila(fila) {
    try {
      localStorage.setItem(FILA_KEY, JSON.stringify(fila));
      setFilaSincronizacaoQtd(fila.length);
    } catch (e) { console.error('Falha ao gravar fila de sincronização', e); }
  }

  function adicionarNaFila(patient, amb) {
    const fila = lerFila();
    // Substitui entrada anterior do mesmo paciente (mantém só a versão mais recente)
    const semAntiga = fila.filter(item => item.patient.id !== patient.id);
    semAntiga.push({ patient, ambulatorio: amb, timestamp: Date.now() });
    gravarFila(semAntiga);
  }

  // Remove da fila a versão de um paciente — só se ainda for exatamente aquela (timestamp), para não
  // apagar uma versão mais nova que tenha entrado na fila enquanto o envio estava em andamento.
  function removerDaFila(id, timestamp) {
    gravarFila(lerFila().filter(item => !(item.patient.id === id && item.timestamp === timestamp)));
  }

  const sincronizandoRef = useRef(false);
  async function processarFilaSincronizacao(recarregarAoTerminar) {
    if (sincronizandoRef.current) return;
    const fila = lerFila();
    if (fila.length === 0) return;
    sincronizandoRef.current = true;
    const restantes = [];
    for (const item of fila) {
      try {
        await savePatient(item.patient, item.ambulatorio);
      } catch (e) {
        restantes.push(item); // mantém na fila se ainda falhar
      }
    }
    // Preserva também o que entrou na fila durante o envio (antes era sobrescrito e perdido)
    const novosDuranteEnvio = lerFila().filter(it => !fila.some(f => f.patient.id === it.patient.id && f.timestamp === it.timestamp));
    gravarFila([...restantes, ...novosDuranteEnvio]);
    sincronizandoRef.current = false;
    // Ao abrir o app, a lista pode ter sido carregada ANTES de a fila antiga chegar à planilha:
    // recarrega para não mostrar (e depois sobrescrever ao editar) uma versão desatualizada.
    if (recarregarAoTerminar && restantes.length < fila.length) setRecarregarTick(t => t + 1);
    if (restantes.length === 0 && fila.length > 0) {
      setSaveStatus('saved');
      setLastSaved(new Date());
      setTimeout(() => setSaveStatus('idle'), 1500);
    }
  }

  // Detecta mudança de status de conexão e tenta sincronizar ao voltar
  useEffect(() => {
    function aoFicarOnline() {
      setStatusConexao('online');
      processarFilaSincronizacao();
    }
    function aoFicarOffline() {
      setStatusConexao('offline');
    }
    window.addEventListener('online', aoFicarOnline);
    window.addEventListener('offline', aoFicarOffline);
    // Ao carregar a página, já tenta processar qualquer fila pendente de sessão anterior
    setFilaSincronizacaoQtd(lerFila().length);
    if (navigator.onLine) processarFilaSincronizacao(true);
    return () => {
      window.removeEventListener('online', aoFicarOnline);
      window.removeEventListener('offline', aoFicarOffline);
    };
  }, []);

  // Alterações aguardando o "debounce" de 700ms. Se a aba for fechada/escondida (ou o celular
  // bloquear a tela) nesse intervalo, eram perdidas: agora vão para a fila local e são enviadas.
  const pendentesRef = useRef({});
  useEffect(() => {
    function descarregarPendentes() {
      const pend = Object.values(pendentesRef.current);
      if (pend.length === 0) return;
      pendentesRef.current = {};
      pend.forEach(({ patient, amb }) => {
        clearTimeout(saveTimers.current[patient.id]);
        const ts = Date.now();
        const fila = lerFila().filter(item => item.patient.id !== patient.id);
        fila.push({ patient, ambulatorio: amb, timestamp: ts });
        gravarFila(fila);
        savePatient(patient, amb).then(() => removerDaFila(patient.id, ts)).catch(() => {});
      });
    }
    function aoMudarVisibilidade() { if (document.visibilityState === 'hidden') descarregarPendentes(); }
    window.addEventListener('pagehide', descarregarPendentes);
    document.addEventListener('visibilitychange', aoMudarVisibilidade);
    return () => {
      window.removeEventListener('pagehide', descarregarPendentes);
      document.removeEventListener('visibilitychange', aoMudarVisibilidade);
    };
  }, []);

  const persistPatient = useCallback((patient) => {
    clearTimeout(saveTimers.current[patient.id]);
    setSaveStatus("saving");
    pendentesRef.current[patient.id] = { patient, amb: ambulatorio };
    saveTimers.current[patient.id] = setTimeout(async () => {
      delete pendentesRef.current[patient.id];
      try {
        await savePatient(patient, ambulatorio);
        setSaveStatus("saved");
        setLastSaved(new Date());
        setTimeout(() => setSaveStatus("idle"), 1200);
      } catch (e) {
        console.error(e);
        // Sem conexão (ou falha de rede) — guarda na fila local para sincronizar depois,
        // em vez de simplesmente perder a alteração do usuário.
        adicionarNaFila(patient, ambulatorio);
        setSaveStatus("offline");
      }
    }, 700);
  }, [ambulatorio]);

  const activePatient = useMemo(() => (patients || []).find(p => p.id === activeId) || null, [patients, activeId]);
  const activeConsulta = useMemo(() => (activePatient?.consultas || []).find(c => c.id === activeConsultaId) || null, [activePatient, activeConsultaId]);

  // Ctrl+S para salvar imediatamente
  useEffect(() => {
    function handleKeyDown(e) {
      if ((e.ctrlKey || e.metaKey) && e.key === 's') {
        e.preventDefault();
        if (activePatient) persistPatient(activePatient);
      }
    }
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [activePatient, persistPatient]);

  const updateActivePatient = useCallback((updater) => {
    if (!activeId) return;
    setPatients(prev => {
      const next = prev.map(p => {
        if (p.id !== activeId) return p;
        const updated = { ...updater(p), updatedAt: new Date().toISOString() };
        persistPatient(updated);
        return updated;
      });
      return next;
    });
  }, [activeId, persistPatient]);

  const updateActiveConsulta = useCallback((updater) => {
    if (!activeId || !activeConsultaId) return;
    updateActivePatient(p => ({
      ...p,
      consultas: p.consultas.map(c => c.id === activeConsultaId ? { ...updater(c), updatedAt: new Date().toISOString() } : c)
    }));
  }, [activeId, activeConsultaId, updateActivePatient]);

  function tentarLogin(e) {
    e.preventDefault();
    if (senhaDigitada === '2266') {
      storageSet(sessionStorage, 'auth', '1');
      setAutenticado(true);
      setErroSenha(false);
    } else {
      setErroSenha(true);
      setSenhaDigitada('');
    }
  }

  function selecionarAmbulatorio(amb) {
    storageSet(sessionStorage, 'ambulatorio', amb);
    setAmbulatorio(amb);
    setPatients(null);
    setActiveId(null);
    setView("list");
  }

  if (!autenticado) {
    return (
      <div style={{ minHeight: '100vh', display: 'flex', alignItems: 'center', justifyContent: 'center', background: 'var(--color-background-secondary)' }}>
        <div style={{ background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-tertiary)', borderRadius: '16px', padding: '40px 36px', width: '100%', maxWidth: '360px', boxShadow: '0 4px 24px rgba(0,0,0,0.08)' }}>
          <div style={{ textAlign: 'center', marginBottom: '28px' }}>
            <div style={{ fontWeight: 700, fontSize: '17px', marginBottom: '4px' }}>Prontuário de Geriatria</div>
            <div style={{ fontSize: '13px', color: 'var(--color-text-secondary)' }}>HSE-PE</div>
          </div>
          <form onSubmit={tentarLogin}>
            <div style={{ marginBottom: '16px' }}>
              <label style={{ display: 'block', fontSize: '13px', fontWeight: 500, color: 'var(--color-text-secondary)', marginBottom: '6px' }}>Senha de acesso</label>
              <input
                type="password"
                value={senhaDigitada}
                onChange={e => { setSenhaDigitada(e.target.value); setErroSenha(false); }}
                placeholder="Digite a senha"
                autoFocus
                style={{ width: '100%', fontSize: '15px' }}
              />
              {erroSenha && (
                <div style={{ fontSize: '13px', color: 'var(--color-text-danger)', marginTop: '6px' }}>
                  Senha incorreta. Tente novamente.
                </div>
              )}
            </div>
            <button type="submit" style={{ width: '100%', padding: '10px', fontSize: '15px', fontWeight: 500 }}>
              Entrar
            </button>
          </form>
        </div>
      </div>
    );
  }

  // Tela de seleção de ambulatório
  if (!ambulatorio) {
    return (
      <div style={{ minHeight: '100vh', display: 'flex', alignItems: 'center', justifyContent: 'center', background: 'var(--color-background-secondary)' }}>
        <div style={{ width: '100%', maxWidth: '560px', padding: '0 16px' }}>
          <div style={{ textAlign: 'center', marginBottom: '32px' }}>
            <div style={{ fontWeight: 700, fontSize: '20px', marginBottom: '6px' }}>Prontuário de Geriatria</div>
            <div style={{ fontSize: '14px', color: 'var(--color-text-secondary)' }}>HSE-PE — Selecione o ambulatório</div>
          </div>
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
            {[
              {
                id: 'cempre',
                titulo: 'CEMPRE',
                subtitulo: 'Centro Multidisciplinar para Promoção de Envelhecimento Ativo',
                descricao: 'Ambulatório de geriatria — consultas ambulatoriais de seguimento',
                icon: 'ti-building-hospital',
                cor: 'var(--color-text-info)',
                bg: 'var(--color-background-info)',
                border: 'var(--color-border-info)',
              },
              {
                id: 'residencia',
                titulo: 'Residência',
                subtitulo: 'Ambulatório de Geriatria',
                descricao: 'Pacientes da residência médica em geriatria — HSE-PE',
                icon: 'ti-school',
                cor: 'var(--color-text-success)',
                bg: 'var(--color-background-success)',
                border: 'var(--color-border-success)',
              },
            ].map(amb => (
              <button
                key={amb.id}
                onClick={() => selecionarAmbulatorio(amb.id)}
                style={{
                  display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center',
                  padding: '32px 20px', borderRadius: '16px', cursor: 'pointer', textAlign: 'center',
                  background: amb.bg, border: `1.5px solid ${amb.border}`,
                  transition: 'transform 0.1s', gap: '10px',
                }}
                onMouseEnter={e => e.currentTarget.style.transform = 'scale(1.02)'}
                onMouseLeave={e => e.currentTarget.style.transform = 'scale(1)'}
              >
                <i className={`ti ${amb.icon}`} style={{ fontSize: '40px', color: amb.cor }} aria-hidden="true" />
                <div style={{ fontWeight: 700, fontSize: '18px', color: amb.cor }}>{amb.titulo}</div>
                <div style={{ fontSize: '13px', fontWeight: 500, color: amb.cor, opacity: 0.8 }}>{amb.subtitulo}</div>
                <div style={{ fontSize: '12px', color: 'var(--color-text-secondary)', lineHeight: 1.4 }}>{amb.descricao}</div>
              </button>
            ))}
          </div>
          <div style={{ textAlign: 'center', marginTop: '20px' }}>
            <button
              onClick={() => { storageRemove(sessionStorage, 'auth'); storageRemove(sessionStorage, 'ambulatorio'); setAutenticado(false); setAmbulatorio(null); }}
              style={{ fontSize: '12px', color: 'var(--color-text-tertiary)', background: 'transparent', border: 'none', cursor: 'pointer' }}
            >
              Sair
            </button>
          </div>
        </div>
      </div>
    );
  }

  if (patients === null) {
    return (
      <div style={{ padding: "3rem 1rem", textAlign: "center", color: "var(--color-text-secondary)" }}>
        <i className="ti ti-loader-2" style={{ fontSize: "28px", display: "block", marginBottom: "10px" }} aria-hidden="true"></i>
        Carregando pacientes...
      </div>
    );
  }

  async function createPatient() {
    const p = emptyPatient();
    setPatients(prev => [p, ...prev]);
    setActiveId(p.id);
    setActiveConsultaId(p.consultas[0].id);
    setActiveTab("ident");
    setMode("prontuario");
    setView("record");
    try {
      await savePatient(p, ambulatorio);
    } catch (e) {
      console.error(e);
    }
  }

  async function handleDeletePatient(id) {
    const now = new Date().toISOString();
    setPatients(prev => prev.map(p => p.id === id ? { ...p, deletedAt: now, updatedAt: now } : p));
    if (activeId === id) { setActiveId(null); setView("list"); }
    const target = (patients || []).find(p => p.id === id);
    if (target) {
      try { await savePatient({ ...target, deletedAt: now, updatedAt: now }, ambulatorio); } catch (e) { console.error(e); }
    }
  }

  async function restorePatient(id) {
    const now = new Date().toISOString();
    setPatients(prev => prev.map(p => p.id === id ? { ...p, deletedAt: null, updatedAt: now } : p));
    const target = (patients || []).find(p => p.id === id);
    if (target) {
      try { await savePatient({ ...target, deletedAt: null, updatedAt: now }, ambulatorio); } catch (e) { console.error(e); }
    }
  }

  async function permanentlyDeletePatient(id) {
    setPatients(prev => prev.filter(p => p.id !== id));
    try {
      await purgePatient(id, ambulatorio);
    } catch (e) {
      console.error("Erro ao excluir permanentemente:", e);
    }
  }

  // Move um paciente do ambulatório atual para o outro (CEMPRE ↔ Residência):
  // salva o registro completo na aba de destino e remove definitivamente da aba de origem.
  async function trocarLocalPaciente(id) {
    const target = (patients || []).find(p => p.id === id);
    if (!target) return;
    const novoAmbulatorio = ambulatorio === "cempre" ? "residencia" : "cempre";
    try {
      await savePatient(target, novoAmbulatorio);
      // O salvamento é "no-cors" (sem resposta legível): só apaga da origem depois de CONFIRMAR
      // que o paciente apareceu na lista do destino. Se não aparecer, aborta e nada é perdido.
      let confirmado = false;
      for (let tentativa = 0; tentativa < 4 && !confirmado; tentativa++) {
        await new Promise(r => setTimeout(r, tentativa === 0 ? 1200 : 1800));
        try {
          const listaDestino = await listPatients(novoAmbulatorio);
          confirmado = listaDestino.some(x => x && x.id === id);
        } catch (e) { /* tenta de novo */ }
      }
      if (!confirmado) {
        alert("Não foi possível confirmar que o paciente foi copiado para " + (novoAmbulatorio === "cempre" ? "CEMPRE" : "Residência") + ". Por segurança, ele NÃO foi removido de " + (ambulatorio === "cempre" ? "CEMPRE" : "Residência") + ". Verifique a conexão e tente de novo.");
        return;
      }
      await purgePatient(id, ambulatorio);
      setPatients(prev => (prev || []).filter(p => p.id !== id));
      if (activeId === id) { setActiveId(null); setView("list"); }
      alert(`Paciente movido para ${novoAmbulatorio === "cempre" ? "CEMPRE" : "Residência"} com sucesso.`);
    } catch (e) {
      console.error("Erro ao trocar paciente de local:", e);
      alert("Erro ao trocar o paciente de local. Verifique a conexão e tente novamente.");
    }
  }

  // ============================================================
  // REGISTRO DE FALTAS — cada paciente guarda um array "faltas" com
  // {id, data, observacao}, independente das consultas normais.
  // ============================================================
  function registrarFalta(id) {
    const target = (patients || []).find(p => p.id === id);
    if (!target) return;
    const novaFalta = { id: uid(), data: dataLocalISO(), observacao: "" };
    const atualizado = { ...target, faltas: [...(target.faltas || []), novaFalta] };
    setPatients(prev => (prev || []).map(p => p.id === id ? atualizado : p));
    persistPatient(atualizado);
  }

  function editarFalta(pacienteId, faltaId, novaObservacao) {
    const target = (patients || []).find(p => p.id === pacienteId);
    if (!target) return;
    const atualizado = { ...target, faltas: (target.faltas || []).map(f => f.id === faltaId ? { ...f, observacao: novaObservacao } : f) };
    setPatients(prev => (prev || []).map(p => p.id === pacienteId ? atualizado : p));
    persistPatient(atualizado);
  }

  function removerFalta(pacienteId, faltaId) {
    const target = (patients || []).find(p => p.id === pacienteId);
    if (!target) return;
    const atualizado = { ...target, faltas: (target.faltas || []).filter(f => f.id !== faltaId) };
    setPatients(prev => (prev || []).map(p => p.id === pacienteId ? atualizado : p));
    persistPatient(atualizado);
  }

  function openPatient(id) {
    setActiveId(id);
    setView("consultas");
  }

  function openConsulta(consultaId, m) {
    setActiveConsultaId(consultaId);
    setMode(m || "prontuario");
    setActiveTab("ident");
    setView("record");
  }

  function baixarBlob(blob, nome) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = nome;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 2000);
  }

  // Receita simples (Word) com a lista de medicações informada — inclui controladas, se estiverem na lista
  async function gerarReceitaWord(meds) {
    const i = activePatient.ident;
    const idade = calcIdade(i.dn);
    // Guarda a lista final para a "Lista de remédios simplificada"
    updateActiveConsulta(p => ({ ...p, ultimaReceitaMeds: meds }));
    const blob = await preencherReceitasDocx({
      nome: i.nome || "", prontuario: i.prontuario || "",
      maeNome: i.maeNome || "", idade: idade != null ? idade : "",
      sexo: i.sexo || "", medicacoes: transformarPosologiaTexto(meds.join("\n")),
    });
    baixarBlob(blob, nomeArquivoDocumento("RECEITA", i.nome));
  }

  function abrirAjusteReceita() {
    const medsLista = (activeConsulta?.medicacoesTexto || "").split("\n").filter(l => l.trim());
    setMedsEmUsoHeader(medsLista);
    setMedicacoesSelecionadasHeader(medsLista);
    setShowPrescricaoHeader(true);
  }

  // Receita em 1 clique: usa todas as medicações em uso da consulta (a janela "ajustar" continua disponível)
  async function gerarReceitaRapida() {
    const meds = (activeConsulta?.medicacoesTexto || "").split("\n").filter(l => l.trim());
    if (meds.length === 0) { abrirAjusteReceita(); return; }
    try { await gerarReceitaWord(meds); }
    catch (e) { alert("Erro ao gerar receita: " + e.message); }
  }

  function imprimirReceitaRapida() {
    const meds = (activeConsulta?.medicacoesTexto || "").split("\n").filter(l => l.trim());
    if (meds.length === 0) { alert("Nenhuma medicação na lista desta consulta."); return; }
    updateActiveConsulta(p => ({ ...p, ultimaReceitaMeds: meds }));
    setPrintDoc({ type: "receitaRapida", meds });
  }

  // Exames (Word): somente imagem/especiais, na folha de EXAME ESPECIAL (uma folha para cada). Laboratoriais não entram no Word.
  async function gerarExamesWord(sep) {
    const i = activePatient.ident;
    const idadeAtual = calcIdade(i.dn);
    const gerados = [];
    if (sep.especiais.length > 0) {
      const blob = await preencherExamesDocx({
        nome: i.nome || "", prontuario: i.prontuario || "",
        maeNome: i.maeNome || "", idade: idadeAtual != null ? idadeAtual : "",
        sexo: i.sexo || "", paginas: sep.especiais,
      });
      baixarBlob(blob, nomeArquivoDocumento("EXAMES ESPECIAIS", i.nome));
      gerados.push("especiais");
    }
    return gerados;
  }

  function abrirModalExames() {
    const examesTexto = (activeConsulta?.plano || {}).solicito || "";
    if (!examesTexto.trim()) { alert('Nenhum exame preenchido no campo "2. Solicito" do Plano ainda.'); return; }
    setItensExames(expandirItensExames(examesTexto));
    setShowExamesModal(true);
  }

  // Um clique: receita + receituário controlado (se houver controlada e médico/CRM salvos) + exames (se houver "Solicito")
  async function gerarTodosDocumentos() {
    if (!activePatient || !activeConsulta) return;
    const feitos = [];
    const avisos = [];
    const pausa = ms => new Promise(r => setTimeout(r, ms));
    try {
      const meds = (activeConsulta.medicacoesTexto || "").split("\n").filter(l => l.trim());
      if (meds.length > 0) { await gerarReceitaWord(meds); feitos.push("Receita"); await pausa(600); }
      else avisos.push("Receita: sem medicações na lista.");

      const controladas = detectarMedicacoesControladas(activeConsulta.medicacoesTexto);
      if (controladas.length > 0) {
        if (!medicoNomeCtrl.trim() || !medicoCrmCtrl.trim()) {
          avisos.push("Receituário controlado: preencha nome e CRM uma vez no botão \"Receituário Controlado\" (ficam salvos).");
        } else {
          const blobC = await preencherReceitaControladaDocx({
            medicoNome: medicoNomeCtrl, medicoCrm: medicoCrmCtrl, paciente: activePatient.ident?.nome || "",
            prescricao: transformarPosologiaTexto(controladas.map(m => m.linha).join("\n")),
          });
          baixarBlob(blobC, nomeArquivoDocumento("RECEITUARIO CONTROLADO", activePatient.ident?.nome));
          feitos.push("Receituário controlado"); await pausa(600);
        }
      }

      const examesTexto = (activeConsulta.plano || {}).solicito || "";
      if (examesTexto.trim()) {
        const gerados = await gerarExamesWord(separarExamesSelecionados(expandirItensExames(examesTexto)));
        if (gerados.length) feitos.push("Exames especiais (imagem e procedimentos)");
        else avisos.push("Exames: nenhum exame de imagem ou procedimento no pedido (laboratoriais não saem no Word).");
      } else avisos.push("Exames: campo \"2. Solicito\" do Plano vazio.");
    } catch (e) {
      avisos.push("Erro: " + e.message);
    }
    alert((feitos.length ? "Gerado: " + feitos.join(", ") + ".\n" : "Nada foi gerado.\n") + (avisos.length ? "\n" + avisos.join("\n") : ""));
  }

  function baixarReceitasWord(patient) {
    const idade = calcIdade(patient.ident.dn);
    const hoje = new Date().toLocaleDateString('pt-BR');
    const nomePaciente = patient.ident.nome || 'paciente';
    const nomeArquivo = 'RECEITAS - ' + nomePaciente.replace(/[^a-zA-ZÀ-ÿ0-9 ]/g, '').trim() + ' ' + hoje.replace(/\//g, '-') + '.docx';
    const salvarDrive = confirm('Deseja salvar também no Google Drive?\n\nPasta: PRONTUÁRIO CEMPRE - PACIENTES BRUNA / ' + nomePaciente.toUpperCase());

    preencherReceitasDocx({
      nome: nomePaciente,
      prontuario: patient.ident.prontuario || '',
      maeNome: patient.ident.maeNome || '',
      idade: idade != null ? idade : '',
      sexo: patient.ident.sexo || '',
      medicacoes: transformarPosologiaTexto((activeConsulta && activeConsulta.medicacoesTexto) || ''),
    }).then(async blob => {
      // Download local
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = nomeArquivo;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      // Upload Drive se confirmado
      if (salvarDrive) {
        try {
          alert('Enviando para o Drive... Aguarde alguns segundos.');
          const result = await salvarNoDrive(blob, nomePaciente, nomeArquivo);
          if (result.ok) {
            if (confirm('Salvo no Drive!\nPasta: PRONTUÁRIO CEMPRE - PACIENTES BRUNA / ' + nomePaciente.toUpperCase() + '\n\nClicar em OK para abrir o arquivo no Drive?')) {
              window.open(result.link, '_blank');
            }
          } else {
            alert('Erro ao salvar no Drive: ' + result.error);
          }
        } catch(e) {
          alert('Erro ao salvar no Drive: ' + e.message);
        }
      }
    }).catch(e => {
      console.error('Erro ao gerar receitas Word:', e);
      alert('Erro ao gerar o arquivo Word: ' + e.message);
    });
  }

  function baixarReceituarios(patient) {
    const idade = calcIdade(patient.ident.dn);
    const hoje = new Date().toLocaleDateString('pt-BR');
    const nomePaciente = patient.ident.nome || 'paciente';

    preencherExcel({
      nome: nomePaciente,
      prontuario: patient.ident.prontuario || '',
      maeNome: patient.ident.maeNome || '',
      idade: idade != null ? idade : '',
      sexo: patient.ident.sexo || '',
      data: hoje,
    }).then(blob => {
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Receituarios_' + nomePaciente.replace(/[^a-zA-ZÀ-ÿ0-9 ]/g, '').trim() + '_' + hoje.replace(/\//g, '-') + '.xlsm';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    }).catch(e => {
      console.error('Erro ao gerar Excel:', e);
      alert('Erro ao gerar o arquivo: ' + e.message);
    });
  }

  function createConsulta() {
    if (!activePatient) return;
    const ativas = activePatient.consultas.filter(c => !c.deletedAt);
    const sorted = [...ativas].sort((a, b) => new Date(b.data) - new Date(a.data));
    const ultima = sorted[0];
    const nova = emptyConsulta(ultima);
    updateActivePatient(p => ({ ...p, consultas: [...p.consultas, nova] }));
    openConsulta(nova.id, "prontuario");
  }

  function removeConsulta(consultaId) {
    const now = new Date().toISOString();
    updateActivePatient(p => ({ ...p, consultas: p.consultas.map(c => c.id === consultaId ? { ...c, deletedAt: now, updatedAt: now } : c) }));
  }

  function restoreConsulta(consultaId) {
    const now = new Date().toISOString();
    updateActivePatient(p => ({ ...p, consultas: p.consultas.map(c => c.id === consultaId ? { ...c, deletedAt: null, updatedAt: now } : c) }));
  }

  function restoreConsultaById(patientId, consultaId) {
    const now = new Date().toISOString();
    setPatients(prev => prev.map(p => p.id === patientId ? { ...p, consultas: p.consultas.map(c => c.id === consultaId ? { ...c, deletedAt: null, updatedAt: now } : c) } : p));
    const target = (patients || []).find(p => p.id === patientId);
    if (target) {
      const updated = { ...target, consultas: target.consultas.map(c => c.id === consultaId ? { ...c, deletedAt: null, updatedAt: now } : c) };
      savePatient(updated, ambulatorio).catch(e => console.error(e));
    }
  }

  function permanentlyDeleteConsulta(patientId, consultaId) {
    setPatients(prev => prev.map(p => p.id === patientId ? { ...p, consultas: p.consultas.filter(c => c.id !== consultaId) } : p));
    const target = (patients || []).find(p => p.id === patientId);
    if (target) {
      const updated = { ...target, consultas: target.consultas.filter(c => c.id !== consultaId) };
      savePatient(updated, ambulatorio).catch(e => console.error(e));
    }
  }

  const filteredPatients = (patients || []).filter(p => !p.deletedAt).filter(p => {
    const q = search.toLowerCase();
    return !q || (p.ident.nome || "").toLowerCase().includes(q) || (p.ident.prontuario || "").toLowerCase().includes(q);
  });

  const trashedPatients = (patients || []).filter(p => p.deletedAt);
  const trashedConsultasCount = (patients || []).reduce((acc, p) => acc + (p.consultas || []).filter(c => c.deletedAt).length, 0);

  return (
    <>
    <div id="app-main-content" style={{ width: "100%", zoom: zoomNivel }}>
      {avisoInatividade && (
        <div style={{ position: "fixed", inset: 0, zIndex: 100, background: "rgba(0,0,0,0.6)", display: "flex", alignItems: "center", justifyContent: "center" }}>
          <div style={{ background: "var(--color-background-primary)", borderRadius: "12px", padding: "24px", maxWidth: "380px", textAlign: "center" }}>
            <i className="ti ti-clock-exclamation" style={{ fontSize: "32px", color: "var(--color-text-warning)" }} aria-hidden="true"></i>
            <div style={{ fontWeight: 700, fontSize: "15px", marginTop: "10px" }}>Sessão prestes a expirar</div>
            <div style={{ fontSize: "13px", color: "var(--color-text-secondary)", marginTop: "6px" }}>
              Você ficou inativo por alguns minutos. Por segurança, a sessão será encerrada automaticamente em breve — clique abaixo para continuar.
            </div>
            <button
              onClick={() => { ultimaAtividade.current = Date.now(); setAvisoInatividade(false); }}
              style={{ marginTop: "16px", fontSize: "13px", padding: "8px 20px" }}
            >
              Continuar sessão
            </button>
          </div>
        </div>
      )}
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: "1.25rem", flexWrap: "wrap", gap: "8px" }}>
        <div>
          <h1 style={{ margin: 0 }}>{ambulatorio === 'cempre' ? 'AMBULATÓRIO DE GERIATRIA — CEMPRE' : 'AMBULATÓRIO DE GERIATRIA — HSE'}</h1>
          <p style={{ margin: "2px 0 0", fontSize: "13px", color: "var(--color-text-secondary)" }}>HSE-PE · dados salvos no Google Sheets</p>
          <SeletorAmbulatorioResidencia
            valor={nomeAmbResidencia}
            opcoes={opcoesAmbResidencia}
            onChange={atualizarNomeAmbResidencia}
            onAdicionarOpcao={adicionarOpcaoAmbResidencia}
          />
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: "10px" }}>
          <div style={{ display: "flex", alignItems: "center", gap: "2px", border: "0.5px solid var(--color-border-tertiary)", borderRadius: "6px", padding: "2px" }}>
            <button onClick={() => ajustarZoom(-0.05)} title="Diminuir tamanho da fonte" style={{ fontSize: "11px", padding: "2px 8px", border: "none", background: "transparent" }}>A-</button>
            <span style={{ fontSize: "10px", color: "var(--color-text-tertiary)", minWidth: "32px", textAlign: "center" }}>{Math.round(zoomNivel * 100)}%</span>
            <button onClick={() => ajustarZoom(0.05)} title="Aumentar tamanho da fonte" style={{ fontSize: "11px", padding: "2px 8px", border: "none", background: "transparent" }}>A+</button>
          </div>
          {saveStatus === "saving" && <Pill color="info"><i className="ti ti-loader-2" aria-hidden="true"></i>Salvando...</Pill>}
          {saveStatus === "saved" && <Pill color="success"><i className="ti ti-check" aria-hidden="true"></i>Salvo</Pill>}
          {saveStatus === "idle" && lastSaved && <span style={{ fontSize: "12px", color: "var(--color-text-tertiary)" }}>Salvo às {lastSaved.toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' })}</span>}
          {saveStatus === "error" && <Pill color="danger"><i className="ti ti-alert-triangle" aria-hidden="true"></i>Erro ao salvar</Pill>}
          {saveStatus === "offline" && <Pill color="warning"><i className="ti ti-cloud-off" aria-hidden="true"></i>Sem conexão — salvo localmente</Pill>}
          {statusConexao === "offline" && saveStatus !== "offline" && (
            <Pill color="warning"><i className="ti ti-wifi-off" aria-hidden="true"></i>Offline</Pill>
          )}
          {filaSincronizacaoQtd > 0 && (
            <span title="Alterações aguardando conexão para sincronizar" style={{ fontSize: "11px", color: "var(--color-text-warning)", display: "flex", alignItems: "center", gap: "3px" }}>
              <i className="ti ti-clock-hour-4" aria-hidden="true"></i>{filaSincronizacaoQtd} pendente(s)
            </span>
          )}
          <button onClick={() => { storageRemove(sessionStorage, 'ambulatorio'); setAmbulatorio(null); setPatients(null); setActiveId(null); setView("list"); }} style={{ fontSize: "12px", display: "flex", alignItems: "center", gap: "4px" }}>
            <i className="ti ti-switch-horizontal" aria-hidden="true"></i>Trocar
          </button>
          {view === "list" && (trashedPatients.length > 0 || trashedConsultasCount > 0) && (
            <button onClick={() => setView("trash")} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
              <i className="ti ti-trash" aria-hidden="true"></i>Lixeira
              <span style={{ fontSize: "11px", background: "var(--color-background-secondary)", borderRadius: "999px", padding: "1px 7px" }}>{trashedPatients.length + trashedConsultasCount}</span>
            </button>
          )}
          {view === "trash" && <button onClick={() => setView("list")}><i className="ti ti-arrow-left" aria-hidden="true" style={{marginRight:"4px"}}></i>Lista de pacientes</button>}
          {view === "consultas" && <button onClick={() => setView("list")}><i className="ti ti-arrow-left" aria-hidden="true" style={{marginRight:"4px"}}></i>Lista de pacientes</button>}
          {view === "record" && <button onClick={() => setView("consultas")}><i className="ti ti-arrow-left" aria-hidden="true" style={{marginRight:"4px"}}></i>Consultas do paciente</button>}
        </div>
      </div>

      {loadError && (
        <Alert type="danger">
          <div style={{ display: "flex", alignItems: "center", gap: "10px", flexWrap: "wrap" }}>
            <div style={{ flex: 1, minWidth: "220px" }}>
              <strong>A lista de pacientes NÃO foi carregada</strong> — os pacientes continuam salvos, mas não estão aparecendo agora ({loadError}). Não faça alterações nem troque pacientes de local até carregar de novo. Se persistir, verifique a internet e se o Apps Script está implantado como "Qualquer pessoa pode acessar".
            </div>
            <button onClick={() => setRecarregarTick(t => t + 1)} style={{ padding: "6px 14px" }}>
              <i className="ti ti-refresh" aria-hidden="true" style={{ marginRight: "4px" }}></i>Tentar novamente
            </button>
          </div>
        </Alert>
      )}

      {view === "list" && (
        <PatientList
          patients={filteredPatients}
          allPatients={patients}
          search={search}
          setSearch={setSearch}
          onOpen={openPatient}
          onCreate={createPatient}
          onDelete={handleDeletePatient}
          onTrocarLocal={trocarLocalPaciente}
          ambulatorio={ambulatorio}
          onRegistrarFalta={registrarFalta}
          onEditarFalta={editarFalta}
          onRemoverFalta={removerFalta}
        />
      )}

      {view === "trash" && (
        <TrashView
          trashedPatients={trashedPatients}
          patients={patients}
          onRestorePatient={restorePatient}
          onPermanentlyDeletePatient={permanentlyDeletePatient}
          onRestoreConsulta={restoreConsultaById}
          onPermanentlyDeleteConsulta={permanentlyDeleteConsulta}
        />
      )}

      {view === "consultas" && activePatient && (
        <ConsultasView
          patient={activePatient}
          onOpenConsulta={openConsulta}
          onCreateConsulta={createConsulta}
          onRemoveConsulta={removeConsulta}
          updatePatient={updateActivePatient}
        />
      )}

      {view === "record" && activePatient && activeConsulta && (
        <div>
          <div style={{ display: "flex", gap: "8px", marginBottom: "14px", flexWrap: "wrap", alignItems: "center" }}>
            <button onClick={() => setMode("prontuario")} style={{
              padding: "8px 16px", borderRadius: "8px", fontSize: "14px",
              border: mode === "prontuario" ? "0.5px solid var(--color-border-info)" : "0.5px solid var(--color-border-tertiary)",
              background: mode === "prontuario" ? "var(--color-background-info)" : "transparent",
              color: mode === "prontuario" ? "var(--color-text-info)" : "var(--color-text-primary)",
              display: "flex", alignItems: "center", gap: "6px"
            }}>
              <i className="ti ti-clipboard-text" aria-hidden="true"></i>Prontuário completo
            </button>
            <button
              onClick={async () => {
                try {
                  const texto = gerarTextoConsultaCompleta(activePatient, activeConsulta, ambulatorio, nomeAmbResidencia);
                  if (!texto.trim()) { alert('Não foi possível gerar o texto da consulta.'); return; }
                  const ok = await copiarTextoParaClipboard(texto);
                  if (ok) { setConsultaCopiada(true); setTimeout(() => setConsultaCopiada(false), 2500); }
                  else alert('Não foi possível copiar automaticamente. Use "Imprimir consulta completa" e selecione o texto.');
                } catch (e) {
                  alert('Erro ao copiar a consulta: ' + e.message);
                }
              }}
              title="Copia a consulta completa (mesmo conteúdo da versão de impressão) para colar em outro lugar"
              style={{
                padding: "8px 16px", borderRadius: "8px", fontSize: "14px",
                border: consultaCopiada ? "0.5px solid var(--color-border-success)" : "0.5px solid var(--color-border-tertiary)",
                background: consultaCopiada ? "var(--color-background-success)" : "transparent",
                color: consultaCopiada ? "var(--color-text-success)" : "var(--color-text-primary)",
                display: "flex", alignItems: "center", gap: "6px"
              }}
            >
              <i className={"ti " + (consultaCopiada ? "ti-check" : "ti-copy")} aria-hidden="true"></i>{consultaCopiada ? "Copiado!" : "Copiar consulta"}
            </button>
            <button
              onClick={gerarReceitaRapida}
              title="Gera a receita com todas as medicações em uso desta consulta"
              style={{
                padding: "8px 16px", borderRadius: "8px", fontSize: "14px",
                border: "0.5px solid var(--color-border-tertiary)",
                background: "transparent",
                color: "var(--color-text-primary)",
                display: "flex", alignItems: "center", gap: "6px"
              }}
            >
              <i className="ti ti-file-word" aria-hidden="true"></i>Gerar receita
            </button>
            <button onClick={abrirAjusteReceita} title="Escolher medicações, incluir adicionais ou favoritas" style={{ padding: "8px 10px", borderRadius: "8px", fontSize: "13px", border: "0.5px solid var(--color-border-tertiary)", background: "transparent", color: "var(--color-text-primary)", display: "flex", alignItems: "center", gap: "4px" }}>
              <i className="ti ti-adjustments" aria-hidden="true"></i>Ajustar
            </button>
            <button onClick={imprimirReceitaRapida} title="Imprimir a receita direto, sem abrir o Word" style={{ padding: "8px 10px", borderRadius: "8px", fontSize: "13px", border: "0.5px solid var(--color-border-tertiary)", background: "transparent", color: "var(--color-text-primary)", display: "flex", alignItems: "center", gap: "4px" }}>
              <i className="ti ti-printer" aria-hidden="true"></i>Imprimir
            </button>
            <button onClick={gerarTodosDocumentos} title="Gera receita, receituário controlado (se houver) e exames de uma vez" style={{ padding: "8px 14px", borderRadius: "8px", fontSize: "14px", fontWeight: 600, border: "0.5px solid var(--color-border-info)", background: "var(--color-background-info)", color: "var(--color-text-info)", display: "flex", alignItems: "center", gap: "6px" }}>
              <i className="ti ti-files" aria-hidden="true"></i>Gerar documentos da consulta
            </button>
            {(() => {
              const controladasAtuais = detectarMedicacoesControladas(activeConsulta?.medicacoesTexto);
              const temControladas = controladasAtuais.length > 0;
              return (
                <button
                  onClick={() => {
                    if (!temControladas) { alert('Nenhuma medicação controlada identificada na lista de medicações desta consulta.\n\nSe você usa uma marca comercial que não está sendo reconhecida, digite o nome genérico (ex: "Clonazepam" em vez de outra marca) ou avise para eu adicionar o reconhecimento dessa marca.'); return; }
                    setPrescricaoCtrlTexto(transformarPosologiaTexto(controladasAtuais.map(m => m.linha).join("\n")));
                    setShowReceitaControlada(true);
                  }}
                  style={{
                    padding: "8px 16px", borderRadius: "8px", fontSize: "14px",
                    border: `0.5px solid ${temControladas ? "var(--color-border-warning)" : "var(--color-border-tertiary)"}`,
                    background: temControladas ? "var(--color-background-warning)" : "transparent",
                    color: temControladas ? "var(--color-text-warning)" : "var(--color-text-primary)",
                    display: "flex", alignItems: "center", gap: "6px",
                    opacity: temControladas ? 1 : 0.7,
                  }}
                  title={temControladas ? "" : "Nenhuma medicação controlada detectada na lista de medicações desta consulta"}
                >
                  <i className="ti ti-shield-lock" aria-hidden="true"></i>Receituário Controlado{temControladas ? ` (${controladasAtuais.length})` : ""}
                </button>
              );
            })()}
            <button
              onClick={() => baixarReceituarios(activePatient)}
              style={{
                padding: "8px 16px", borderRadius: "8px", fontSize: "14px",
                border: "0.5px solid var(--color-border-tertiary)",
                background: "transparent",
                color: "var(--color-text-primary)",
                display: "flex", alignItems: "center", gap: "6px"
              }}
            >
              <i className="ti ti-file-spreadsheet" aria-hidden="true"></i>Receituários (Excel)
            </button>
            <button
              disabled={gerandoExames}
              onClick={abrirModalExames}
              style={{
                padding: "8px 16px", borderRadius: "8px", fontSize: "14px",
                border: "0.5px solid var(--color-border-tertiary)",
                background: "transparent",
                color: "var(--color-text-primary)",
                display: "flex", alignItems: "center", gap: "6px",
                opacity: gerandoExames ? 0.6 : 1,
              }}
            >
              <i className={gerandoExames ? "ti ti-loader-2" : "ti ti-file-word"} aria-hidden="true"></i>{gerandoExames ? "Gerando..." : "Solicitação de exames (Word)"}
            </button>
          </div>
          <div style={{ fontSize: "14px", fontWeight: 500, marginBottom: "10px" }}>
            {activePatient.ident.nome || "Paciente sem nome"}
            {activePatient.ident.prontuario && <span style={{ color: "var(--color-text-tertiary)", fontWeight: 400 }}> · prontuário {activePatient.ident.prontuario}</span>}
            <span style={{ color: "var(--color-text-tertiary)", fontWeight: 400 }}> · consulta de {fmtDate(activeConsulta.data)}</span>
          </div>

          {mode === "prontuario" && (
            <ErrorBoundary onVoltar={() => { setView("list"); setActiveId(null); }}>
              <RecordView patient={activePatient} updatePatient={updateActivePatient} consulta={activeConsulta} updateConsulta={updateActiveConsulta} activeTab={activeTab} setActiveTab={setActiveTab} onPrint={setPrintDoc} onSave={() => activePatient && persistPatient(activePatient)} />
            </ErrorBoundary>
          )}
        </div>
      )}
    </div>

      {printDoc && (
        <ErrorBoundary onVoltar={() => setPrintDoc(null)}>
          <PrintDocRenderer doc={printDoc} patient={activePatient} consulta={activeConsulta} onClose={() => setPrintDoc(null)} ambulatorio={ambulatorio} nomeAmbulatorioSelecionado={nomeAmbResidencia} />
        </ErrorBoundary>
      )}

      {showPrescricaoHeader && activePatient && (
        <div style={{ position: "fixed", inset: 0, zIndex: 60, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "center", justifyContent: "center", padding: "24px", overflowY: "auto" }}>
          <div style={{ background: "var(--color-background-primary)", borderRadius: "12px", width: "100%", maxWidth: "560px", padding: "24px", maxHeight: "90vh", overflowY: "auto" }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "16px" }}>
              <div style={{ fontWeight: 600, fontSize: "15px" }}>📋 Gerar receita (Word)</div>
              <button onClick={() => { setShowPrescricaoHeader(false); setMedicacoesAdicionaisHeader(""); }}><i className="ti ti-x" aria-hidden="true"></i></button>
            </div>

            {/* BANCO DE MEDICAÇÕES FAVORITAS */}
            <FavoritosMedicacoes
              onInserir={(texto) => setMedicacoesAdicionaisHeader(prev => prev ? prev + "\n" + texto : texto)}
            />

            {medsEmUsoHeader.length > 0 && (
              <div style={{ marginBottom: "14px" }}>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", gap: "8px", marginBottom: "8px" }}>
                  <div style={{ fontSize: "13px", fontWeight: 600 }}>Medicações em uso — selecione as que entram na receita:</div>
                  <div style={{ display: "flex", gap: "6px", flexShrink: 0 }}>
                    <button type="button" style={{ fontSize: "11px" }} onClick={() => setMedicacoesSelecionadasHeader(medsEmUsoHeader)}>Todas</button>
                    <button type="button" style={{ fontSize: "11px" }} onClick={() => setMedicacoesSelecionadasHeader([])}>Nenhuma</button>
                  </div>
                </div>
                {medsEmUsoHeader.map((med, i) => {
                  const marcada = medicacoesSelecionadasHeader.includes(med);
                  return (
                    <label key={i} style={{ display: "flex", alignItems: "flex-start", gap: "8px", fontSize: "13px", marginBottom: "6px", cursor: "pointer" }}>
                      <input type="checkbox" checked={marcada} onChange={e => {
                        setMedicacoesSelecionadasHeader(prev =>
                          e.target.checked ? (prev.includes(med) ? prev : [...prev, med]) : prev.filter(m => m !== med)
                        );
                      }} style={{ marginTop: "2px" }} />
                      <span>
                        {med}
                      </span>
                    </label>
                  );
                })}
              </div>
            )}
            <Field label="Medicações adicionais (opcional — uma por linha)">
              <textarea rows={4} value={medicacoesAdicionaisHeader} onChange={e => setMedicacoesAdicionaisHeader(e.target.value)} placeholder="Ex: Dipirona 500mg - 1cp se dor ou febre..." />
            </Field>
            {(() => {
              const todasMedsPreview = [...medicacoesSelecionadasHeader, ...medicacoesAdicionaisHeader.split("\n").filter(l => l.trim())];
              if (todasMedsPreview.length === 0) return null;
              return (
                <div style={{ marginTop: "10px", marginBottom: "4px" }}>
                  <div style={{ fontSize: "12px", fontWeight: 600, marginBottom: "6px", color: "var(--color-text-secondary)" }}>
                    <i className="ti ti-eye" aria-hidden="true"></i> Prévia de como sairá na receita:
                  </div>
                  <div style={{ display: "flex", flexDirection: "column", gap: "6px", maxHeight: "160px", overflowY: "auto" }}>
                    {todasMedsPreview.map((linha, i) => {
                      const motivo = motivoNaoConversaoPosologia(linha);
                      const convertido = converterPosologiaParaFrase(linha);
                      const foiConvertido = convertido !== linha;
                      return (
                        <div key={i} style={{ fontSize: "11px", padding: "6px 8px", borderRadius: "6px", background: "var(--color-background-secondary)" }}>
                          {foiConvertido ? (
                            <span style={{ whiteSpace: "pre-wrap" }}>{convertido}</span>
                          ) : (
                            <span>
                              {linha}
                              {motivo && <span style={{ color: "var(--color-text-warning)" }}> — 🛈 mantido como está ({motivo})</span>}
                            </span>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </div>
              );
            })()}
            <div style={{ display: "flex", gap: "8px", justifyContent: "flex-end", marginTop: "12px" }}>
              <button onClick={() => { setShowPrescricaoHeader(false); setMedicacoesAdicionaisHeader(""); }} style={{ fontSize: "13px" }}>Cancelar</button>
              <button onClick={() => {
                const todasMeds = [...medicacoesSelecionadasHeader, ...medicacoesAdicionaisHeader.split("\n").filter(l => l.trim())];
                if (todasMeds.length === 0) { alert("Selecione ao menos uma medicação."); return; }
                updateActiveConsulta(p => ({ ...p, ultimaReceitaMeds: todasMeds }));
                setShowPrescricaoHeader(false);
                setMedicacoesAdicionaisHeader("");
                setPrintDoc({ type: "receitaRapida", meds: todasMeds });
              }} style={{ fontSize: "13px", display: "flex", alignItems: "center", gap: "6px" }}>
                <i className="ti ti-printer" aria-hidden="true"></i>Imprimir
              </button>
              <button onClick={() => {
                const todasMeds = [...medicacoesSelecionadasHeader, ...medicacoesAdicionaisHeader.split("\n").filter(l => l.trim())];
                if (todasMeds.length === 0) { alert("Selecione ao menos uma medicação."); return; }
                gerarReceitaWord(todasMeds).then(() => {
                  setShowPrescricaoHeader(false);
                  setMedicacoesAdicionaisHeader("");
                }).catch(e => alert("Erro ao gerar receita: " + e.message));
              }} style={{ fontSize: "13px", display: "flex", alignItems: "center", gap: "6px" }}>
                <i className="ti ti-file-word" aria-hidden="true"></i>Baixar receita Word
              </button>
            </div>
          </div>
        </div>
      )}
      {showReceitaControlada && activePatient && activeConsulta && (() => {
        const medicacoesControladasAtual = detectarMedicacoesControladas(activeConsulta.medicacoesTexto);
        const prescricaoSugerida = transformarPosologiaTexto(medicacoesControladasAtual.map(m => m.linha).join("\n"));
        const prescricaoCtrlFinal = prescricaoCtrlTexto;
        return (
          <div style={{ position: "fixed", inset: 0, zIndex: 60, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "center", justifyContent: "center", padding: "24px", overflowY: "auto" }}>
            <div style={{ background: "var(--color-background-primary)", borderRadius: "12px", width: "100%", maxWidth: "560px", padding: "24px", maxHeight: "90vh", overflowY: "auto" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "16px" }}>
                <div style={{ fontWeight: 600, fontSize: "15px" }}>🔒 Receituário de Controle Especial</div>
                <button onClick={() => setShowReceitaControlada(false)}><i className="ti ti-x" aria-hidden="true"></i></button>
              </div>
              <p style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginTop: 0 }}>
                Gera 2 vias idênticas (1ª via farmácia, 2ª via paciente) no layout oficial HSE. Confira os dados antes de gerar — a responsabilidade pelo enquadramento e preenchimento correto é do prescritor.
              </p>
              <div style={{ fontSize: "12px", marginBottom: "10px" }}>
                <strong>Medicações controladas detectadas:</strong> {medicacoesControladasAtual.map((m, i) => (
                  <span key={i} style={{ marginRight: "8px" }}>{m.nome} (Lista {m.lista})</span>
                ))}
              </div>
              <Row cols="1fr 1fr">
                <Field label="Nome completo do médico"><input value={medicoNomeCtrl} onChange={e => salvarMedicoNomeCtrl(e.target.value)} placeholder="Dra. Bruna Maia" /></Field>
                <Field label="CRM/UF"><input value={medicoCrmCtrl} onChange={e => salvarMedicoCrmCtrl(e.target.value)} placeholder="Ex: 12345 PE" /></Field>
              </Row>
              <Field label="Prescrição (edite se necessário — apague as linhas que não devem entrar)">
                <textarea rows={8} value={prescricaoCtrlTexto} onChange={e => setPrescricaoCtrlTexto(e.target.value)} />
                <button type="button" style={{ fontSize: "11px", marginTop: "4px" }} onClick={() => setPrescricaoCtrlTexto(prescricaoSugerida)}>Restaurar sugestão automática</button>
              </Field>
              <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginBottom: "10px" }}>
                Campo "Endereço" do paciente e demais campos manuais (identificação do comprador/fornecedor) ficam em branco no documento para preenchimento no ato da dispensação, conforme o modelo oficial.
              </div>
              <div style={{ display: "flex", gap: "8px", justifyContent: "flex-end" }}>
                <button onClick={() => setShowReceitaControlada(false)} style={{ fontSize: "13px" }}>Cancelar</button>
                <button
                  disabled={gerandoReceitaControlada}
                  onClick={async () => {
                    if (!medicoNomeCtrl.trim() || !medicoCrmCtrl.trim()) { alert("Preencha nome do médico e CRM/UF antes de gerar."); return; }
                    if (!prescricaoCtrlFinal.trim()) { alert("A prescrição está vazia. Use \"Restaurar sugestão automática\" ou digite a prescrição."); return; }
                    setGerandoReceitaControlada(true);
                    try {
                      const blob = await preencherReceitaControladaDocx({
                        medicoNome: medicoNomeCtrl, medicoCrm: medicoCrmCtrl, paciente: activePatient?.ident?.nome || "", prescricao: prescricaoCtrlFinal,
                      });
                      const url = URL.createObjectURL(blob);
                      const a = document.createElement('a');
                      a.href = url;
                      a.download = nomeArquivoDocumento("RECEITUARIO CONTROLADO", activePatient?.ident?.nome);
                      a.click();
                      URL.revokeObjectURL(url);
                      setShowReceitaControlada(false);
                    } catch (e) {
                      console.error(e);
                      alert('Erro ao gerar receituário controlado: ' + e.message);
                    } finally {
                      setGerandoReceitaControlada(false);
                    }
                  }}
                  style={{ fontSize: "13px", display: "flex", alignItems: "center", gap: "6px", opacity: gerandoReceitaControlada ? 0.6 : 1 }}
                >
                  <i className={gerandoReceitaControlada ? "ti ti-loader-2" : "ti ti-file-word"} aria-hidden="true"></i>{gerandoReceitaControlada ? "Gerando..." : "Baixar Word (2 vias)"}
                </button>
              </div>
            </div>
          </div>
        );
      })()}
      {showExamesModal && activePatient && (() => {
        const atualizar = (id, patch) => setItensExames(prev => prev.map(x => x.id === id ? { ...x, ...patch } : x));
        const sepPrev = separarExamesSelecionados(itensExames);
        const totalFolhas = contarFolhasExames(sepPrev);
        const labs = itensExames.filter(x => x.grupo === "lab");
        const esp = itensExames.filter(x => x.grupo !== "lab");
        const linhaItem = (it) => (
          <div key={it.id} style={{ display: "flex", alignItems: "center", gap: "6px", marginBottom: "4px" }}>
            <input type="checkbox" checked={it.marcado} onChange={e => atualizar(it.id, { marcado: e.target.checked })} />
            <input value={it.texto} onChange={e => atualizar(it.id, { texto: e.target.value })} style={{ flex: 1, fontSize: "12px" }} />
            <button type="button" title={it.grupo === "lab" ? "Mover para folha de exame especial" : "Mover para a folha de receita"} onClick={() => atualizar(it.id, { grupo: it.grupo === "lab" ? "esp" : "lab" })} style={{ fontSize: "11px" }}>↔</button>
          </div>
        );
        const fechar = () => setShowExamesModal(false);
        return (
          <div style={{ position: "fixed", inset: 0, zIndex: 60, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "center", justifyContent: "center", padding: "24px", overflowY: "auto" }}>
            <div style={{ background: "var(--color-background-primary)", borderRadius: "12px", width: "100%", maxWidth: "620px", padding: "24px", maxHeight: "90vh", overflowY: "auto" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "12px" }}>
                <div style={{ fontWeight: 600, fontSize: "15px" }}>🧪 Solicitação de exames</div>
                <button onClick={fechar}><i className="ti ti-x" aria-hidden="true"></i></button>
              </div>
              <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "12px" }}>
                Desmarque o que não quer pedir, edite o texto, ou use ↔ para mudar o exame de folha. O Word gera os exames de imagem e procedimentos (uma folha para cada). Os laboratoriais saem só em Imprimir, na folha de receita.
              </div>
              {labs.length > 0 && (
                <div style={{ marginBottom: "14px" }}>
                  <div style={{ fontSize: "13px", fontWeight: 600, marginBottom: "6px" }}>Laboratoriais — só Imprimir (folha de receita)</div>
                  {labs.map(linhaItem)}
                </div>
              )}
              {esp.length > 0 && (
                <div style={{ marginBottom: "14px" }}>
                  <div style={{ fontSize: "13px", fontWeight: 600, marginBottom: "6px" }}>Imagem e procedimentos — Word e Imprimir (folha de exame especial, uma para cada)</div>
                  {esp.map(linhaItem)}
                </div>
              )}
              <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "10px" }}>
                Serão geradas <strong>{totalFolhas}</strong> folha(s): {Math.ceil(sepPrev.labs.length / MAX_LABS_POR_FOLHA)} de receita (laboratoriais) + {sepPrev.especiais.length} de exame especial.
              </div>
              <div style={{ display: "flex", gap: "8px", justifyContent: "flex-end" }}>
                <button onClick={fechar} style={{ fontSize: "13px" }}>Cancelar</button>
                <button
                  disabled={totalFolhas === 0}
                  onClick={() => { fechar(); setPrintDoc({ type: "examesRapido", labs: sepPrev.labs, especiais: sepPrev.especiais }); }}
                  style={{ fontSize: "13px", display: "flex", alignItems: "center", gap: "6px" }}
                >
                  <i className="ti ti-printer" aria-hidden="true"></i>Imprimir
                </button>
                <button
                  disabled={gerandoExames || sepPrev.especiais.length === 0}
                  onClick={async () => {
                    setGerandoExames(true);
                    try { await gerarExamesWord(sepPrev); fechar(); }
                    catch (e) { console.error(e); alert("Erro ao gerar solicitação de exames: " + e.message); }
                    finally { setGerandoExames(false); }
                  }}
                  style={{ fontSize: "13px", display: "flex", alignItems: "center", gap: "6px", opacity: gerandoExames ? 0.6 : 1 }}
                >
                  <i className={gerandoExames ? "ti ti-loader-2" : "ti ti-file-word"} aria-hidden="true"></i>{gerandoExames ? "Gerando..." : "Baixar Word"}
                </button>
              </div>
            </div>
          </div>
        );
      })()}
    </>
  );
}

// ============================================================
// BUSCA NO HISTÓRICO — pergunta livre sobre o paciente
// ============================================================
function BuscaHistoricoPaciente({ patient }) {
  const [pergunta, setPergunta] = useState("");
  const [resultados, setResultados] = useState(null);

  function buscar() {
    const termo = pergunta.trim().toLowerCase();
    if (!termo) { setResultados(null); return; }

    // Extrai palavras-chave relevantes (remove palavras comuns de pergunta)
    const stopwords = new Set(["quando","foi","a","o","de","do","da","que","ele","ela","fez","teve","tem","última","ultima","vez","qual","quais","como","está","esta","pra","para","no","na","em","com","um","uma"]);
    const palavras = termo.split(/\s+/).filter(p => p.length > 2 && !stopwords.has(p));

    if (palavras.length === 0) { setResultados([]); return; }

    const consultas = [...(patient.consultas || [])].filter(c => !c.deletedAt).sort((a, b) => new Date(b.data) - new Date(a.data));
    const achados = [];

    consultas.forEach(c => {
      // Campos de texto onde buscar
      const camposBusca = [
        { label: "Queixas", texto: c.queixas || "" },
        { label: "Exames/Labs", texto: c.labsTexto || "" },
        { label: "Imagem/outros", texto: c.imagemTexto || "" },
        { label: "Medicações", texto: c.medicacoesTexto || "" },
        { label: "Plano — Ajuste", texto: (c.plano || {}).ajuste || "" },
        { label: "Plano — Solicito", texto: (c.plano || {}).solicito || "" },
        { label: "Plano — Orientações", texto: (c.plano || {}).orientacoes || "" },
      ];
      // Rastreio geral e específico (arrays com data + resultado)
      Object.entries(c.rastreioGeral || {}).forEach(([nome, registros]) => {
        (Array.isArray(registros) ? registros : []).forEach(r => {
          camposBusca.push({ label: `Rastreio: ${nome}`, texto: `${r.resultado || ""}`, data: r.data });
        });
      });
      Object.entries(c.rastreioEspecifico || {}).forEach(([nome, registros]) => {
        (Array.isArray(registros) ? registros : []).forEach(r => {
          camposBusca.push({ label: `Rastreio: ${nome.split("::")[1] || nome}`, texto: `${r.resultado || ""}`, data: r.data });
        });
      });

      camposBusca.forEach(campo => {
        const textoLower = campo.texto.toLowerCase();
        const bateu = palavras.some(p => textoLower.includes(p));
        if (bateu && campo.texto.trim()) {
          achados.push({
            data: campo.data || c.data,
            campo: campo.label,
            trecho: campo.texto.length > 200 ? campo.texto.slice(0, 200) + "..." : campo.texto,
          });
        }
      });
    });

    // Ordena por data mais recente primeiro
    achados.sort((a, b) => new Date(b.data) - new Date(a.data));
    setResultados(achados);
  }

  return (
    <div style={{ marginBottom: "16px", border: "0.5px solid var(--color-border-tertiary)", borderRadius: "8px", padding: "12px" }}>
      <div style={{ fontSize: "13px", fontWeight: 600, marginBottom: "8px", display: "flex", alignItems: "center", gap: "6px" }}>
        <i className="ti ti-search" aria-hidden="true"></i>Buscar no histórico deste paciente
      </div>
      <div style={{ display: "flex", gap: "8px" }}>
        <input
          value={pergunta}
          onChange={e => setPergunta(e.target.value)}
          onKeyDown={e => e.key === "Enter" && buscar()}
          placeholder='Ex: "colonoscopia", "quando foi o último TSH", "queda"...'
          style={{ flex: 1 }}
        />
        <button onClick={buscar} style={{ fontSize: "13px" }}>Buscar</button>
      </div>

      {resultados !== null && (
        <div style={{ marginTop: "12px" }}>
          {resultados.length === 0 ? (
            <div style={{ fontSize: "12px", color: "var(--color-text-tertiary)" }}>Nenhum resultado encontrado para "{pergunta}" no histórico deste paciente.</div>
          ) : (
            <div style={{ display: "grid", gap: "8px", maxHeight: "300px", overflowY: "auto" }}>
              <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)" }}>{resultados.length} resultado(s) encontrado(s):</div>
              {resultados.map((r, i) => (
                <div key={i} style={{ background: "var(--color-background-secondary)", borderRadius: "6px", padding: "8px 10px", fontSize: "12px" }}>
                  <div style={{ fontWeight: 600, color: "var(--color-text-info)" }}>{fmtDate(r.data)} — {r.campo}</div>
                  <div style={{ marginTop: "2px", whiteSpace: "pre-wrap" }}>{r.trecho}</div>
                </div>
              ))}
            </div>
          )}
        </div>
      )}
    </div>
  );
}

function ConsultasView({ patient, onOpenConsulta, onCreateConsulta, onRemoveConsulta, updatePatient }) {
  const consultas = [...(patient.consultas || [])].filter(c => !c.deletedAt).sort((a, b) => new Date(b.data) - new Date(a.data));
  return (
    <div>
      <div style={{ fontSize: "15px", fontWeight: 500, marginBottom: "4px" }}>{patient.ident.nome || "Paciente sem nome"}</div>
      <div style={{ fontSize: "13px", color: "var(--color-text-secondary)", marginBottom: "16px" }}>
        {patient.ident.prontuario ? `Prontuário ${patient.ident.prontuario}` : "Sem prontuário"}
        {calcIdade(patient.ident.dn) != null && ` · ${calcIdade(patient.ident.dn)} anos`}
      </div>
      <button onClick={onCreateConsulta} style={{ display: "flex", alignItems: "center", gap: "6px", marginBottom: "14px" }}>
        <i className="ti ti-plus" aria-hidden="true"></i>Nova consulta
      </button>
      <BuscaHistoricoPaciente patient={patient} />
      <GraficoEvolucao patient={patient} />
      <div style={{ display: "grid", gap: "8px" }}>
        {consultas.map(c => {
          const numProblemas = Object.values(c.problemas || {}).filter(Boolean).length + (c.problemasCustom || []).filter(x => x.checked).length;
          const numPendencias = (c.pendencias || []).filter(x => !x.done).length;
          return (
            <div key={c.id} style={{ border: "0.5px solid var(--color-border-tertiary)", borderRadius: "12px", padding: "12px 16px", display: "flex", alignItems: "center", justifyContent: "space-between", background: "var(--color-background-primary)" }}>
              <div onClick={() => onOpenConsulta(c.id, "prontuario")} style={{ cursor: "pointer", flex: 1 }}>
                <div style={{ fontWeight: 500, fontSize: "15px" }}>Consulta de {fmtDate(c.data)}</div>
                <div style={{ fontSize: "13px", color: "var(--color-text-secondary)", marginTop: "2px" }}>
                  {numProblemas > 0 && `${numProblemas} comorbidade(s)`}
                  {numPendencias > 0 && ` · ${numPendencias} pendência(s)`}
                  {numProblemas === 0 && numPendencias === 0 && "Sem dados preenchidos ainda"}
                </div>
              </div>
              <div style={{ display: "flex", gap: "6px" }}>
                <button onClick={() => onOpenConsulta(c.id, "prontuario")} aria-label="Abrir consulta"><i className="ti ti-clipboard-text" aria-hidden="true"></i></button>
                <button onClick={() => onOpenConsulta(c.id, "prontuario")} aria-label="Abrir consulta"><i className="ti ti-edit" aria-hidden="true"></i></button>
                <button onClick={() => { if (confirm("Mover esta consulta para a lixeira? Você poderá restaurá-la em até 30 dias.")) onRemoveConsulta(c.id); }} aria-label="Excluir"><i className="ti ti-trash" aria-hidden="true"></i></button>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

function diasRestantes(deletedAt) {
  const TRINTA_DIAS_MS = 30 * 24 * 60 * 60 * 1000;
  const decorrido = Date.now() - new Date(deletedAt).getTime();
  const restante = TRINTA_DIAS_MS - decorrido;
  return Math.max(0, Math.ceil(restante / (24 * 60 * 60 * 1000)));
}

function TrashView({ trashedPatients, patients, onRestorePatient, onPermanentlyDeletePatient, onRestoreConsulta, onPermanentlyDeleteConsulta }) {
  const patientesComConsultasNaLixeira = (patients || [])
    .filter(p => !p.deletedAt)
    .map(p => ({ patient: p, consultasLixeira: (p.consultas || []).filter(c => c.deletedAt) }))
    .filter(x => x.consultasLixeira.length > 0);

  const vazio = trashedPatients.length === 0 && patientesComConsultasNaLixeira.length === 0;

  return (
    <div>
      <Alert type="info">Itens excluídos ficam aqui por 30 dias antes de serem removidos definitivamente. Você pode restaurá-los a qualquer momento dentro desse prazo.</Alert>

      {vazio && (
        <div style={{ textAlign: "center", padding: "3rem 1rem", color: "var(--color-text-secondary)" }}>
          <i className="ti ti-trash" style={{ fontSize: "32px", display: "block", marginBottom: "8px" }} aria-hidden="true"></i>
          A lixeira está vazia.
        </div>
      )}

      {trashedPatients.length > 0 && (
        <SectionCard title="Pacientes excluídos" icon="ti-user-off">
          <div style={{ display: "grid", gap: "8px" }}>
            {trashedPatients.map(p => {
              const dias = diasRestantes(p.deletedAt);
              return (
                <div key={p.id} style={{ border: "0.5px solid var(--color-border-tertiary)", borderRadius: "12px", padding: "12px 16px", display: "flex", alignItems: "center", justifyContent: "space-between", background: "var(--color-background-primary)" }}>
                  <div style={{ flex: 1 }}>
                    <div style={{ fontWeight: 500, fontSize: "15px" }}>{p.ident.nome || "Paciente sem nome"}</div>
                    <div style={{ fontSize: "13px", color: "var(--color-text-secondary)", marginTop: "2px" }}>
                      {p.ident.prontuario ? `Prontuário ${p.ident.prontuario}` : "Sem prontuário"} · {(p.consultas || []).length} consulta(s)
                      {" · "}
                      <span style={{ color: dias <= 5 ? "var(--color-text-danger)" : "inherit" }}>
                        {dias > 0 ? `exclusão definitiva em ${dias} dia(s)` : "será removido em breve"}
                      </span>
                    </div>
                  </div>
                  <div style={{ display: "flex", gap: "6px" }}>
                    <button onClick={() => onRestorePatient(p.id)} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                      <i className="ti ti-rotate" aria-hidden="true"></i>Restaurar
                    </button>
                    <button onClick={() => { if (confirm("Excluir definitivamente este paciente? Essa ação não pode ser desfeita.")) onPermanentlyDeletePatient(p.id); }} aria-label="Excluir definitivamente">
                      <i className="ti ti-trash-x" aria-hidden="true"></i>
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        </SectionCard>
      )}

      {patientesComConsultasNaLixeira.length > 0 && (
        <SectionCard title="Consultas excluídas" icon="ti-calendar-off">
          <div style={{ display: "grid", gap: "8px" }}>
            {patientesComConsultasNaLixeira.map(({ patient, consultasLixeira }) => (
              <div key={patient.id}>
                <div style={{ fontWeight: 500, fontSize: "14px", marginBottom: "6px" }}>{patient.ident.nome || "Paciente sem nome"}</div>
                {consultasLixeira.map(c => {
                  const dias = diasRestantes(c.deletedAt);
                  return (
                    <div key={c.id} style={{ border: "0.5px solid var(--color-border-tertiary)", borderRadius: "12px", padding: "12px 16px", display: "flex", alignItems: "center", justifyContent: "space-between", background: "var(--color-background-primary)", marginBottom: "8px" }}>
                      <div style={{ flex: 1 }}>
                        <div style={{ fontWeight: 500, fontSize: "14px" }}>Consulta de {fmtDate(c.data)}</div>
                        <div style={{ fontSize: "13px", color: "var(--color-text-secondary)", marginTop: "2px" }}>
                          <span style={{ color: dias <= 5 ? "var(--color-text-danger)" : "inherit" }}>
                            {dias > 0 ? `exclusão definitiva em ${dias} dia(s)` : "será removida em breve"}
                          </span>
                        </div>
                      </div>
                      <div style={{ display: "flex", gap: "6px" }}>
                        <button onClick={() => onRestoreConsulta(patient.id, c.id)} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
                          <i className="ti ti-rotate" aria-hidden="true"></i>Restaurar
                        </button>
                        <button onClick={() => { if (confirm("Excluir definitivamente esta consulta? Essa ação não pode ser desfeita.")) onPermanentlyDeleteConsulta(patient.id, c.id); }} aria-label="Excluir definitivamente">
                          <i className="ti ti-trash-x" aria-hidden="true"></i>
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            ))}
          </div>
        </SectionCard>
      )}
    </div>
  );
}

// ============================================================
// LISTA DE FALTANTES — agrega faltas registradas de todos os pacientes,
// com texto editável por linha (data + observação livre) e opção de remover.
// ============================================================
function ListaFaltantes({ patients, onEditarFalta, onRemoverFalta }) {
  const todasFaltas = [];
  (patients || []).forEach(p => {
    (p.faltas || []).forEach(f => {
      todasFaltas.push({ ...f, pacienteId: p.id, pacienteNome: p.ident?.nome || "Sem nome", prontuario: p.ident?.prontuario || "" });
    });
  });
  todasFaltas.sort((a, b) => new Date(b.data) - new Date(a.data));

  return (
    <SectionCard title={`Lista de faltantes (${todasFaltas.length})`} icon="ti-user-x" defaultOpen={true}>
      {todasFaltas.length === 0 ? (
        <div style={{ fontSize: "13px", color: "var(--color-text-tertiary)" }}>
          Nenhuma falta registrada. Use o botão "Registrar falta" ao lado do nome do paciente na lista.
        </div>
      ) : (
        <div style={{ display: "grid", gap: "6px" }}>
          {todasFaltas.map(f => (
            <div key={f.id} style={{ display: "flex", gap: "8px", alignItems: "center", padding: "6px 10px", background: "var(--color-background-secondary)", borderRadius: "6px" }}>
              <span style={{ fontSize: "12px", fontWeight: 600, minWidth: "80px", flexShrink: 0 }}>{fmtDate(f.data)}</span>
              <span style={{ fontSize: "12px", color: "var(--color-text-info)", minWidth: "140px", flexShrink: 0 }}>
                {f.pacienteNome}{f.prontuario ? ` (${f.prontuario})` : ""}
              </span>
              <input
                value={f.observacao || ""}
                onChange={e => onEditarFalta(f.pacienteId, f.id, e.target.value)}
                placeholder="Observação livre (motivo, se remarcou, etc.)..."
                style={{ flex: 1, fontSize: "12px" }}
              />
              <button onClick={() => { if (confirm("Remover este registro de falta?")) onRemoverFalta(f.pacienteId, f.id); }} title="Remover" style={{ padding: "3px 7px", flexShrink: 0 }}>
                <i className="ti ti-x" aria-hidden="true"></i>
              </button>
            </div>
          ))}
        </div>
      )}
    </SectionCard>
  );
}

function PatientList({ patients, allPatients, search, setSearch, onCreate, onOpen, onDelete, onTrocarLocal, ambulatorio, onRegistrarFalta, onEditarFalta, onRemoverFalta }) {
  const [filtroComorbidade, setFiltroComorbidade] = useState("");
  const [filtroFragilidade, setFiltroFragilidade] = useState("");
  const [showDashboard, setShowDashboard] = useState(false);
  const [showFaltantes, setShowFaltantes] = useState(false);
  const [paginaAtual, setPaginaAtual] = useState(1);
  const PACIENTES_POR_PAGINA = 25;

  const filtrados = patients.filter(p => {
    if (filtroComorbidade) {
      const consultas = (p.consultas || []).filter(c => !c.deletedAt).sort((a, b) => new Date(b.data) - new Date(a.data));
      const ult = consultas[0] || {};
      const temComorbidade = (ult.problemas || {})[filtroComorbidade] ||
        (ult.problemasCustom || []).some(c => c.checked && c.nome.toLowerCase().includes(filtroComorbidade.toLowerCase()));
      if (!temComorbidade) return false;
    }
    if (filtroFragilidade) {
      const consultas = (p.consultas || []).filter(c => !c.deletedAt).sort((a, b) => new Date(b.data) - new Date(a.data));
      const ult = consultas[0] || {};
      const frail = Object.values((ult.aga || {}).frail || {}).filter(Boolean).length;
      if (filtroFragilidade === "robusto" && frail !== 0) return false;
      if (filtroFragilidade === "prefragil" && (frail < 1 || frail > 2)) return false;
      if (filtroFragilidade === "fragil" && frail < 3) return false;
    }
    return true;
  });

  // Reseta para a primeira página quando busca ou filtros mudam
  useEffect(() => {
    setPaginaAtual(1);
  }, [search, filtroComorbidade, filtroFragilidade]);

  const totalPaginas = Math.max(1, Math.ceil(filtrados.length / PACIENTES_POR_PAGINA));
  const paginaSegura = Math.min(paginaAtual, totalPaginas);
  const inicioFatia = (paginaSegura - 1) * PACIENTES_POR_PAGINA;
  const filtradosPaginados = filtrados.slice(inicioFatia, inicioFatia + PACIENTES_POR_PAGINA);

  return (
    <div>
      <div style={{ display: "flex", gap: "8px", marginBottom: "12px", flexWrap: "wrap" }}>
        <input type="text" placeholder="Buscar por nome ou prontuário..." value={search} onChange={e => setSearch(e.target.value)} style={{ flex: 1, minWidth: "200px" }} />
        <button onClick={onCreate} style={{ display: "flex", alignItems: "center", gap: "6px", whiteSpace: "nowrap" }}>
          <i className="ti ti-plus" aria-hidden="true"></i>Novo paciente
        </button>
        <button onClick={() => setShowDashboard(!showDashboard)} style={{ display: "flex", alignItems: "center", gap: "6px", whiteSpace: "nowrap" }}>
          <i className="ti ti-chart-bar" aria-hidden="true"></i>Dashboard
        </button>
        <button onClick={() => setShowFaltantes(!showFaltantes)} style={{ display: "flex", alignItems: "center", gap: "6px", whiteSpace: "nowrap" }}>
          <i className="ti ti-user-x" aria-hidden="true"></i>Lista de faltantes
        </button>
      </div>

      <div style={{ display: "flex", gap: "8px", marginBottom: "14px", flexWrap: "wrap", alignItems: "center" }}>
        <select value={filtroComorbidade} onChange={e => setFiltroComorbidade(e.target.value)} style={{ fontSize: "13px" }}>
          <option value="">Filtrar por comorbidade...</option>
          {PROBLEMAS.map(p => <option key={p} value={p}>{p}</option>)}
        </select>
        <select value={filtroFragilidade} onChange={e => setFiltroFragilidade(e.target.value)} style={{ fontSize: "13px" }}>
          <option value="">Filtrar por fragilidade...</option>
          <option value="robusto">Robusto</option>
          <option value="prefragil">Pré-frágil</option>
          <option value="fragil">Frágil</option>
        </select>
        {(filtroComorbidade || filtroFragilidade) && (
          <button onClick={() => { setFiltroComorbidade(""); setFiltroFragilidade(""); }} style={{ fontSize: "12px", padding: "4px 8px" }}>
            <i className="ti ti-x" aria-hidden="true"></i> Limpar filtros
          </button>
        )}
        {(filtroComorbidade || filtroFragilidade) && (
          <span style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>{filtrados.length} de {patients.length} paciente(s)</span>
        )}
      </div>

      {showDashboard && (
        <div style={{ marginBottom: "20px" }}>
          <ErrorBoundary>
            <Dashboard patients={allPatients} />
          </ErrorBoundary>
        </div>
      )}

      {showFaltantes && (
        <div style={{ marginBottom: "20px" }}>
          <ErrorBoundary>
            <ListaFaltantes patients={allPatients} onEditarFalta={onEditarFalta} onRemoverFalta={onRemoverFalta} />
          </ErrorBoundary>
        </div>
      )}

      {filtrados.length === 0 && (
        <div style={{ textAlign: "center", padding: "3rem 1rem", color: "var(--color-text-secondary)" }}>
          <i className="ti ti-users" style={{ fontSize: "32px", display: "block", marginBottom: "8px" }} aria-hidden="true"></i>
          {patients.length === 0 ? "Nenhum paciente cadastrado ainda." : "Nenhum paciente encontrado com esses filtros."}
        </div>
      )}

      <div style={{ display: "grid", gap: "8px" }}>
        {filtradosPaginados.map(p => {
          const idade = calcIdade(p.ident.dn);
          const numConsultas = (p.consultas || []).filter(c => !c.deletedAt).length;
          const ult = [...(p.consultas || [])].filter(c => !c.deletedAt).sort((a, b) => new Date(b.data) - new Date(a.data))[0];
          const frail = ult ? Object.values((ult.aga || {}).frail || {}).filter(Boolean).length : null;
          const frailLabel = frail === null ? null : frail === 0 ? null : frail <= 2 ? "Pré-frágil" : "Frágil";
          const frailCor = frail >= 3 ? "danger" : "warning";
          return (
            <div key={p.id} onClick={() => onOpen(p.id)} style={{ cursor: "pointer", border: "0.5px solid var(--color-border-tertiary)", borderRadius: "12px", padding: "12px 16px", display: "flex", alignItems: "center", justifyContent: "space-between", background: "var(--color-background-primary)" }}>
              <div style={{ flex: 1 }}>
                <div style={{ fontWeight: 500, fontSize: "15px", display: "flex", alignItems: "center", gap: "8px" }}>
                  {p.ident.nome || "Paciente sem nome"}
                  {frailLabel && <Pill color={frailCor}>{frailLabel}</Pill>}
                </div>
                <div style={{ fontSize: "13px", color: "var(--color-text-secondary)", marginTop: "2px" }}>
                  {p.ident.prontuario ? `Prontuário ${p.ident.prontuario}` : "Sem prontuário"}
                  {idade != null && ` · ${idade} anos`}
                  {` · ${numConsultas} consulta(s)`}
                  {ult && ` · Última: ${fmtDate(ult.data)}`}
                </div>
              </div>
              <div style={{ display: "flex", gap: "6px" }}>
                <button
                  onClick={(e) => {
                    e.stopPropagation();
                    const outroLocal = ambulatorio === "cempre" ? "Residência" : "CEMPRE";
                    if (confirm(`Trocar ${p.ident?.nome || "este paciente"} para ${outroLocal}? Ele deixará de aparecer em ${ambulatorio === "cempre" ? "CEMPRE" : "Residência"}.`)) onTrocarLocal(p.id);
                  }}
                  title={`Trocar para ${ambulatorio === "cempre" ? "Residência" : "CEMPRE"}`}
                  aria-label="Trocar de local"
                >
                  <i className="ti ti-transfer" aria-hidden="true"></i>
                </button>
                <button
                  onClick={(e) => { e.stopPropagation(); onRegistrarFalta(p.id); }}
                  title="Registrar falta"
                  aria-label="Registrar falta"
                >
                  <i className="ti ti-user-x" aria-hidden="true"></i>
                </button>
                <button onClick={(e) => { e.stopPropagation(); if (confirm("Mover este paciente para a lixeira? Você poderá restaurá-lo em até 30 dias.")) onDelete(p.id); }} aria-label="Excluir"><i className="ti ti-trash" aria-hidden="true"></i></button>
              </div>
            </div>
          );
        })}
      </div>

      {totalPaginas > 1 && (
        <div style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: "10px", marginTop: "16px", fontSize: "13px" }}>
          <button
            onClick={() => setPaginaAtual(p => Math.max(1, p - 1))}
            disabled={paginaSegura <= 1}
            style={{ padding: "4px 10px", opacity: paginaSegura <= 1 ? 0.5 : 1 }}
          >
            <i className="ti ti-chevron-left" aria-hidden="true"></i> Anterior
          </button>
          <span style={{ color: "var(--color-text-secondary)" }}>
            Página {paginaSegura} de {totalPaginas} · {filtrados.length} paciente(s) no total
          </span>
          <button
            onClick={() => setPaginaAtual(p => Math.min(totalPaginas, p + 1))}
            disabled={paginaSegura >= totalPaginas}
            style={{ padding: "4px 10px", opacity: paginaSegura >= totalPaginas ? 0.5 : 1 }}
          >
            Próxima <i className="ti ti-chevron-right" aria-hidden="true"></i>
          </button>
        </div>
      )}
    </div>
  );
}


// ============================================================
// MODO EMERGÊNCIA / INTERCORRÊNCIA — versão simplificada
// ============================================================
function ModoEmergencia({ patient, consulta, updateConsulta, onSair, onSave }) {
  const i = patient.ident;
  const idade = calcIdade(i.dn);
  const ativos = PROBLEMAS.filter(p => consulta.problemas && consulta.problemas[p]);
  const customAtivos = (consulta.problemasCustom || []).filter(c => c.checked).map(c => c.nome);
  const meds = garantirString(consulta.medicacoesTexto).split("\n").filter(l => l.trim());
  const alergias = (consulta.antecedentes || {}).alergias || "";
  const ef = consulta.exameFisico || {};

  const setEf = (k, v) => updateConsulta(p => ({ ...p, exameFisico: { ...p.exameFisico, [k]: v } }));

  return (
    <div>
      <div style={{ background: "var(--color-background-danger)", border: "1px solid var(--color-border-danger)", borderRadius: "8px", padding: "10px 14px", marginBottom: "16px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
        <div style={{ fontWeight: 700, color: "var(--color-text-danger)", display: "flex", alignItems: "center", gap: "8px" }}>
          <i className="ti ti-emergency-bed" aria-hidden="true"></i>MODO EMERGÊNCIA/INTERCORRÊNCIA
        </div>
        <button onClick={onSair} style={{ fontSize: "12px" }}>Voltar ao prontuário completo</button>
      </div>

      {/* Resumo essencial do paciente — somente leitura */}
      <div style={{ background: "var(--color-background-secondary)", borderRadius: "8px", padding: "14px", marginBottom: "16px" }}>
        <div style={{ fontWeight: 700, fontSize: "15px", marginBottom: "6px" }}>{i.nome} — {idade != null ? `${idade} anos` : ""} — {i.sexo === "F" ? "Feminino" : "Masculino"}</div>
        <div style={{ fontSize: "13px", marginBottom: "4px" }}>
          <strong>Comorbidades:</strong> {[...ativos, ...customAtivos].join(", ") || "Nenhuma registrada"}
        </div>
        <div style={{ fontSize: "13px", marginBottom: "4px" }}>
          <strong>Medicações em uso:</strong> {meds.length > 0 ? meds.join("; ") : "Nenhuma registrada"}
        </div>
        {alergias && !/^nega/i.test(alergias.trim()) && (
          <div style={{ fontSize: "13px", fontWeight: 700, color: "var(--color-text-danger)", marginTop: "6px" }}>
            ⚠ ALERGIAS: {alergias}
          </div>
        )}
      </div>

      {/* Sinais vitais rápidos */}
      <SectionCard title="Sinais vitais" icon="ti-heartbeat">
        <Row cols="repeat(3, 1fr)">
          <Field label="PA"><input value={ef.paSentado || ""} onChange={e => setEf("paSentado", e.target.value)} placeholder="120x80" /></Field>
          <Field label="FC"><input value={ef.fc || ""} onChange={e => setEf("fc", e.target.value)} /></Field>
          <Field label="FR"><input value={ef.fr || ""} onChange={e => setEf("fr", e.target.value)} /></Field>
          <Field label="SatO2"><input value={ef.sato2 || ""} onChange={e => setEf("sato2", e.target.value)} /></Field>
          <Field label="Temp"><input value={ef.temp || ""} onChange={e => setEf("temp", e.target.value)} /></Field>
          <Field label="HGT"><input value={ef.hgt || ""} onChange={e => setEf("hgt", e.target.value)} /></Field>
        </Row>
      </SectionCard>

      {/* Motivo da intercorrência */}
      <SectionCard title="Motivo da intercorrência" icon="ti-message-2">
        <textarea rows={4} value={consulta.queixas || ""} onChange={e => updateConsulta(p => ({ ...p, queixas: e.target.value }))} placeholder="Descreva o motivo da vinda fora do agendado..." />
      </SectionCard>

      {/* Exame físico rápido */}
      <SectionCard title="Exame físico" icon="ti-stethoscope">
        <Field label="Geral"><textarea rows={2} value={ef.geral || ""} onChange={e => setEf("geral", e.target.value)} /></Field>
        <Field label="Achados relevantes"><textarea rows={3} value={ef.outros || ""} onChange={e => setEf("outros", e.target.value)} placeholder="Descreva achados focados no motivo da consulta..." /></Field>
      </SectionCard>

      {/* Conduta */}
      <SectionCard title="Conduta" icon="ti-target-arrow">
        <textarea rows={4} value={(consulta.plano || {}).ajuste || ""} onChange={e => updateConsulta(p => ({ ...p, plano: { ...p.plano, ajuste: e.target.value } }))} placeholder="Conduta tomada, orientações, encaminhamento se necessário..." />
      </SectionCard>

      <div style={{ display: "flex", justifyContent: "space-between", marginTop: "16px" }}>
        <button onClick={onSave} style={{ background: "var(--color-background-success)", color: "var(--color-text-success)", border: "0.5px solid var(--color-border-success)", display: "flex", alignItems: "center", gap: "6px" }}>
          <i className="ti ti-device-floppy" aria-hidden="true"></i>Salvar
        </button>
        <button onClick={onSair} style={{ fontSize: "13px" }}>Voltar ao prontuário completo</button>
      </div>
    </div>
  );
}

// ============================================================
// CRONÔMETRO DE CONSULTA — 30 minutos
// ============================================================
function CronometroConsulta() {
  const [segundos, setSegundos] = useState(0);
  const [rodando, setRodando] = useState(false);
  const DURACAO_ALVO = 30 * 60; // 30 minutos em segundos

  useEffect(() => {
    if (!rodando) return;
    const interval = setInterval(() => setSegundos(s => s + 1), 1000);
    return () => clearInterval(interval);
  }, [rodando]);

  const minutos = Math.floor(segundos / 60);
  const segsRestantes = segundos % 60;
  const pctDecorrido = Math.min(100, (segundos / DURACAO_ALVO) * 100);
  const excedeu = segundos > DURACAO_ALVO;
  const cor = excedeu ? "danger" : pctDecorrido > 80 ? "warning" : "success";

  return (
    <div style={{ display: "flex", alignItems: "center", gap: "8px", fontSize: "12px" }}>
      <span style={{
        fontFamily: "monospace", fontWeight: 700, fontSize: "13px",
        color: `var(--color-text-${cor})`,
      }}>
        {excedeu ? "+" : ""}{String(minutos).padStart(2, "0")}:{String(segsRestantes).padStart(2, "0")}
      </span>
      <button onClick={() => setRodando(!rodando)} title={rodando ? "Pausar" : "Iniciar"} style={{ padding: "3px 8px", fontSize: "11px", display: "flex", alignItems: "center", gap: "3px" }}>
        <i className={rodando ? "ti ti-player-pause" : "ti ti-player-play"} aria-hidden="true"></i>
      </button>
      {segundos > 0 && (
        <button onClick={() => { setSegundos(0); setRodando(false); }} title="Reiniciar" style={{ padding: "3px 8px", fontSize: "11px" }}>
          <i className="ti ti-refresh" aria-hidden="true"></i>
        </button>
      )}
      {excedeu && <span style={{ color: "var(--color-text-danger)", fontSize: "11px" }}>⏱ excedeu 30 min</span>}
    </div>
  );
}

function RecordView({ patient, updatePatient, consulta, updateConsulta, activeTab, setActiveTab, onPrint, onSave }) {
  const [modoEmergencia, setModoEmergencia] = useState(false);

  if (modoEmergencia) {
    return <ModoEmergencia patient={patient} consulta={consulta} updateConsulta={updateConsulta} onSair={() => setModoEmergencia(false)} onSave={onSave} />;
  }

  return (
    <div>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "8px", flexWrap: "wrap", gap: "8px" }}>
        <CronometroConsulta />
        <button onClick={() => setModoEmergencia(true)} style={{ fontSize: "12px", display: "flex", alignItems: "center", gap: "6px", background: "var(--color-background-danger)", color: "var(--color-text-danger)", border: "0.5px solid var(--color-border-danger)" }}>
          <i className="ti ti-emergency-bed" aria-hidden="true"></i>Modo Emergência/Intercorrência
        </button>
      </div>
      <div style={{ display: "flex", gap: "4px", flexWrap: "wrap", paddingBottom: "8px", marginBottom: "14px", borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
        {TABS.map(t => (
          <button key={t.id} onClick={() => setActiveTab(t.id)} style={{
            whiteSpace: "nowrap", fontSize: "11px", padding: "4px 8px",
            border: activeTab === t.id ? "0.5px solid var(--color-border-info)" : "0.5px solid transparent",
            background: activeTab === t.id ? "var(--color-background-info)" : "transparent",
            color: activeTab === t.id ? "var(--color-text-info)" : "var(--color-text-secondary)",
            borderRadius: "6px", display: "flex", alignItems: "center", gap: "4px"
          }}>
            <i className={"ti " + t.icon} aria-hidden="true" style={{ fontSize: "12px" }}></i>{t.label}
          </button>
        ))}
      </div>

      {activeTab === "ident" && <IdentTab patient={patient} updatePatient={updatePatient} />}
      {activeTab === "problemas" && <ProblemasTab consulta={consulta} updateConsulta={updateConsulta} patient={patient} />}
      {activeTab === "antecedentes" && <AntecedentesTab consulta={consulta} updateConsulta={updateConsulta} />}
      {activeTab === "medicacoes" && <MedicacoesTab consulta={consulta} updateConsulta={updateConsulta} patient={patient} />}
      {activeTab === "queixas" && <QueixasTab consulta={consulta} updateConsulta={updateConsulta} patient={patient} />}
      {activeTab === "aga" && <AgaTab consulta={consulta} updateConsulta={updateConsulta} sexoPaciente={patient.ident.sexo || ""} patient={patient} />}
      {activeTab === "vacinas" && <VacinasTab patient={patient} consulta={consulta} updateConsulta={updateConsulta} />}
      {activeTab === "exame" && <ExameTab consulta={consulta} updateConsulta={updateConsulta} patient={patient} todasConsultas={patient?.consultas || []} />}
      {activeTab === "exames" && <ExamesTab consulta={consulta} updateConsulta={updateConsulta} patient={patient} />}
      {activeTab === "plano" && <PlanoTab consulta={consulta} updateConsulta={updateConsulta} patient={patient} />}

      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginTop: "20px", paddingTop: "16px", borderTop: "0.5px solid var(--color-border-tertiary)", flexWrap: "wrap", gap: "8px" }}>
        <button onClick={onSave} style={{ display: "flex", alignItems: "center", gap: "6px", background: "var(--color-background-success)", color: "var(--color-text-success)", border: "0.5px solid var(--color-border-success)" }}>
          <i className="ti ti-device-floppy" aria-hidden="true"></i>Salvar agora
        </button>
        <div style={{ display: "flex", gap: "8px", flexWrap: "wrap" }}>

          <button onClick={() => onPrint({ type: "sugestoesIA" })} style={{ display: "flex", alignItems: "center", gap: "6px", fontSize: "13px", background: "var(--color-background-info)", color: "var(--color-text-info)", border: "0.5px solid var(--color-border-info)" }}>
            <i className="ti ti-sparkles" aria-hidden="true"></i>Sugestões de conduta (IA)
          </button>
          <button onClick={() => onPrint({ type: "listaMedicacoesSimplificada" })} style={{ display: "flex", alignItems: "center", gap: "6px", fontSize: "13px", background: "var(--color-background-warning)", color: "var(--color-text-warning)", border: "0.5px solid var(--color-border-warning)" }}>
            <i className="ti ti-sun" aria-hidden="true"></i>Lista de remédios simplificada
          </button>

          <button onClick={() => onPrint({ type: "consultaCompleta" })} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
            <i className="ti ti-printer" aria-hidden="true"></i>Imprimir consulta completa
          </button>
        </div>
      </div>
    </div>
  );
}

const NIVEIS_ESCOLARIDADE = [
  { label: "Analfabeto", anos: 0 },
  { label: "Fundamental I incompleto", anos: 2 },
  { label: "Fundamental I completo", anos: 4 },
  { label: "Fundamental II incompleto", anos: 6 },
  { label: "Fundamental II completo", anos: 8 },
  { label: "Médio incompleto", anos: 10 },
  { label: "Médio completo", anos: 11 },
  { label: "Superior incompleto", anos: 13 },
  { label: "Superior completo", anos: 16 },
  { label: "Pós-graduação", anos: 18 },
];

function anosEscolaridade(nivel) {
  const item = NIVEIS_ESCOLARIDADE.find(n => n.label === nivel);
  return item ? item.anos : null;
}

// Ponto de corte do MEEM por anos de escolaridade (Bertolucci et al., adaptado)
function cutoffMEEM(anos) {
  if (anos === null || anos === undefined) return 24;
  if (anos === 0) return 13;
  if (anos <= 4) return 18;
  if (anos <= 11) return 24;
  return 26;
}

function IdentTab({ patient, updatePatient }) {
  const i = patient.ident;
  const set = (k, v) => updatePatient(p => ({ ...p, ident: { ...p.ident, [k]: v } }));
  const idade = calcIdade(i.dn);
  return (
    <SectionCard title="Identificação do paciente" icon="ti-id">
      <Row>
        <Field label="Prontuário"><input value={i.prontuario || ""} onChange={e => set("prontuario", e.target.value)} /></Field>
        <Field label="Nome completo"><input value={i.nome || ""} onChange={e => set("nome", e.target.value)} /></Field>
        <Field label="CPF"><input value={i.cpf || ""} onChange={e => set("cpf", e.target.value)} placeholder="000.000.000-00" /></Field>
        <Field label="Sexo">
          <select value={i.sexo || ""} onChange={e => set("sexo", e.target.value)}>
            <option value="">Selecione</option>
            <option value="M">Masculino</option>
            <option value="F">Feminino</option>
          </select>
        </Field>
        <Field label="Data de nascimento" hint={idade != null ? `Idade calculada: ${idade} anos` : null}>
          <input type="date" value={i.dn || ""} onChange={e => set("dn", e.target.value)} />
        </Field>
        <Field label="Nome da mãe"><input value={i.maeNome || ""} onChange={e => set("maeNome", e.target.value)} /></Field>
        <Field label="Naturalidade"><input value={i.natural || ""} onChange={e => set("natural", e.target.value)} /></Field>
        <Field label="Procedência"><input value={i.procedente || ""} onChange={e => set("procedente", e.target.value)} /></Field>
        <Field label="Profissão"><input value={i.profissao || ""} onChange={e => set("profissao", e.target.value)} /></Field>
        <Field label="Escolaridade">
          <select value={i.escolaridade || ""} onChange={e => set("escolaridade", e.target.value)}>
            <option value="">Selecione...</option>
            {NIVEIS_ESCOLARIDADE.map(n => <option key={n.label} value={n.label}>{n.label}</option>)}
          </select>
          {i.escolaridade && (
            <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginTop: "3px" }}>
              ≈ {anosEscolaridade(i.escolaridade)} anos de estudo formal — usado para calibrar ponto de corte do MEEM/MoCA
            </div>
          )}
        </Field>
        <Field label="Estado civil">
          <select value={i.estadoCivil || ""} onChange={e => set("estadoCivil", e.target.value)}>
            <option value="">Selecione</option>
            <option>Solteiro(a)</option><option>Casado(a)</option><option>Divorciado(a)</option><option>Viúvo(a)</option><option>União estável</option>
          </select>
        </Field>
        <Field label="Religião"><input value={i.religiao || ""} onChange={e => set("religiao", e.target.value)} /></Field>
        <Field label="Acompanhante"><input value={i.acompanhante || ""} onChange={e => set("acompanhante", e.target.value)} /></Field>
        <Field label="Cuidador principal"><input value={i.cuidador || ""} onChange={e => set("cuidador", e.target.value)} /></Field>
        <Field label="Mora com"><input value={i.moraCom || ""} onChange={e => set("moraCom", e.target.value)} /></Field>
        <Field label="Pode contar com"><input value={i.podeContarCom || ""} onChange={e => set("podeContarCom", e.target.value)} placeholder="ex: filha, vizinha, cuidador contratado..." /></Field>
        <Field label="Telefone"><input value={i.telefone || ""} onChange={e => set("telefone", e.target.value)} /></Field>
      </Row>
    </SectionCard>
  );
}

// ============================================================
// CHIPS DE SUGESTÃO — insere termos comuns em campos de texto livre
// ============================================================
function ChipsSugestao({ valor, onChange, opcoes }) {
  function inserir(termo) {
    const atual = valor || "";
    if (atual.toLowerCase().includes(termo.toLowerCase())) return; // evita duplicar
    const separador = atual.trim() ? (atual.trim().endsWith(",") ? " " : ", ") : "";
    onChange(atual + separador + termo);
  }
  return (
    <div style={{ display: "flex", flexWrap: "wrap", gap: "5px", marginTop: "6px" }}>
      {opcoes.map(termo => (
        <button
          key={termo}
          type="button"
          onClick={() => inserir(termo)}
          style={{ fontSize: "11px", padding: "3px 9px", borderRadius: "14px", background: "var(--color-background-secondary)", border: "0.5px solid var(--color-border-tertiary)", color: "var(--color-text-secondary)" }}
        >
          + {termo}
        </button>
      ))}
    </div>
  );
}

function ComorbidadeItem({ nome, checked, onToggle, nota, onNotaChange, onRemove, onNomeChange }) {
  const [editing, setEditing] = useState(false);
  const [draft, setDraft] = useState(nota || "");
  const [editingNome, setEditingNome] = useState(false);
  const [draftNome, setDraftNome] = useState(nome || "");
  const inputRef = useRef(null);
  const inputNomeRef = useRef(null);

  useEffect(() => {
    if (editing && inputRef.current) inputRef.current.focus();
  }, [editing]);

  useEffect(() => {
    if (editingNome && inputNomeRef.current) inputNomeRef.current.focus();
  }, [editingNome]);

  function startEditing(e) {
    e.preventDefault();
    e.stopPropagation();
    setDraft(nota || "");
    setEditing(true);
  }

  function commit() {
    onNotaChange(draft);
    setEditing(false);
  }

  function startEditingNome(e) {
    e.preventDefault();
    e.stopPropagation();
    setDraftNome(nome || "");
    setEditingNome(true);
  }

  function commitNome() {
    if (draftNome.trim()) onNomeChange(draftNome.trim());
    setEditingNome(false);
  }

  return (
    <div style={{ display: "flex", alignItems: "center", gap: "6px", padding: "4px 0" }}>
      <input type="checkbox" checked={!!checked} onChange={onToggle} style={{ width: "16px", height: "16px", flexShrink: 0 }} />
      {editingNome ? (
        <input
          ref={inputNomeRef}
          value={draftNome}
          onChange={e => setDraftNome(e.target.value)}
          onBlur={commitNome}
          onKeyDown={e => { if (e.key === "Enter") commitNome(); if (e.key === "Escape") setEditingNome(false); }}
          placeholder="Nome da comorbidade"
          style={{ fontSize: "14px", fontWeight: 600, flex: editing ? "0 0 auto" : 1, minWidth: "120px" }}
        />
      ) : onNomeChange ? (
        <span onClick={startEditingNome} style={{ fontSize: "14px", fontWeight: 600, cursor: "pointer", flexShrink: 0 }} title="Clique para editar o nome">
          {nome}
        </span>
      ) : null}
      {editing ? (
        <input
          ref={inputRef}
          value={draft}
          onChange={e => setDraft(e.target.value)}
          onBlur={commit}
          onKeyDown={e => { if (e.key === "Enter") commit(); if (e.key === "Escape") setEditing(false); }}
          placeholder={`${nome} - detalhes (ex: diagnóstico há 3 anos)`}
          style={{ fontSize: "14px", flex: 1 }}
        />
      ) : (
        <span onClick={startEditing} style={{ fontSize: "14px", cursor: "pointer", flex: 1, borderBottom: "1px dashed var(--color-border-secondary)" }} title="Clique para editar detalhes">
          {onNomeChange ? (nota ? ` - ${nota}` : " - adicionar detalhes") : `${nome}${nota ? ` - ${nota}` : ""}`}
        </span>
      )}
      {onRemove && (
        <button onClick={onRemove} aria-label="Remover" style={{ flexShrink: 0, padding: "2px 6px" }}><i className="ti ti-x" aria-hidden="true" style={{ fontSize: "13px" }}></i></button>
      )}
    </div>
  );
}

function ProblemasTab({ consulta, updateConsulta, patient }) {
  const problemas = consulta.problemas || {};
  const notas = consulta.problemasNotas || {};
  const custom = consulta.problemasCustom || [];
  const [novoNome, setNovoNome] = useState("");

  const toggle = (nome) => updateConsulta(p => ({ ...p, problemas: { ...p.problemas, [nome]: !p.problemas[nome] } }));
  const setNota = (nome, valor) => updateConsulta(p => ({ ...p, problemasNotas: { ...p.problemasNotas, [nome]: valor } }));

  const toggleCustom = (id) => updateConsulta(p => ({ ...p, problemasCustom: (p.problemasCustom || []).map(c => c.id === id ? { ...c, checked: !c.checked } : c) }));
  const setNotaCustom = (id, valor) => updateConsulta(p => ({ ...p, problemasCustom: (p.problemasCustom || []).map(c => c.id === id ? { ...c, nota: valor } : c) }));
  const setNomeCustom = (id, valor) => updateConsulta(p => ({ ...p, problemasCustom: (p.problemasCustom || []).map(c => c.id === id ? { ...c, nome: valor } : c) }));
  const removeCustom = (id) => updateConsulta(p => ({ ...p, problemasCustom: (p.problemasCustom || []).filter(c => c.id !== id) }));
  const addCustom = () => {
    if (!novoNome.trim()) return;
    updateConsulta(p => ({ ...p, problemasCustom: [...(p.problemasCustom || []), { id: uid(), nome: novoNome.trim(), checked: true, nota: "" }] }));
    setNovoNome("");
  };

  const ativos = PROBLEMAS.filter(p => problemas[p]);
  const comPrevencao = ativos.filter(p => PREVENCAO_ESPECIFICA[p]);

  // ============================================================
  // ORDENAÇÃO POR PRIORIDADE/GRAVIDADE — lista de problemas ativos
  // ============================================================
  // Cada item ativo (fixo ou customizado) é identificado por uma chave única:
  // o próprio nome para itens fixos, ou "custom:<id>" para customizados.
  const customAtivos = custom.filter(c => c.checked);
  const chaveFixa = (nome) => nome;
  const chaveCustom = (c) => `custom:${c.id}`;

  const todosAtivos = [
    ...ativos.map(nome => ({ chave: chaveFixa(nome), nome, nota: notas[nome], tipo: "fixo" })),
    ...customAtivos.map(c => ({ chave: chaveCustom(c), nome: c.nome, nota: c.nota, tipo: "custom", id: c.id })),
  ];

  const ordemSalva = consulta.problemasOrdem || [];
  // Ordena: itens com ordem salva primeiro (na ordem definida), depois os demais na ordem padrão
  const itensOrdenados = [...todosAtivos].sort((a, b) => {
    const idxA = ordemSalva.indexOf(a.chave);
    const idxB = ordemSalva.indexOf(b.chave);
    if (idxA === -1 && idxB === -1) return 0;
    if (idxA === -1) return 1;
    if (idxB === -1) return -1;
    return idxA - idxB;
  });

  function moverPrioridade(chave, direcao) {
    const chavesAtuais = itensOrdenados.map(it => it.chave);
    const idx = chavesAtuais.indexOf(chave);
    const novoIdx = idx + direcao;
    if (novoIdx < 0 || novoIdx >= chavesAtuais.length) return;
    const novaOrdem = [...chavesAtuais];
    [novaOrdem[idx], novaOrdem[novoIdx]] = [novaOrdem[novoIdx], novaOrdem[idx]];
    updateConsulta(p => ({ ...p, problemasOrdem: novaOrdem }));
  }

  function moverPrioridadePara(chave, novoIdx) {
    const chavesAtuais = itensOrdenados.map(it => it.chave);
    const idxAtual = chavesAtuais.indexOf(chave);
    if (idxAtual === -1 || idxAtual === novoIdx) return;
    const novaOrdem = [...chavesAtuais];
    novaOrdem.splice(idxAtual, 1);
    novaOrdem.splice(novoIdx, 0, chave);
    updateConsulta(p => ({ ...p, problemasOrdem: novaOrdem }));
  }

  const [arrastandoChave, setArrastandoChave] = useState(null);
  const [sobreIndice, setSobreIndice] = useState(null);

  return (
    <div>
      {itensOrdenados.length > 0 && (
        <SectionCard title={`Comorbidades ativas — ordenar por prioridade/gravidade (${itensOrdenados.length})`} icon="ti-sort-descending" defaultOpen={true}>
          <p style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginTop: 0, marginBottom: "10px" }}>
            Arraste os itens (segure e mova) ou use as setas para ordenar as comorbidades da mais para a menos prioritária/grave. Essa ordem é usada na lista de problemas impressa e em outros documentos do prontuário.
          </p>
          <div style={{ display: "grid", gap: "4px" }}>
            {itensOrdenados.map((item, i) => (
              <div
                key={item.chave}
                draggable
                onDragStart={(e) => { setArrastandoChave(item.chave); e.dataTransfer.effectAllowed = "move"; }}
                onDragEnd={() => { setArrastandoChave(null); setSobreIndice(null); }}
                onDragOver={(e) => { e.preventDefault(); if (sobreIndice !== i) setSobreIndice(i); }}
                onDrop={(e) => {
                  e.preventDefault();
                  if (arrastandoChave) moverPrioridadePara(arrastandoChave, i);
                  setArrastandoChave(null);
                  setSobreIndice(null);
                }}
                style={{
                  display: "flex", alignItems: "center", gap: "8px", padding: "6px 10px",
                  background: sobreIndice === i && arrastandoChave && arrastandoChave !== item.chave
                    ? "var(--color-background-info)"
                    : "var(--color-background-secondary)",
                  borderRadius: "6px", fontSize: "13px",
                  border: arrastandoChave === item.chave ? "1px dashed var(--color-border-info)" : "1px solid transparent",
                  opacity: arrastandoChave === item.chave ? 0.5 : 1,
                  cursor: "grab",
                }}
              >
                <i className="ti ti-grip-vertical" aria-hidden="true" style={{ color: "var(--color-text-tertiary)", flexShrink: 0, cursor: "grab" }}></i>
                <span style={{
                  display: "inline-flex", alignItems: "center", justifyContent: "center",
                  minWidth: "22px", height: "22px", borderRadius: "50%",
                  background: i === 0 ? "var(--color-background-danger)" : i < 3 ? "var(--color-background-warning)" : "var(--color-background-info)",
                  color: i === 0 ? "var(--color-text-danger)" : i < 3 ? "var(--color-text-warning)" : "var(--color-text-info)",
                  fontWeight: 700, fontSize: "11px", flexShrink: 0,
                }}>{i + 1}</span>
                <span style={{ flex: 1 }}>{item.nome}{item.nota ? ` — ${item.nota}` : ""}</span>
                <button onClick={() => moverPrioridade(item.chave, -1)} disabled={i === 0} title="Aumentar prioridade" style={{ padding: "2px 6px", opacity: i === 0 ? 0.3 : 1 }}>
                  <i className="ti ti-chevron-up" aria-hidden="true"></i>
                </button>
                <button onClick={() => moverPrioridade(item.chave, 1)} disabled={i === itensOrdenados.length - 1} title="Diminuir prioridade" style={{ padding: "2px 6px", opacity: i === itensOrdenados.length - 1 ? 0.3 : 1 }}>
                  <i className="ti ti-chevron-down" aria-hidden="true"></i>
                </button>
              </div>
            ))}
          </div>
        </SectionCard>
      )}

      <SectionCard title="Lista de problemas" icon="ti-list-check">
        <p style={{ fontSize: "13px", color: "var(--color-text-secondary)", marginTop: 0 }}>Marque as comorbidades ativas. Clique no nome de uma comorbidade marcada para adicionar detalhes (ex: "HAS - diagnóstico há 3 anos"). Os itens de prevenção específica correspondentes aparecem automaticamente na aba "Prevenção".</p>
        <div style={{ display: "flex", gap: "8px", marginBottom: "14px" }}>
          <input
            value={novoNome}
            onChange={e => setNovoNome(e.target.value)}
            onKeyDown={e => e.key === "Enter" && addCustom()}
            placeholder="Adicionar comorbidade que não está na lista..."
            style={{ flex: 1 }}
          />
          <button onClick={addCustom}><i className="ti ti-plus" aria-hidden="true"></i></button>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))", gap: "2px" }}>
          {PROBLEMAS.map(nome => (
            <ComorbidadeItem
              key={nome}
              nome={nome}
              checked={problemas[nome]}
              onToggle={() => toggle(nome)}
              nota={notas[nome]}
              onNotaChange={(v) => setNota(nome, v)}
            />
          ))}
          {custom.map(c => (
            <ComorbidadeItem
              key={c.id}
              nome={c.nome}
              checked={c.checked}
              onToggle={() => toggleCustom(c.id)}
              nota={c.nota}
              onNotaChange={(v) => setNotaCustom(c.id, v)}
              onNomeChange={(v) => setNomeCustom(c.id, v)}
              onRemove={() => removeCustom(c.id)}
            />
          ))}
        </div>
      </SectionCard>

      {comPrevencao.length > 0 && (
        <Alert type="info">
          <strong style={{ fontWeight: 500 }}>{comPrevencao.length}</strong> comorbidade(s) ativa(s) possuem itens de rastreio específico habilitados na aba Prevenção: {comPrevencao.join(", ")}.
        </Alert>
      )}



      {/* ÍNDICE DE CHARLSON */}
      {(() => {
        const prob = consulta.problemas || {};
        const custom = (consulta.problemasCustom || []).filter(c => c.checked).map(c => c.nome.toLowerCase());
        const has = (k) => prob[k] || custom.some(c => c.includes(k.toLowerCase()));
        const idade = calcIdade(patient?.ident?.dn);

        const charlsonItens = [
          { nome: "IAM prévio", pts: 1, cond: prob["DAC"] },
          { nome: "Insuficiência cardíaca", pts: 1, cond: prob["Insuficiência cardíaca"] || prob["IC"] },
          { nome: "DAOP / Doença vascular periférica", pts: 1, cond: prob["DAOP"] },
          { nome: "AVC / AIT", pts: 1, cond: prob["AVC"] || prob["AIT"] },
          { nome: "Demência", pts: 1, cond: temDiagnosticoDemencia(consulta) },
          { nome: "DPOC", pts: 1, cond: prob["DPOC"] },
          { nome: "Doença do tecido conjuntivo", pts: 1, cond: prob["Artrite reumatoide"] || prob["LES"] || prob["Esclerodermia"] },
          { nome: "Úlcera péptica", pts: 1, cond: has("úlcera") },
          { nome: "DRC leve (Cr 1,5–3,0)", pts: 1, cond: prob["DRC"] },
          { nome: "Diabetes sem complicações", pts: 1, cond: prob["DM2"] || prob["DM1"] },
          { nome: "Hemiplegia", pts: 2, cond: has("hemiplegia") },
          { nome: "DRC moderada/grave (Cr >3,0 ou diálise)", pts: 2, cond: has("diálise") || has("hemodiálise") },
          { nome: "Diabetes com complicações (neuropatia, nefropatia, retinopatia)", pts: 2, cond: has("nefropatia diabética") || has("retinopatia") || has("neuropatia diabética") },
          { nome: "Neoplasia maligna sem metástase", pts: 2, cond: has("neoplasia") || has("câncer") || has("cancer") || has("carcinoma") || has("tumor maligno") || /\bca\s+de\s+(mama|próstata|prostata|pulmão|pulmao|cólon|colon|estômago|estomago|bexiga|rim|fígado|figado|pele|ovário|ovario|útero|utero|colo\s+uterino|tireoide|pâncreas|pancreas|esôfago|esofago)\b/i.test(custom.join(" ")) },
          { nome: "Leucemia", pts: 2, cond: has("leucemia") },
          { nome: "Linfoma", pts: 2, cond: has("linfoma") },
          { nome: "Hepatopatia moderada/grave (cirrose, HTP)", pts: 3, cond: has("cirrose") || has("hepatopatia") },
          { nome: "Neoplasia maligna com metástase", pts: 6, cond: has("metástase") || has("metastatico") },
          { nome: "AIDS", pts: 6, cond: has("aids") || has("hiv") },
        ];

        const pontosDoencas = charlsonItens.filter(it => it.cond).reduce((s, it) => s + it.pts, 0);
        const pontosIdade = idade ? (idade < 50 ? 0 : idade < 60 ? 1 : idade < 70 ? 2 : idade < 80 ? 3 : 4) : 0;
        const charlsonTotal = pontosDoencas + pontosIdade;
        const mortalidade10a = charlsonTotal === 0 ? 3.3 : charlsonTotal === 1 ? 12 : charlsonTotal === 2 ? 26 : charlsonTotal >= 3 && charlsonTotal <= 4 ? 52 : 85;

        // Expectativa de vida ajustada — combina Charlson + fragilidade + idade
        // Baseado em tábuas de sobrevida ajustadas por comorbidade (Lee et al. / ePrognosis, adaptado)
        const frailScoreEV = Object.values(consulta.aga?.frail || {}).filter(Boolean).length;
        const expectativaAjustada = (() => {
          if (!idade) return null;
          // Expectativa de vida basal por idade e sexo (IBGE aproximado, Brasil)
          const sexoPac = patient?.ident?.sexo || "";
          let baseEV;
          if (idade < 65) baseEV = sexoPac === "F" ? 22 : 18;
          else if (idade < 70) baseEV = sexoPac === "F" ? 18 : 15;
          else if (idade < 75) baseEV = sexoPac === "F" ? 14 : 12;
          else if (idade < 80) baseEV = sexoPac === "F" ? 11 : 9;
          else if (idade < 85) baseEV = sexoPac === "F" ? 8 : 7;
          else if (idade < 90) baseEV = sexoPac === "F" ? 6 : 5;
          else baseEV = sexoPac === "F" ? 4 : 3.5;

          // Ajuste por Charlson (redução proporcional à mortalidade estimada)
          const fatorCharlson = charlsonTotal === 0 ? 1.0 : charlsonTotal <= 2 ? 0.85 : charlsonTotal <= 4 ? 0.65 : 0.4;
          // Ajuste por fragilidade
          const fatorFrail = frailScoreEV === 0 ? 1.0 : frailScoreEV <= 2 ? 0.85 : 0.6;

          return Math.max(1, Math.round(baseEV * fatorCharlson * fatorFrail * 10) / 10);
        })();

        if (charlsonTotal === 0 && pontosDoencas === 0) return null;
        return (
          <div style={{ marginTop: "12px", border: "0.5px solid var(--color-border-tertiary)", borderRadius: "8px", padding: "12px" }}>
            <div style={{ fontWeight: 600, fontSize: "13px", marginBottom: "8px" }}>
              📊 Índice de Charlson — {charlsonTotal} pontos
              <span style={{ fontWeight: 400, fontSize: "12px", color: "var(--color-text-secondary)", marginLeft: "8px" }}>
                (doenças: {pontosDoencas} + idade: {pontosIdade})
              </span>
            </div>
            <div style={{ fontSize: "13px", marginBottom: "6px" }}>
              Mortalidade estimada em 10 anos: <strong>{mortalidade10a}%</strong>
            </div>
            <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "10px" }}>
              Comorbidades contadas: {charlsonItens.filter(it => it.cond).map(it => `${it.nome} (${it.pts}pt)`).join(", ") || "nenhuma"}
            </div>
            {expectativaAjustada !== null && (
              <div style={{ borderTop: "0.5px solid var(--color-border-tertiary)", paddingTop: "10px" }}>
                <div style={{ fontWeight: 700, fontSize: "13px", marginBottom: "4px" }}>
                  🕐 Expectativa de vida ajustada: <strong>~{expectativaAjustada} anos</strong>
                </div>
                <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginBottom: "6px" }}>
                  Estimativa combinando idade, sexo, Charlson e fragilidade — não substitui julgamento clínico individualizado.
                </div>
                {expectativaAjustada < 10 && (
                  <Alert type="info">
                    Expectativa de vida &lt; 10 anos: considerar <strong>não priorizar</strong> rastreios de câncer com benefício em longo prazo (próstata, mama, colorretal) se assintomático, conforme diretrizes de rastreio geriátrico (USPSTF/SBGG). Focar em qualidade de vida e sintomas atuais.
                  </Alert>
                )}
                {expectativaAjustada >= 10 && (
                  <div style={{ fontSize: "12px", color: "var(--color-text-success)" }}>
                    Expectativa ≥ 10 anos: manter rastreios oncológicos de rotina conforme idade e sexo.
                  </div>
                )}
              </div>
            )}
          </div>
        );
      })()}

      {/* CHADS2-VASc e HAS-BLED */}
      {(consulta.problemas?.["FA"] || consulta.problemas?.["Flutter atrial"]) && (() => {
        const prob = consulta.problemas || {};
        const idade = calcIdade(patient?.ident?.dn);
        const sexo = patient?.ident?.sexo || "";
        const custom = (consulta.problemasCustom || []).filter(c => c.checked).map(c => c.nome.toLowerCase());

        // CHA2DS2-VASc (2020 ESC)
        const chadsItens = [
          { label: "IC ou FEVE <40%", pts: 1, val: prob["Insuficiência cardíaca"] || prob["IC"] },
          { label: "HAS", pts: 1, val: prob["HAS"] },
          { label: "Idade ≥ 75 anos", pts: 2, val: idade >= 75 },
          { label: "DM", pts: 1, val: prob["DM2"] || prob["DM1"] },
          { label: "AVC/AIT/TE prévio", pts: 2, val: prob["AVC"] || prob["AIT"] },
          { label: "DAP / DAC / placa aórtica", pts: 1, val: prob["DAC"] || prob["DAOP"] },
          { label: "Idade 65–74 anos", pts: 1, val: idade >= 65 && idade < 75 },
          { label: "Sexo feminino", pts: 1, val: sexo === "F" },
        ];
        const chadsTotal = chadsItens.filter(it => it.val).reduce((s, it) => s + it.pts, 0);
        // Pontuação máxima ajustada (sexo F não conta sozinho)
        const chadsEfetivo = sexo === "F" ? Math.max(0, chadsTotal - 1) : chadsTotal;
        const anticoagular = (sexo === "M" && chadsEfetivo >= 1) || (sexo === "F" && chadsEfetivo >= 2);

        // HAS-BLED
        const ef = consulta.exameFisico || {};
        const mPA = (ef.paSentado || "").match(/(\d+)/);
        const PAS = mPA ? parseInt(mPA[1]) : null;
        const labs = consulta.labsTexto || "";
        const meds = expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase();
        const hasBledItens = [
          { label: "HAS não controlada (PA sistólica >160)", pts: 1, val: PAS && PAS > 160 },
          { label: "Disfunção renal ou hepática", pts: 1, val: prob["DRC"] || custom.some(c => c.includes("hepatopatia") || c.includes("cirrose")) },
          { label: "AVC prévio", pts: 1, val: prob["AVC"] },
          { label: "Sangramento prévio ou predisposição", pts: 1, val: custom.some(c => c.includes("sangramento") || c.includes("hemorragia")) },
          { label: "INR lábil (se em uso de varfarina)", pts: 1, val: meds.includes("varfarina") || meds.includes("warfarina") },
          { label: "Idade > 65 anos", pts: 1, val: idade > 65 },
          { label: "Drogas (AINE, antiplaquetário) ou álcool", pts: 1, val: meds.includes("ibuprofeno") || meds.includes("diclofenaco") || /\baas\b/i.test(meds) || meds.includes("clopidogrel") },
        ];
        const hasBledTotal = hasBledItens.filter(it => it.val).reduce((s, it) => s + it.pts, 0);

        return (
          <div style={{ marginTop: "12px", display: "grid", gridTemplateColumns: "1fr 1fr", gap: "12px" }}>
            <div style={{ border: "0.5px solid var(--color-border-tertiary)", borderRadius: "8px", padding: "12px" }}>
              <div style={{ fontWeight: 600, fontSize: "13px", marginBottom: "8px" }}>
                🫀 CHA₂DS₂-VASc — {chadsTotal} pontos
              </div>
              {chadsItens.filter(it => it.val).map((it, i) => (
                <div key={i} style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>• {it.label} (+{it.pts})</div>
              ))}
              <div style={{ marginTop: "8px", fontWeight: 600, fontSize: "13px", color: anticoagular ? "var(--color-text-danger)" : "var(--color-text-success)" }}>
                {anticoagular ? "✅ Anticoagulação recomendada" : "⬜ Anticoagulação não indicada"}
              </div>
              <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginTop: "2px" }}>
                {sexo === "F" ? `Score efetivo (excluindo sexo): ${chadsEfetivo}` : `Score: ${chadsTotal}`}
              </div>
            </div>
            <div style={{ border: "0.5px solid var(--color-border-tertiary)", borderRadius: "8px", padding: "12px" }}>
              <div style={{ fontWeight: 600, fontSize: "13px", marginBottom: "8px" }}>
                🩸 HAS-BLED — {hasBledTotal} pontos
              </div>
              {hasBledItens.filter(it => it.val).map((it, i) => (
                <div key={i} style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>• {it.label} (+{it.pts})</div>
              ))}
              <div style={{ marginTop: "8px", fontWeight: 600, fontSize: "13px", color: hasBledTotal >= 3 ? "var(--color-text-warning)" : "var(--color-text-success)" }}>
                {hasBledTotal >= 3 ? `⚠ Alto risco de sangramento (${hasBledTotal}≥3) — não contraindicação, mas aumentar vigilância` : `Risco baixo/moderado de sangramento`}
              </div>
              <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginTop: "2px" }}>Fatores modificáveis devem ser corrigidos</div>
            </div>
          </div>
        );
      })()}
    </div>
  );
}

function AntecedentesTab({ consulta, updateConsulta }) {
  const a = consulta.antecedentes || {};
  const CAMPOS_RADIO_ANT = new Set(["tabagismo","etilismo"]);
  const set = (k, v) => updateConsulta(p => {
    const novo = { ...(p.antecedentes || {}), [k]: v };
    if ((v === "" || v === null || v === undefined) && CAMPOS_RADIO_ANT.has(k)) delete novo[k];
    return { ...p, antecedentes: novo };
  });
  return (
    <SectionCard title="Antecedentes pessoais e familiares" icon="ti-history">
      <Field label="Tabagismo">
        <RadioGroup name="tabagismo" value={a.tabagismo || ""} onChange={v => set("tabagismo", v)}
          options={["Nunca fumou","Ex-tabagista","Tabagista atual"].map(o => ({ value: o, label: o }))} />
      </Field>
      {a.tabagismo && a.tabagismo !== "Nunca fumou" && (
        <>
          <Row cols="repeat(4, 1fr)">
            <Field label="Início (ano)"><input value={a.tabagismoInicio || ""} onChange={e => set("tabagismoInicio", e.target.value)} /></Field>
            {a.tabagismo === "Ex-tabagista" && <Field label="Cessou (ano)"><input value={a.tabagismoCessou || ""} onChange={e => set("tabagismoCessou", e.target.value)} /></Field>}
            <Field label="Maços/dia"><input type="number" step="0.1" value={a.macosDia || ""} onChange={e => set("macosDia", e.target.value)} /></Field>
            <Field label="Maços/ano"><input type="number" value={a.macosAno || ""} onChange={e => set("macosAno", e.target.value)} /></Field>
          </Row>
          <Field label="Observações adicionais sobre tabagismo">
            <textarea rows={2} value={a.tabagismoObs || ""} onChange={e => set("tabagismoObs", e.target.value)} placeholder="Detalhes livres: tipo de fumo (cigarro, charuto, narguilé...), tentativas de cessação, uso de outros produtos com nicotina..." />
          </Field>
        </>
      )}
      <Field label="">
        <label style={{ display: "flex", alignItems: "center", gap: "8px", fontSize: "14px", cursor: "pointer" }}>
          <input type="checkbox" checked={!!a.tabagismoPassivo} onChange={e => set("tabagismoPassivo", e.target.checked)} />
          Tabagismo passivo (exposição à fumaça de outras pessoas)
        </label>
        {a.tabagismoPassivo && (
          <input
            value={a.tabagismoPassivoObs || ""}
            onChange={e => set("tabagismoPassivoObs", e.target.value)}
            placeholder="Ex: cônjuge fumante em casa, ambiente de trabalho..."
            style={{ marginTop: "6px" }}
          />
        )}
      </Field>
      <Field label="Etilismo">
        <RadioGroup name="etilismo" value={a.etilismo || ""} onChange={v => set("etilismo", v)}
          options={["Nega","Social","Abuso/dependência","Etilista inativo"].map(o => ({ value: o, label: o }))} />
      </Field>
      {a.etilismo && a.etilismo !== "Nega" && (
        <>
          <Row cols="repeat(4, 1fr)">
            <Field label="Tipo de bebida"><input value={a.etilismoTipo || ""} onChange={e => set("etilismoTipo", e.target.value)} placeholder="ex: cerveja, vinho..." /></Field>
            <Field label="Frequência"><input value={a.etilismoFrequencia || ""} onChange={e => set("etilismoFrequencia", e.target.value)} placeholder="ex: diário, fins de semana..." /></Field>
            <Field label="Início (ano)"><input value={a.etilismoInicio || ""} onChange={e => set("etilismoInicio", e.target.value)} /></Field>
            {a.etilismo === "Etilista inativo" && <Field label="Cessou (ano)"><input value={a.etilismoCessou || ""} onChange={e => set("etilismoCessou", e.target.value)} /></Field>}
          </Row>
          <Field label="Observações adicionais sobre etilismo">
            <textarea rows={2} value={a.etilismoObs || ""} onChange={e => set("etilismoObs", e.target.value)} placeholder="Detalhes livres: quantidade estimada, repercussões clínicas/sociais, tentativas de cessação, histórico de abstinência..." />
          </Field>
        </>
      )}
      <Field label="Cirurgias prévias"><textarea rows={2} value={a.cirurgias || ""} onChange={e => set("cirurgias", e.target.value)} /></Field>
      <Field label="Internamentos no último ano"><textarea rows={2} value={a.internamentos || ""} onChange={e => set("internamentos", e.target.value)} /></Field>
      <Field label="Alergias"><input value={a.alergias || ""} onChange={e => set("alergias", e.target.value)} /></Field>
      <Field label="Histórico familiar"><textarea rows={2} value={a.historicoFamiliar || ""} onChange={e => set("historicoFamiliar", e.target.value)} /></Field>
    </SectionCard>
  );
}

// Medicamentos disponíveis no SUS (RENAME) / Farmácia Popular — lista das classes mais comuns em geriatria
const MEDS_SUS_FARMACIA_POPULAR = {
  // Cardiovascular
  "losartana": "Farmácia Popular (gratuito)", "captopril": "Farmácia Popular (gratuito)",
  "enalapril": "Farmácia Popular (gratuito)", "propranolol": "Farmácia Popular (gratuito)",
  "atenolol": "Farmácia Popular (gratuito)", "hidroclorotiazida": "Farmácia Popular (gratuito)",
  "anlodipino": "Farmácia Popular (gratuito)", "amlodipino": "Farmácia Popular (gratuito)",
  "sinvastatina": "Farmácia Popular (gratuito)", "aas": "Farmácia Popular (gratuito)",
  "furosemida": "SUS/RENAME", "espironolactona": "SUS/RENAME",
  "digoxina": "SUS/RENAME", "varfarina": "SUS/RENAME", "carvedilol": "SUS/RENAME",
  "metoprolol": "SUS/RENAME",
  // Diabetes
  "metformina": "Farmácia Popular (gratuito)", "glibenclamida": "Farmácia Popular (gratuito)",
  "insulina nph": "Farmácia Popular (gratuito)", "insulina regular": "Farmácia Popular (gratuito)",
  "gliclazida": "SUS/RENAME",
  // Respiratório
  "salbutamol": "Farmácia Popular (gratuito)", "beclometasona": "SUS/RENAME",
  // Psiquiátrico/Neurológico
  "fluoxetina": "Farmácia Popular (gratuito)", "amitriptilina": "SUS/RENAME",
  "haloperidol": "SUS/RENAME", "carbamazepina": "SUS/RENAME", "fenitoína": "SUS/RENAME",
  "diazepam": "SUS/RENAME", "levodopa": "SUS/RENAME (alto custo)",
  // Tireoide
  "levotiroxina": "Farmácia Popular (gratuito)",
  // Osteoporose
  "alendronato": "SUS/RENAME", "carbonato de cálcio": "SUS/RENAME",
  // Outros comuns
  "paracetamol": "SUS/RENAME", "omeprazol": "SUS/RENAME", "ranitidina": "SUS/RENAME",
  "prednisona": "SUS/RENAME", "dipirona": "SUS/RENAME",
};

// Nomes comerciais comuns → genérico disponível no SUS/Farmácia Popular
// ============================================================
// RECONHECIMENTO DE NOMES COMERCIAIS — expande nomes de marca para o
// nome genérico correspondente antes de qualquer checagem clínica
// (Beers, interações, gap terapêutico, hipóteses diagnósticas, custo),
// para que essas checagens funcionem também quando a médica escreve o
// nome comercial em vez do genérico.
// ============================================================
const NOME_COMERCIAL_PARA_GENERICO = {
  // Tireoide
  "puran t4": "levotiroxina", "synthroid": "levotiroxina",
  // Diabetes
  "glifage": "metformina", "glucophage": "metformina", "amaryl": "glimepirida",
  "daonil": "glibenclamida", "jardiance": "empagliflozina", "forxiga": "dapagliflozina",
  "trajenta": "linagliptina", "januvia": "sitagliptina", "galvus": "vildagliptina",
  "victoza": "liraglutida", "lantus": "insulina glargina", "basaglar": "insulina glargina",
  "novolin": "insulina nph", "humalog": "insulina lispro",
  // Cardiovascular
  "cozaar": "losartana", "aradois": "losartana", "diovan": "valsartana", "micardis": "telmisartana",
  "capoten": "captopril", "renitec": "enalapril", "coversyl": "perindopril", "vasopril": "ramipril",
  "tenormin": "atenolol", "inderal": "propranolol", "selozok": "metoprolol", "seloken": "metoprolol",
  "concor": "bisoprolol", "coreg": "carvedilol",
  "norvasc": "anlodipino", "adalat": "nifedipino",
  "lasix": "furosemida", "aldactone": "espironolactona",
  "digoxina nova química": "digoxina", "cardioxin": "digoxina",
  "marevan": "varfarina", "coumadin": "varfarina",
  "xarelto": "rivaroxabana", "eliquis": "apixabana", "pradaxa": "dabigatrana", "lixiana": "edoxabana",
  "plavix": "clopidogrel", "brilinta": "ticagrelor",
  "zocor": "sinvastatina", "lipitor": "atorvastatina", "crestor": "rosuvastatina",
  "aas infantil": "aas", "aspirina prevent": "aas",
  "isordil": "isossorbida",
  // Psiquiátrico/Neurológico
  "prozac": "fluoxetina", "eutimil": "fluoxetina",
  "zoloft": "sertralina", "lexapro": "escitalopram", "cipramil": "citalopram",
  "efexor": "venlafaxina", "cymbalta": "duloxetina",
  "remeron": "mirtazapina",
  "amytril": "amitriptilina", "tryptanol": "amitriptilina",
  "seroquel": "quetiapina", "risperdal": "risperidona", "zyprexa": "olanzapina",
  "haldol": "haloperidol",
  "depakene": "ácido valproico", "depakote": "divalproato",
  "carbolim": "carbamazepina", "tegretol": "carbamazepina",
  "hidantal": "fenitoína",
  "xanax": "alprazolam", "frontal": "alprazolam",
  "rivotril": "clonazepam", "lexotan": "bromazepam", "dienpax": "diazepam",
  "stilnox": "zolpidem",
  "lyrica": "pregabalina", "neurontin": "gabapentina",
  "dormonid": "midazolam", "lorax": "lorazepam", "insonium": "flurazepam", "dalparan": "flurazepam",
  "imovane": "zopiclona",
  "dimorf": "morfina", "oxycontin": "oxicodona", "durogesic": "fentanila",
  "metadon": "metadona", "palexia": "tapentadol", "tylex": "codeína",
  // Digestivo
  "losec": "omeprazol", "prilosec": "omeprazol", "peptazol": "omeprazol",
  "nexium": "esomeprazol", "pantozol": "pantoprazol", "pantoloc": "pantoprazol",
  "buscopan": "escopolamina",
  "plasil": "metoclopramida",
  // Corticoides
  "predsim": "prednisona", "meral": "prednisona",
  // Analgésicos/AINEs
  "voltaren": "diclofenaco", "cataflam": "diclofenaco",
  "tramal": "tramadol",
  // Osteoporose
  "fosamax": "alendronato",
};

function expandirNomesComerciais(texto) {
  if (!texto) return texto;
  let expandido = texto;
  const lower = texto.toLowerCase();
  Object.entries(NOME_COMERCIAL_PARA_GENERICO).forEach(([marca, generico]) => {
    // Fronteira de palavra para não capturar substrings indevidos (mesmo cuidado
    // já aplicado nas correções de bugs de regex de labs anteriores)
    const regex = new RegExp("\\b" + marca.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "\\b", "i");
    if (regex.test(lower) && !lower.includes(generico)) {
      expandido = expandido.replace(regex, (match) => `${match} (${generico})`);
    }
  });
  return expandido;
}

const MARCA_PARA_GENERICO_SUS = {
  "puran t4": { generico: "Levotiroxina", disponibilidade: "Farmácia Popular (gratuito)" },
  "synthroid": { generico: "Levotiroxina", disponibilidade: "Farmácia Popular (gratuito)" },
  "glifage": { generico: "Metformina", disponibilidade: "Farmácia Popular (gratuito)" },
  "glucophage": { generico: "Metformina", disponibilidade: "Farmácia Popular (gratuito)" },
  "amaryl": { generico: "Glimepirida", disponibilidade: "SUS/RENAME (verificar disponibilidade local)" },
  "daonil": { generico: "Glibenclamida", disponibilidade: "Farmácia Popular (gratuito)" },
  "cozaar": { generico: "Losartana", disponibilidade: "Farmácia Popular (gratuito)" },
  "aradois": { generico: "Losartana", disponibilidade: "Farmácia Popular (gratuito)" },
  "capoten": { generico: "Captopril", disponibilidade: "Farmácia Popular (gratuito)" },
  "renitec": { generico: "Enalapril", disponibilidade: "Farmácia Popular (gratuito)" },
  "tenormin": { generico: "Atenolol", disponibilidade: "Farmácia Popular (gratuito)" },
  "inderal": { generico: "Propranolol", disponibilidade: "Farmácia Popular (gratuito)" },
  "lasix": { generico: "Furosemida", disponibilidade: "SUS/RENAME" },
  "aldactone": { generico: "Espironolactona", disponibilidade: "SUS/RENAME" },
  "digoxina nova química": { generico: "Digoxina", disponibilidade: "SUS/RENAME" },
  "marevan": { generico: "Varfarina", disponibilidade: "SUS/RENAME" },
  "zocor": { generico: "Sinvastatina", disponibilidade: "Farmácia Popular (gratuito)" },
  "aas infantil": { generico: "AAS", disponibilidade: "Farmácia Popular (gratuito)" },
  "aspirina prevent": { generico: "AAS", disponibilidade: "Farmácia Popular (gratuito)" },
  "prozac": { generico: "Fluoxetina", disponibilidade: "Farmácia Popular (gratuito)" },
  "eutimil": { generico: "Fluoxetina", disponibilidade: "Farmácia Popular (gratuito)" },
  "carbolim": { generico: "Carbamazepina", disponibilidade: "SUS/RENAME" },
  "tegretol": { generico: "Carbamazepina", disponibilidade: "SUS/RENAME" },
  "hidantal": { generico: "Fenitoína", disponibilidade: "SUS/RENAME" },
  "haldol": { generico: "Haloperidol", disponibilidade: "SUS/RENAME" },
  "amytril": { generico: "Amitriptilina", disponibilidade: "SUS/RENAME" },
  "tramal": { generico: "Tramadol", disponibilidade: "não coberto — verificar alternativa" },
  "losec": { generico: "Omeprazol", disponibilidade: "SUS/RENAME" },
  "prilosec": { generico: "Omeprazol", disponibilidade: "SUS/RENAME" },
  "predsim": { generico: "Prednisona", disponibilidade: "SUS/RENAME" },
  "meral": { generico: "Prednisona", disponibilidade: "SUS/RENAME" },
  "buscopan": { generico: "Escopolamina — verificar necessidade real", disponibilidade: "não coberto" },
  "voltaren": { generico: "Diclofenaco", disponibilidade: "não coberto — considerar alternativa" },
  "cataflam": { generico: "Diclofenaco", disponibilidade: "não coberto — considerar alternativa" },
  "xanax": { generico: "Alprazolam", disponibilidade: "SUS/RENAME (evitar em idosos — Beers 2023)" },
  "rivotril": { generico: "Clonazepam", disponibilidade: "SUS/RENAME (evitar em idosos — Beers 2023)" },
  "lexapro": { generico: "Escitalopram", disponibilidade: "não coberto — considerar sertralina/fluoxetina (Farmácia Popular)" },
  "zoloft": { generico: "Sertralina", disponibilidade: "não coberto — verificar Farmácia Popular local" },
};

function verificarDisponibilidadeSUS(texto) {
  const linhas = texto.split("\n").map(l => l.trim()).filter(Boolean);
  const disponiveis = [];
  const naoEncontrados = [];
  const sugestoesGenerico = [];
  linhas.forEach(linha => {
    const lower = linha.toLowerCase();
    let encontrado = false;

    // Verifica se é nome de marca com genérico equivalente no SUS
    for (const [marca, info] of Object.entries(MARCA_PARA_GENERICO_SUS)) {
      if (lower.includes(marca)) {
        sugestoesGenerico.push({ medicacao: linha, marca, ...info });
        encontrado = true;
        break;
      }
    }
    if (encontrado) return;

    for (const [droga, disponibilidade] of Object.entries(MEDS_SUS_FARMACIA_POPULAR)) {
      if (lower.includes(droga)) {
        disponiveis.push({ medicacao: linha, droga, disponibilidade });
        encontrado = true;
        break;
      }
    }
    if (!encontrado) naoEncontrados.push(linha);
  });
  return { disponiveis, naoEncontrados, sugestoesGenerico };
}

// ============================================================
// ESTIMATIVA DE CUSTO MENSAL DO TRATAMENTO — valores aproximados de
// referência (genérico, preço médio de mercado em R$/mês para uso contínuo).
// São estimativas grosseiras para dar uma noção de carga financeira ao
// paciente — não substituem consulta de preço real em farmácia.
// ============================================================
const CUSTO_MENSAL_APROXIMADO = [
  { nome: "Losartana", regex: /losartana/i, custo: 15 },
  { nome: "Captopril", regex: /captopril/i, custo: 12 },
  { nome: "Enalapril", regex: /enalapril/i, custo: 12 },
  { nome: "Atenolol", regex: /atenolol/i, custo: 10 },
  { nome: "Propranolol", regex: /propranolol/i, custo: 8 },
  { nome: "Carvedilol", regex: /carvedilol/i, custo: 20 },
  { nome: "Anlodipino", regex: /anlodipino|amlodipino/i, custo: 12 },
  { nome: "Hidroclorotiazida", regex: /hidroclorotiazida/i, custo: 8 },
  { nome: "Furosemida", regex: /furosemida/i, custo: 10 },
  { nome: "Espironolactona", regex: /espironolactona/i, custo: 18 },
  { nome: "Sinvastatina", regex: /sinvastatina/i, custo: 15 },
  { nome: "Atorvastatina", regex: /atorvastatina/i, custo: 25 },
  { nome: "Rosuvastatina", regex: /rosuvastatina/i, custo: 35 },
  { nome: "AAS", regex: /\baas\b|ácido acetilsalicílico|aspirina/i, custo: 8 },
  { nome: "Clopidogrel", regex: /clopidogrel/i, custo: 40 },
  { nome: "Varfarina", regex: /varfarina|warfarina/i, custo: 15 },
  { nome: "Rivaroxabana", regex: /rivaroxabana/i, custo: 220 },
  { nome: "Apixabana", regex: /apixabana/i, custo: 240 },
  { nome: "Dabigatrana", regex: /dabigatrana/i, custo: 230 },
  { nome: "Metformina", regex: /metformina/i, custo: 15 },
  { nome: "Glibenclamida", regex: /glibenclamida/i, custo: 8 },
  { nome: "Gliclazida", regex: /gliclazida/i, custo: 25 },
  { nome: "Dapagliflozina", regex: /dapagliflozina/i, custo: 180 },
  { nome: "Empagliflozina", regex: /empagliflozina/i, custo: 190 },
  { nome: "Insulina NPH", regex: /insulina nph/i, custo: 40 },
  { nome: "Insulina Regular", regex: /insulina regular/i, custo: 40 },
  { nome: "Levotiroxina", regex: /levotiroxina/i, custo: 12 },
  { nome: "Omeprazol", regex: /omeprazol/i, custo: 10 },
  { nome: "Pantoprazol", regex: /pantoprazol/i, custo: 15 },
  { nome: "Sertralina", regex: /sertralina/i, custo: 18 },
  { nome: "Fluoxetina", regex: /fluoxetina/i, custo: 12 },
  { nome: "Escitalopram", regex: /escitalopram/i, custo: 45 },
  { nome: "Citalopram", regex: /(?<!es)citalopram/i, custo: 30 },
  { nome: "Mirtazapina", regex: /mirtazapina/i, custo: 35 },
  { nome: "Amitriptilina", regex: /amitriptilina/i, custo: 10 },
  { nome: "Quetiapina", regex: /quetiapina/i, custo: 40 },
  { nome: "Risperidona", regex: /risperidona/i, custo: 20 },
  { nome: "Haloperidol", regex: /haloperidol/i, custo: 12 },
  { nome: "Clonazepam", regex: /clonazepam/i, custo: 8 },
  { nome: "Alprazolam", regex: /alprazolam/i, custo: 10 },
  { nome: "Zolpidem", regex: /zolpidem/i, custo: 20 },
  { nome: "Gabapentina", regex: /gabapentina/i, custo: 30 },
  { nome: "Pregabalina", regex: /pregabalina/i, custo: 60 },
  { nome: "Prednisona", regex: /prednisona/i, custo: 10 },
  { nome: "Alendronato", regex: /alendronato/i, custo: 20 },
  { nome: "Cálcio + Vitamina D", regex: /cálcio.*vitamina d|carbonato de cálcio/i, custo: 25 },
  { nome: "Colecalciferol (Vit D)", regex: /colecalciferol|vitamina d(?!\s*e)/i, custo: 20 },
  { nome: "Digoxina", regex: /digoxina/i, custo: 10 },
  { nome: "Tramadol", regex: /tramadol/i, custo: 25 },
  { nome: "Dipirona", regex: /dipirona/i, custo: 8 },
  { nome: "Paracetamol", regex: /paracetamol/i, custo: 10 },
  { nome: "Valsartana", regex: /valsartana/i, custo: 30 },
  { nome: "Telmisartana", regex: /telmisartana/i, custo: 35 },
  { nome: "Perindopril", regex: /perindopril/i, custo: 25 },
  { nome: "Ramipril", regex: /ramipril/i, custo: 20 },
  { nome: "Bisoprolol", regex: /bisoprolol/i, custo: 18 },
  { nome: "Nebivolol", regex: /nebivolol/i, custo: 30 },
  { nome: "Nifedipino", regex: /nifedipino/i, custo: 12 },
  { nome: "Edoxabana", regex: /edoxabana/i, custo: 230 },
  { nome: "Ticagrelor", regex: /ticagrelor/i, custo: 180 },
  { nome: "Pravastatina", regex: /pravastatina/i, custo: 30 },
  { nome: "Linagliptina", regex: /linagliptina/i, custo: 90 },
  { nome: "Sitagliptina", regex: /sitagliptina/i, custo: 85 },
  { nome: "Vildagliptina", regex: /vildagliptina/i, custo: 80 },
  { nome: "Liraglutida", regex: /liraglutida/i, custo: 450 },
  { nome: "Insulina Glargina", regex: /insulina glargina/i, custo: 120 },
  { nome: "Insulina Lispro", regex: /insulina lispro/i, custo: 100 },
  { nome: "Duloxetina", regex: /duloxetina/i, custo: 70 },
  { nome: "Venlafaxina", regex: /venlafaxina/i, custo: 40 },
  { nome: "Bromazepam", regex: /bromazepam/i, custo: 10 },
  { nome: "Diazepam", regex: /\bdiazepam\b/i, custo: 8 },
  { nome: "Olanzapina", regex: /olanzapina/i, custo: 35 },
  { nome: "Divalproato/Ácido Valproico", regex: /divalproato|ácido valproico/i, custo: 30 },
  { nome: "Carbamazepina", regex: /carbamazepina/i, custo: 15 },
  { nome: "Fenitoína", regex: /fenitoína/i, custo: 12 },
  { nome: "Esomeprazol", regex: /esomeprazol/i, custo: 30 },
  { nome: "Prednisolona", regex: /prednisolona/i, custo: 15 },
  { nome: "Denosumabe", regex: /denosumabe/i, custo: 800 },
  { nome: "Risedronato", regex: /risedronato/i, custo: 40 },
  { nome: "Colchicina", regex: /colchicina/i, custo: 15 },
  { nome: "Alopurinol", regex: /alopurinol/i, custo: 10 },
];

function estimarCustoMensal(medicacoesTexto) {
  const textoExpandido = expandirNomesComerciais(garantirString(medicacoesTexto));
  const linhas = textoExpandido.split("\n").map(l => l.trim()).filter(Boolean);
  const identificados = [];
  const naoIdentificados = [];
  linhas.forEach(linha => {
    let achou = null;
    for (const item of CUSTO_MENSAL_APROXIMADO) {
      if (item.regex.test(linha)) { achou = item; break; }
    }
    if (achou) identificados.push({ medicacao: linha, nome: achou.nome, custo: achou.custo });
    else naoIdentificados.push(linha);
  });
  const total = identificados.reduce((s, i) => s + i.custo, 0);
  return { identificados, naoIdentificados, total };
}

// ============================================================
// EXTRAÇÃO/CÁLCULO DE TFG — centraliza a lógica já usada em outras telas
// (extrai dos labs se disponível, senão calcula por CKD-EPI 2021 a partir
// da creatinina), para reuso em verificações como ajuste renal de dose.
// ============================================================
function extrairOuCalcularTFG(labsTexto, idade, sexo) {
  const labs = garantirString(labsTexto).toLowerCase();
  const mTFG = labs.match(/(?:tfg|tgf|egfr|taxa de filtra)[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  let tfg = mTFG ? parseInt(mTFG[1]) : null;
  if (!tfg && idade) {
    const mCr = labs.match(/\b(?:cr(?:eatinina)?)\b[^\d]*(\d+[,.]\d+|\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
    if (mCr) {
      const cr = parseFloat(mCr[1].replace(',', '.'));
      if (cr > 0 && cr < 20) {
        const kappa = sexo === "F" ? 0.7 : 0.9;
        const alpha = sexo === "F" ? -0.241 : -0.302;
        const crK = cr / kappa;
        const tfgCalc = 142 * Math.pow(Math.min(crK, 1), alpha) * Math.pow(Math.max(crK, 1), -1.200) * Math.pow(0.9938, idade) * (sexo === "F" ? 1.012 : 1);
        tfg = Math.round(tfgCalc);
      }
    }
  }
  return tfg;
}

function MedicacoesTab({ consulta, updateConsulta, patient }) {
  const texto = consulta.medicacoesTexto || "";
  const linhas = texto.split("\n").map(l => l.trim()).filter(Boolean);
  const beersAlerts = linhas.filter(l => checkBeers(l));
  const interacoes = checkInteracoes(texto);

  const temHepatopatiaAtiva = (() => {
    const prob = consulta.problemas || {};
    if (prob["DHC"]) return true;
    const custom = (consulta.problemasCustom || []).filter(c => c.checked).map(c => (c.nome || "").toLowerCase());
    return custom.some(nome => /\bhepatopatia\b|\bcirrose\b|\bdhc\b/i.test(nome));
  })();
  const alertasEspeciais = checkAlertasEspeciais(texto, temHepatopatiaAtiva);
  const [showDisponibilidadeSUS, setShowDisponibilidadeSUS] = useState(false);
  const disponibilidadeSUS = verificarDisponibilidadeSUS(texto);
  const [showCustoMensal, setShowCustoMensal] = useState(false);
  const custoMensal = estimarCustoMensal(consulta.medicacoesTexto);
  const alertasDoseMaxima = verificarDoseMaximaDiaria(texto);

  // Carga anticolinérgica (ACB Scale)
  const [showACB, setShowACB] = useState(false);
  const cargaACB = calcularCargaAnticolinergica(consulta.medicacoesTexto);
  const indiceCarga = calcularIndiceCargaMedicamentosa(consulta.medicacoesTexto);

  // Omissões terapêuticas (START)
  const [showSTART, setShowSTART] = useState(false);
  const omissoesSTART = verificarOmissoesSTART(consulta, patient);

  // Ajuste de dose por função renal (TFG)
  const idadePaciente = calcIdade(patient?.ident?.dn);
  const sexoPaciente = patient?.ident?.sexo || "";
  const tfgAtual = extrairOuCalcularTFG(consulta.labsTexto, idadePaciente, sexoPaciente);
  const [showAjusteRenal, setShowAjusteRenal] = useState(false);
  const alertasAjusteRenal = verificarAjusteRenal(consulta.medicacoesTexto, tfgAtual);

  // Checagem cruzada: alergias medicamentosas registradas vs. medicações prescritas
  const alergiasTexto = (consulta.antecedentes || {}).alergias || "";
  const alertasAlergia = (() => {
    if (!alergiasTexto || /^nega/i.test(alergiasTexto.trim())) return [];
    // Extrai possíveis nomes de fármacos/classes mencionados no texto de alergias
    // (separa por vírgula, ponto-e-vírgula ou "e")
    const alergenos = alergiasTexto
      .split(/[,;]|(?:\be\b)/i)
      .map(s => s.trim().toLowerCase())
      .filter(s => s.length >= 4 && !/^nega|^nenhuma|^não|^sem/.test(s));

    const alertas = [];
    alergenos.forEach(alergeno => {
      // Remove palavras genéricas comuns que geram falso positivo
      const termoBusca = alergeno.replace(/\balergia\b|\bà\b|\ba\b|\bao\b/gi, "").trim();
      if (termoBusca.length < 4) return;
      linhas.forEach(linhaMed => {
        const medLower = linhaMed.toLowerCase();
        // Verifica correspondência direta do termo de alergia na linha de medicação
        if (medLower.includes(termoBusca)) {
          alertas.push({ alergeno: alergeno, medicacao: linhaMed });
        }
      });
    });
    return alertas;
  })();

  // Alertas específicos por comorbidade
  const prob = consulta.problemas || {};
  const alertasComorbidade = [];
  const lower2 = texto.toLowerCase();
  function temMedComorb(...drugs) {
    return drugs.some(d => new RegExp("(^|\\s|,|;|\\+|-|\\()" + d.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "i").test(lower2));
  }

  // RECATALOGAÇÃO AUTOMÁTICA — comorbidade recém-marcada sem medicação correspondente
  const probAtivo = consulta.problemas || {};
  if ((probAtivo["FA"] || probAtivo["Flutter atrial"]) && !temMedComorb("varfarina","warfarina","acenocumarol","rivaroxabana","apixabana","dabigatrana","edoxabana")) {
    alertasComorbidade.push({ tipo: "danger", msg: "🔗 FA/Flutter marcado na Lista de Problemas — nenhum anticoagulante identificado aqui. Verificar CHA₂DS₂-VASc na aba Lista de Problemas antes de decidir." });
  }
  if (probAtivo["Osteoporose"] && !temMedComorb("alendronato","risedronato","ibandronato","zoledronato","denosumabe","teriparatida","romosozumabe")) {
    alertasComorbidade.push({ tipo: "warning", msg: "🔗 Osteoporose marcada na Lista de Problemas — nenhum antirreabsortivo identificado aqui. Ver FRAX na aba Prevenção." });
  }
  if (probAtivo["DAC"] && !temMedComorb("aas","ácido acetilsalicílico","clopidogrel","ticagrelor","prasugrel")) {
    alertasComorbidade.push({ tipo: "warning", msg: "🔗 DAC marcada na Lista de Problemas — nenhum antiagregante identificado aqui." });
  }
  if (probAtivo["Hipotireoidismo"] && !temMedComorb("levotiroxina","puran","synthroid")) {
    alertasComorbidade.push({ tipo: "info", msg: "🔗 Hipotireoidismo marcado na Lista de Problemas — nenhuma levotiroxina identificada aqui. Verificar se é subclínico/em observação." });
  }

  // Betabloqueador em bradicardia/BAV
  const temBradicardia = (consulta.problemasCustom || []).filter(c => c.checked).some(c => /bradicardia|bav|bloqueio av/i.test(c.nome));
  if (temBradicardia && temMedComorb("propranolol","metoprolol","atenolol","carvedilol","bisoprolol","nebivolol","diltiazem","verapamil")) {
    alertasComorbidade.push({ tipo: "danger", msg: "⚠ BETABLOQUEADOR/BCC em bradicardia/BAV: risco de bloqueio AV avançado — revisar urgência e monitorar ECG" });
  }

  // IECA/BRA em hipercalemia
  const labs = consulta.labsTexto || "";
  const mK = labs.match(/\b(?:k|pot[aá]ssio)\b[^\d]*(\d+[,.]\d+|\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const kVal = mK ? parseFloat(mK[1].replace(",",".")) : null;
  if (kVal && kVal > 5.5 && temMedComorb("captopril","enalapril","lisinopril","ramipril","losartana","valsartana","irbesartana","espironolactona","eplerenona")) {
    alertasComorbidade.push({ tipo: "danger", msg: `⚠ IECA/BRA/POUPADOR DE K em hipercalemia (K ${kVal} mEq/L): risco de arritmia — reduzir dose ou suspender, monitorar ECG` });
  }

  // AINE em insuficiência cardíaca
  if ((prob["Insuficiência cardíaca"] || prob["IC"]) && temMedComorb("ibuprofeno","diclofenaco","naproxeno","indometacina","piroxicam","meloxicam","nimesulida","cetorolaco","celecoxibe")) {
    alertasComorbidade.push({ tipo: "danger", msg: "⚠ AINE em Insuficiência Cardíaca: causa retenção hídrica, piora da IC e reduz efeito dos diuréticos — contraindicado. Usar paracetamol" });
  }

  // Metformina em IC descompensada
  if ((prob["Insuficiência cardíaca"] || prob["IC"]) && temMedComorb("metformina")) {
    const ef = consulta.exameFisico || {};
    const temEdema = (ef.ext || "").toLowerCase().includes("edema");
    if (temEdema) alertasComorbidade.push({ tipo: "warning", msg: "⚠ Metformina em IC com edema: suspender se IC descompensada — risco de acidose lática por hipoperfusão" });
  }

  // Antipsicótico em Parkinson
  if ((prob["Doença de Parkinson"] || (consulta.problemasCustom || []).filter(c=>c.checked).some(c=>/parkinson/i.test(c.nome))) &&
    temMedComorb("haloperidol","risperidona","olanzapina","clorpromazina","metoclopramida","domperidona")) {
    alertasComorbidade.push({ tipo: "danger", msg: "⚠ ANTIPSICÓTICO/METOCLOPRAMIDA em Parkinson: piora grave do parkinsonismo — preferir quetiapina ou clozapina em baixas doses se necessário" });
  }

  // ISRS em osteoporose/queda
  if (prob["Osteoporose"] && temMedComorb("fluoxetina","sertralina","paroxetina","escitalopram","citalopram","fluvoxamina","venlafaxina","duloxetina")) {
    alertasComorbidade.push({ tipo: "info", msg: "ℹ ISRS em Osteoporose: uso prolongado associado a maior risco de fratura (inibição osteoblastos) — ponderar risco/benefício" });
  }

  // Corticoide crônico sem proteção
  if (temMedComorb("prednisona","prednisolona","dexametasona","metilprednisolona","hidrocortisona","betametasona")) {
    if (!temMedComorb("omeprazol","pantoprazol","lansoprazol","rabeprazol","esomeprazol")) {
      alertasComorbidade.push({ tipo: "warning", msg: "⚠ Corticoide sem proteção gástrica: adicionar IBP para profilaxia de úlcera péptica em uso crônico" });
    }
    if (!temMedComorb("cálcio","vitamina d","colecalciferol","calcifediol")) {
      alertasComorbidade.push({ tipo: "warning", msg: "⚠ Corticoide sem suplementação: adicionar cálcio 1000–1200 mg/dia + vitamina D 800–2000 UI/dia para prevenção de osteoporose" });
    }
  }

  // Diurético sem potássio em uso de digoxina
  if (temMedComorb("digoxina") && temMedComorb("furosemida","hidroclorotiazida","indapamida","clortalidona") && !temMedComorb("espironolactona","eplerenona","cloreto de potássio","gluconato de potássio")) {
    alertasComorbidade.push({ tipo: "warning", msg: "⚠ Digoxina + Diurético sem poupador de K: hipocalemia potencializa toxicidade digitálica — monitorar potássio" });
  }

  // Nitrato + Sildenafil
  if (temMedComorb("nitroglicerina","isossorbida","mononitrato","dinitrato") && temMedComorb("sildenafila","tadalafila","vardenafila","avanafila")) {
    alertasComorbidade.push({ tipo: "danger", msg: "⚠ NITRATO + iPDE5: hipotensão grave potencialmente fatal — contraindicação absoluta" });
  }

  // AINE em HAS
  if (prob["HAS"] && temMedComorb("ibuprofeno","diclofenaco","naproxeno","indometacina","piroxicam","meloxicam","nimesulida","cetorolaco","celecoxibe")) {
    alertasComorbidade.push({ tipo: "warning", msg: "⚠ AINE em HAS: eleva PA, reduz efeito de anti-hipertensivos e aumenta risco renal — preferir paracetamol" });
  }

  // Fluorquinolona em tendão (idoso + corticoide)
  if (temMedComorb("ciprofloxacino","levofloxacino","moxifloxacino") && temMedComorb("prednisona","prednisolona","dexametasona","metilprednisolona")) {
    alertasComorbidade.push({ tipo: "warning", msg: "⚠ Fluorquinolona + Corticoide: risco aumentado de ruptura de tendão (especialmente tendão de Aquiles) — monitorar dor em tendões" });
  }

  // Antidepressivo tricíclico em glaucoma
  if ((consulta.problemasCustom || []).filter(c => c.checked).some(c => /glaucoma/i.test(c.nome)) || prob["Glaucoma"]) {
    if (temMedComorb("amitriptilina","nortriptilina","imipramina","doxepina","clomipramina")) {
      alertasComorbidade.push({ tipo: "danger", msg: "⚠ Antidepressivo tricíclico em Glaucoma de ângulo fechado: risco de crise glaucomatosa aguda — contraindicado; usar ISRS" });
    }
  }

  // IECA/BRA em estenose bilateral de artéria renal
  const temEstenoserenal = (consulta.problemasCustom || []).filter(c => c.checked).some(c => /estenose.*renal|artéria renal/i.test(c.nome));
  if (temEstenoserenal && temMedComorb("captopril","enalapril","lisinopril","ramipril","losartana","valsartana","irbesartana","olmesartana")) {
    alertasComorbidade.push({ tipo: "danger", msg: "⚠ IECA/BRA em estenose bilateral de artéria renal: risco de IRA grave — contraindicado; monitorar creatinina" });
  }

  // Metformina em contraste (já planejado)
  const temContraste = (consulta.plano?.solicito || "").toLowerCase().includes("contraste") || garantirString(consulta.labsTexto).toLowerCase().includes("contraste");
  if (temContraste && temMedComorb("metformina")) {
    alertasComorbidade.push({ tipo: "warning", msg: "⚠ Metformina + Contraste iodado planejado: suspender 48h antes e 48h após o exame — risco de acidose lática" });
  }

  // Antipsicótico em demência sem justificativa
  if (temDiagnosticoDemencia(consulta) &&
      temMedComorb("haloperidol","risperidona","olanzapina","quetiapina","aripiprazol","ziprasidona")) {
    alertasComorbidade.push({ tipo: "warning", msg: "⚠ Antipsicótico em Demência: aumenta risco de AVC e mortalidade — reavaliar a cada 3 meses; esgotar medidas não farmacológicas" });
  }

  // Estatina em miopatia/rabdomiólise
  const temMiopatia = (consulta.problemasCustom || []).filter(c => c.checked).some(c => /miopatia|miosite|dermatomiosite|polimiosite/i.test(c.nome));
  if (temMiopatia && temMedComorb("sinvastatina","atorvastatina","rosuvastatina","pravastatina","lovastatina")) {
    alertasComorbidade.push({ tipo: "warning", msg: "⚠ Estatina em miopatia: risco de rabdomiólise — monitorar CPK, suspender se CPK > 10x LSN ou sintomas musculares" });
  }

  // Bifosfonato em hipocalcemia
  const mCa = labs.match(/(?:\bca\b(?!\s*[-\s]?(?:125|19-9|15-3|72-4|72\.4))|cálcio)[^\d]*(\d+[,.]\d+|\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const caVal = mCa ? parseFloat(mCa[1].replace(",",".")) : null;
  if (caVal && caVal < 8.5 && temMedComorb("alendronato","risedronato","ibandronato","zoledronato","ácido zoledrônico")) {
    alertasComorbidade.push({ tipo: "danger", msg: `⚠ Bisfosfonato em hipocalcemia (Ca ${caVal} mg/dL): contraindicado — corrigir cálcio e vitamina D antes de iniciar` });
  }

  // Sulfonilureia em idoso frágil
  const frailScore2 = Object.values((consulta.aga || {}).frail || {}).filter(Boolean).length;
  if (frailScore2 >= 3 && temMedComorb("glibenclamida","gliburida","glipizida","clorpropamida","glimepirida")) {
    alertasComorbidade.push({ tipo: "danger", msg: "⚠ Sulfonilureia em idoso FRÁGIL: alto risco de hipoglicemia grave e prolongada — substituir por linagliptina, sitagliptina ou insulina basal de baixa dose" });
  }

  // Anticolinérgico em demência
  if (temDiagnosticoDemencia(consulta) &&
      temMedComorb("oxibutinina","solifenacina","tolterodina","darifenacina","fesoterodina","flavoxato","trospio","difenidramina","hidroxizina","amitriptilina","nortriptilina","biperideno","triexifenidil")) {
    alertasComorbidade.push({ tipo: "danger", msg: "⚠ Anticolinérgico em Demência: piora cognitiva, delirium e risco de queda — contraindicado; usar mirabegrom para bexiga hiperativa" });
  }

  // Opioides sem laxante
  if (temMedComorb("morfina","codeína","tramadol","oxicodona","fentanil","buprenorfina","metadona") &&
      !temMedComorb("lactulose","macrogol","bisacodil","sena","picossulfato","polietilenoglicol","psyllium","docusato")) {
    alertasComorbidade.push({ tipo: "warning", msg: "⚠ Opioide sem laxante: constipação em 90% dos casos — prescrecer laxante profilático (macrogol, bisacodil ou sena)" });
  }
  const numMeds = linhas.length;
  const polifarmacia = numMeds >= 5;
  const polimedicacao = numMeds >= 10;

  // Sugestões de deprescrição baseadas nos fármacos detectados
  const temAAS = linhas.some(l => /\baas\b|ácido acetilsalicílico|aspirina/i.test(l));
  // Prevenção secundária: DAC, AVC, AIT, DAOP, FA, stent, bypass
  const temIndicacaoAAS = consulta.problemas?.["DAC"] || consulta.problemas?.["AVC"] ||
    consulta.problemas?.["AIT"] || consulta.problemas?.["DAOP"] || consulta.problemas?.["FA"] ||
    (consulta.problemasCustom || []).filter(c => c.checked).some(c =>
      /stent|bypass|angioplastia|infarto|coronariopat/i.test(c.nome));

  const DEPRESC = [
    { drug: ["omeprazol","pantoprazol","lansoprazol","rabeprazol","esomeprazol"], msg: "IBP: reavaliar indicação — uso prolongado aumenta risco de infecção, hipomagnesemia e fratura. Tentar desmame se sem indicação formal." },
    ...(temAAS && !temIndicacaoAAS ? [{ drug: ["aas","ácido acetilsalicílico"], msg: "AAS em prevenção PRIMÁRIA: benefício não supera risco de sangramento em idosos ≥ 70 anos sem doença cardiovascular estabelecida — considerar suspensão." }] : []),
    ...(temAAS && temIndicacaoAAS ? [{ drug: ["aas","ácido acetilsalicílico"], msg: "AAS em prevenção SECUNDÁRIA (DAC/AVC/DAOP estabelecida): manter. Verificar proteção gástrica com IBP." }] : []),
    { drug: ["zolpidem","zopiclona","eszopiclona"], msg: "Z-drug: associado a quedas, fraturas e declínio cognitivo em idosos — substituir por CBT-I ou trazodona se insônia." },
    { drug: ["diazepam","clonazepam","alprazolam","lorazepam","midazolam","bromazepam"], msg: "Benzodiazepínico: evitar em idosos — risco de quedas, delirium e dependência. Planejar desmame gradual." },
    { drug: ["glibenclamida","clorpropamida"], msg: "Sulfonilureia de longa ação: alto risco de hipoglicemia grave em idosos — substituir por glicazida MR ou inibidor de DPP-4." },
    { drug: ["metoclopramida"], msg: "Metoclopramida: risco de sintomas extrapiramidais — evitar uso crônico em idosos, especialmente parkinsonianos." },
    { drug: ["nifedipina"], msg: "Nifedipina de ação curta: associada a hipotensão e risco cardiovascular — substituir por anlodipino ou outro BCC de longa ação." },
    { drug: ["amiodarona"], msg: "Amiodarona: múltiplos efeitos adversos em idosos (tireóide, pulmão, fígado) — reavaliar indicação e alternativas." },
    { drug: ["digoxina"], msg: "Digoxina: janela terapêutica estreita em idosos, risco de toxicidade — considerar suspensão se FC controlada com betabloqueador." },
    { drug: ["tramadol"], msg: "Tramadol: risco de convulsões, hiponatremia e síndrome serotonérgica em idosos — preferir paracetamol ou opioide de baixa dose se dor intensa." },
    { drug: ["indometacina","cetorolaco"], msg: "Indometacina/Cetorolaco: AINEs de maior risco renal, GI e cardiovascular — substituir por paracetamol ou AINE mais seletivo em menor dose." },
    { drug: ["oxibutinina"], msg: "Oxibutinina: alta atividade anticolinérgica — substituir por mirabegrom (não anticolinérgico) ou solifenacina de baixa dose se necessário." },
    { drug: ["doxazosina","alfuzosina","terazosina","prazosina"], msg: "Alfa-bloqueador: hipotensão ortostática grave em idosos — evitar para HAS; pode manter para HPB se benefício." },
    { drug: ["clonidina"], msg: "Clonidina: hipotensão, bradicardia e efeito rebote na suspensão — substituir por outro anti-hipertensivo." },
    { drug: ["fenobarbital","primidona"], msg: "Fenobarbital/Primidona: sedação, quedas, interações — tentar substituição por antiepiléptico mais seguro (lamotrigina, levetiracetam)." },
    { drug: ["haloperidol","clorpromazina","levomepromazina"], msg: "Antipsicótico típico: maior risco de EPS e mortalidade em idosos — se necessário, preferir quetiapina ou aripiprazol." },
    { drug: ["meperidina","petidina"], msg: "Meperidina: acúmulo de metabólito neurotóxico (normeperidina) — risco de convulsões; contraindicada em idosos. Substituir por morfina ou tramadol." },
    { drug: ["prometazina","difenidramina","dexclorfeniramina","clorfeniramina"], msg: "Anti-histamínico 1ª geração: alta atividade anticolinérgica — risco de confusão e queda. Substituir por cetirizina ou loratadina se necessário." },
  ];

  const sugestoesDepresc = DEPRESC.filter(d =>
    d.drug.some(drug => linhas.some(l => l.toLowerCase().includes(drug)))
  );

  // Alertas de desprescrição avançados com planos detalhados
  const alertasDesprescricao = [];

  // 1. IBP sem indicação clara (uso crônico)
  const temIBP = linhas.some(l => /omeprazol|pantoprazol|lansoprazol|rabeprazol|esomeprazol/i.test(l));
  const temIndicacaoIBP = (consulta.problemas?.["DRGE"] || consulta.problemas?.["Úlcera péptica"] || consulta.problemas?.["Esofagite"] ||
    expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/\baas\b|ácido acetilsalicílico|aspirina|clopidogrel|varfarina|ibuprofeno|diclofenaco|prednisona|dexametasona|corticoide/));
  if (temIBP && !temIndicacaoIBP) {
    alertasDesprescricao.push({
      titulo: "⚠ IBP sem indicação clara — sugerir tentativa de desmame",
      tipo: "warning",
      itens: [
        "Uso crônico de IBP (>3 meses) sem indicação documentada (DRGE, úlcera, uso de AINE/AAS/anticoagulante)",
        "Riscos do uso prolongado: deficiência de B12, Mg, Ca; infecções intestinais (C. diff); pneumonia; osteoporose",
        "Plano de desmame sugerido:",
        "→ Semanas 1–2: manter dose atual",
        "→ Semanas 3–4: reduzir para dose mínima (omeprazol 20mg/dia)",
        "→ Semanas 5–8: tentar uso em dias alternados",
        "→ Após 8 semanas: tentar suspensão com uso por demanda se sintomas retornarem",
        "Orientar: elevar cabeceira, evitar alimentos ácidos, refeições menores",
      ]
    });
  }

  // 2. Benzodiazepínico em uso (>4 semanas implícito pelo uso continuado)
  const temBZD = linhas.some(l => /diazepam|clonazepam|alprazolam|lorazepam|midazolam|bromazepam|nitrazepam|zolpidem|zopiclona/i.test(l));
  if (temBZD) {
    alertasDesprescricao.push({
      titulo: "⚠ Benzodiazepínico / Z-drug — plano de retirada gradual",
      tipo: "danger",
      itens: [
        "Benzodiazepínicos e Z-drugs são potencialmente inapropriados em idosos (Critérios de Beers 2023)",
        "Riscos: quedas, fraturas de quadril, delirium, declínio cognitivo, dependência física",
        "Plano de retirada gradual sugerido (nunca suspender abruptamente):",
        "→ Converter para benzodiazepínico de meia-vida longa (diazepam) se necessário",
        "→ Reduzir 10–25% da dose a cada 1–2 semanas conforme tolerância",
        "→ Nas últimas etapas (doses baixas), reduzir mais lentamente",
        "→ Oferecer alternativa não farmacológica: TCC para insônia (CBT-I), higiene do sono",
        "→ Para ansiedade: considerar ISRS, buspirona ou pregabalina como substitutos",
        "Duração total do desmame: 4–16 semanas dependendo da dose e tempo de uso",
      ]
    });
  }

  // 3. Antipsicótico para demência
  const temAntipsicótico = linhas.some(l => /haloperidol|risperidona|quetiapina|olanzapina|aripiprazol|ziprasidona|clozapina|clorpromazina/i.test(l));
  const temDemência = temDiagnosticoDemencia(consulta);
  if (temAntipsicótico && temDemência) {
    alertasDesprescricao.push({
      titulo: "⚠ Antipsicótico em demência — reavaliar e tentar redução de dose",
      tipo: "warning",
      itens: [
        "Antipsicóticos em demência aumentam risco de AVC, morte súbita, sedação e piora cognitiva",
        "Indicação deve ser reavaliada a cada 3 meses — sintomas comportamentais frequentemente remitem",
        "Antes de manter/aumentar: esgotar medidas não farmacológicas (ambiente estruturado, rotina, estimulação)",
        "Plano de redução sugerido:",
        "→ Reduzir 25–50% da dose atual",
        "→ Aguardar 2–4 semanas observando recorrência dos sintomas",
        "→ Se estável: tentar suspensão",
        "→ Se piora: retornar à dose mínima eficaz",
        "Exceção: psicose grave ou agressividade com risco para si ou outros — reavaliar em 3 meses",
      ]
    });
  }

  return (
    <div>
      <SectionCard title="Medicações em uso" icon="ti-pill">
        {linhas.length > 0 && (
          <div style={{ marginBottom: "10px" }}>
            <button onClick={() => setShowDisponibilidadeSUS(!showDisponibilidadeSUS)} style={{ fontSize: "12px", display: "flex", alignItems: "center", gap: "6px" }}>
              <i className="ti ti-building-hospital" aria-hidden="true"></i>
              {showDisponibilidadeSUS ? "Ocultar" : "Verificar"} disponibilidade SUS/Farmácia Popular
            </button>
            {showDisponibilidadeSUS && (
              <div style={{ marginTop: "8px", padding: "10px 12px", background: "var(--color-background-secondary)", borderRadius: "8px", fontSize: "12px" }}>
                {disponibilidadeSUS.sugestoesGenerico.length > 0 && (
                  <div style={{ marginBottom: "8px" }}>
                    <div style={{ fontWeight: 700, marginBottom: "4px", color: "var(--color-text-warning)" }}>💊 Sugestão de substituição por genérico:</div>
                    {disponibilidadeSUS.sugestoesGenerico.map((s, i) => (
                      <div key={i} style={{ marginBottom: "4px" }}>
                        <div>{s.medicacao} → considerar <strong>{s.generico}</strong></div>
                        <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)" }}>{s.disponibilidade}</div>
                      </div>
                    ))}
                  </div>
                )}
                {disponibilidadeSUS.disponiveis.length > 0 && (
                  <div style={{ marginBottom: "8px" }}>
                    <div style={{ fontWeight: 700, marginBottom: "4px", color: "var(--color-text-success)" }}>✓ Acesso facilitado identificado:</div>
                    {disponibilidadeSUS.disponiveis.map((d, i) => (
                      <div key={i} style={{ marginBottom: "2px" }}>{d.medicacao} — <strong>{d.disponibilidade}</strong></div>
                    ))}
                  </div>
                )}
                {disponibilidadeSUS.naoEncontrados.length > 0 && (
                  <div>
                    <div style={{ fontWeight: 700, marginBottom: "4px", color: "var(--color-text-tertiary)" }}>ℹ Não identificado na lista padrão (verificar disponibilidade local):</div>
                    {disponibilidadeSUS.naoEncontrados.map((m, i) => <div key={i}>{m}</div>)}
                  </div>
                )}
                <div style={{ fontSize: "10px", color: "var(--color-text-tertiary)", marginTop: "6px" }}>
                  Lista baseada em RENAME/Farmácia Popular — pode variar conforme disponibilidade local. Confirme na farmácia da unidade.
                </div>
              </div>
            )}
          </div>
        )}
        {linhas.length > 0 && (
          <div style={{ marginBottom: "10px" }}>
            <button onClick={() => setShowCustoMensal(!showCustoMensal)} style={{ fontSize: "12px", display: "flex", alignItems: "center", gap: "6px" }}>
              <i className="ti ti-currency-real" aria-hidden="true"></i>
              {showCustoMensal ? "Ocultar" : "Estimar"} custo mensal do tratamento
            </button>
            {showCustoMensal && (
              <div style={{ marginTop: "8px", padding: "10px 12px", background: "var(--color-background-secondary)", borderRadius: "8px", fontSize: "12px" }}>
                {custoMensal.identificados.length > 0 && (
                  <div style={{ marginBottom: "8px" }}>
                    {custoMensal.identificados.map((item, i) => (
                      <div key={i} style={{ display: "flex", justifyContent: "space-between", marginBottom: "2px" }}>
                        <span>{item.nome}</span>
                        <span style={{ color: "var(--color-text-secondary)" }}>~R$ {item.custo}/mês</span>
                      </div>
                    ))}
                  </div>
                )}
                {custoMensal.total > 0 && (
                  <div style={{ display: "flex", justifyContent: "space-between", fontWeight: 700, fontSize: "13px", paddingTop: "6px", borderTop: "0.5px solid var(--color-border-tertiary)", marginBottom: "6px" }}>
                    <span>Total estimado</span>
                    <span style={{ color: "var(--color-text-warning)" }}>~R$ {custoMensal.total}/mês</span>
                  </div>
                )}
                {custoMensal.naoIdentificados.length > 0 && (
                  <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginBottom: "6px" }}>
                    Não estimado: {custoMensal.naoIdentificados.join("; ")}
                  </div>
                )}
                {custoMensal.total === 0 && custoMensal.identificados.length === 0 && (
                  <div style={{ color: "var(--color-text-tertiary)" }}>Nenhuma medicação da lista com preço de referência identificada.</div>
                )}
                <div style={{ fontSize: "10px", color: "var(--color-text-tertiary)", marginTop: "6px" }}>
                  Valores aproximados de referência (genérico, preço médio de mercado) — apenas para dar noção da carga financeira ao paciente. Não substitui consulta de preço real na farmácia. Muitos itens podem estar disponíveis gratuitamente pelo SUS/Farmácia Popular (ver acima).
                </div>
              </div>
            )}
          </div>
        )}
        {linhas.length > 0 && (
          <div style={{ marginBottom: "10px" }}>
            <button onClick={() => setShowACB(!showACB)} style={{ fontSize: "12px", display: "flex", alignItems: "center", gap: "6px" }}>
              <i className="ti ti-brain" aria-hidden="true"></i>
              {showACB ? "Ocultar" : "Calcular"} carga anticolinérgica (ACB Scale)
            </button>
            {showACB && (
              <div style={{ marginTop: "8px", padding: "10px 12px", background: "var(--color-background-secondary)", borderRadius: "8px", fontSize: "12px" }}>
                {cargaACB.encontrados.length > 0 ? (
                  <div style={{ marginBottom: "8px" }}>
                    {cargaACB.encontrados.map((item, i) => (
                      <div key={i} style={{ display: "flex", justifyContent: "space-between", marginBottom: "2px" }}>
                        <span>{item.nome}</span>
                        <span style={{ color: "var(--color-text-secondary)" }}>escore {item.escore}</span>
                      </div>
                    ))}
                  </div>
                ) : (
                  <div style={{ color: "var(--color-text-tertiary)" }}>Nenhuma medicação com atividade anticolinérgica conhecida identificada.</div>
                )}
                <div style={{ display: "flex", justifyContent: "space-between", fontWeight: 700, fontSize: "13px", paddingTop: "6px", borderTop: "0.5px solid var(--color-border-tertiary)" }}>
                  <span>Carga total (ACB)</span>
                  <span style={{ color: `var(--color-text-${cargaACB.corRisco})` }}>{cargaACB.total} — {cargaACB.risco}</span>
                </div>
                <div style={{ fontSize: "10px", color: "var(--color-text-tertiary)", marginTop: "6px" }}>
                  Escala ACB (Boustani et al.) — carga cumulativa ≥3 associada a maior risco de declínio cognitivo, quedas e delirium em idosos. Diferente do Beers (que avalia cada droga isoladamente), aqui o efeito é somado entre todas as medicações em uso.
                </div>
              </div>
            )}
          </div>
        )}
        {linhas.length > 0 && (
          <div style={{ marginBottom: "10px" }}>
            <button onClick={() => setShowSTART(!showSTART)} style={{ fontSize: "12px", display: "flex", alignItems: "center", gap: "6px" }}>
              <i className="ti ti-list-check" aria-hidden="true"></i>
              {showSTART ? "Ocultar" : "Verificar"} possíveis omissões terapêuticas (START)
            </button>
            {showSTART && (
              <div style={{ marginTop: "8px", padding: "10px 12px", background: "var(--color-background-secondary)", borderRadius: "8px", fontSize: "12px" }}>
                {omissoesSTART.length > 0 ? (
                  <div style={{ display: "grid", gap: "6px" }}>
                    {omissoesSTART.map((o, i) => (
                      <div key={i} style={{ background: "var(--color-background-warning)", border: "0.5px solid var(--color-border-warning)", borderRadius: "6px", padding: "8px 10px" }}>
                        <strong>{o.comorbidade}:</strong> {o.texto}
                      </div>
                    ))}
                  </div>
                ) : (
                  <div style={{ color: "var(--color-text-tertiary)" }}>Nenhuma omissão terapêutica identificada com base nas comorbidades ativas e medicações em uso.</div>
                )}
                <div style={{ fontSize: "10px", color: "var(--color-text-tertiary)", marginTop: "6px" }}>
                  Baseado nos critérios START (Screening Tool to Alert to Right Treatment) — sinaliza terapias potencialmente indicadas que podem estar faltando. Requer avaliação individual: pode haver contraindicação, decisão compartilhada ou meta de cuidado que justifique a omissão.
                </div>
              </div>
            )}
          </div>
        )}
        {linhas.length > 0 && tfgAtual != null && (
          <div style={{ marginBottom: "10px" }}>
            <button onClick={() => setShowAjusteRenal(!showAjusteRenal)} style={{ fontSize: "12px", display: "flex", alignItems: "center", gap: "6px" }}>
              <i className="ti ti-droplet-half-2" aria-hidden="true"></i>
              {showAjusteRenal ? "Ocultar" : "Verificar"} ajuste de dose por função renal (TFG {tfgAtual} mL/min)
            </button>
            {showAjusteRenal && (
              <div style={{ marginTop: "8px", padding: "10px 12px", background: "var(--color-background-secondary)", borderRadius: "8px", fontSize: "12px" }}>
                {alertasAjusteRenal.length > 0 ? (
                  <div style={{ display: "grid", gap: "6px" }}>
                    {alertasAjusteRenal.map((a, i) => (
                      <div key={i} style={{ background: "#f8d7da", border: "0.5px solid #dc3545", borderRadius: "6px", padding: "8px 10px" }}>
                        <strong>{a.nome}:</strong> {a.msg}
                      </div>
                    ))}
                  </div>
                ) : (
                  <div style={{ color: "var(--color-text-tertiary)" }}>Nenhuma medicação em uso com necessidade de ajuste renal identificada para a TFG atual.</div>
                )}
                <div style={{ fontSize: "10px", color: "var(--color-text-tertiary)", marginTop: "6px" }}>
                  TFG {tfgAtual >= 60 ? "extraída dos exames laboratoriais ou calculada por CKD-EPI" : "calculada/extraída"} — cortes de referência, não exaustivo. Confirmar em bula ou protocolo institucional para casos limítrofes.
                </div>
              </div>
            )}
          </div>
        )}
        {alertasDoseMaxima.length > 0 && (
          <div style={{ marginBottom: "12px" }}>
            {alertasDoseMaxima.map((a, i) => (
              <div key={i} style={{ background: a.excedeAbsoluto ? "#f8d7da" : "var(--color-background-warning)", border: `2px solid ${a.excedeAbsoluto ? "#dc3545" : "var(--color-border-warning)"}`, borderRadius: "8px", padding: "12px 14px", fontSize: "13px", marginBottom: "8px" }}>
                <div style={{ fontWeight: 700, color: a.excedeAbsoluto ? "#721c24" : "var(--color-text-warning)" }}>
                  ⚠ {a.excedeAbsoluto ? "DOSE ACIMA DO LIMITE ABSOLUTO" : "Dose acima do recomendado para idoso"}: {a.nome}
                </div>
                <div style={{ marginTop: "4px" }}>Medicação: <strong>{a.medicacao}</strong></div>
                <div style={{ marginTop: "2px" }}>Dose diária estimada: <strong>~{a.doseDiaria}mg</strong> · Máximo recomendado em idoso: <strong>{a.maxRecomendado}mg/dia</strong></div>
                {a.obs && <div style={{ fontSize: "12px", marginTop: "4px" }}>{a.obs}</div>}
              </div>
            ))}
          </div>
        )}
        {alertasAlergia.length > 0 && (
          <div style={{ marginBottom: "12px" }}>
            {alertasAlergia.map((a, i) => (
              <div key={i} style={{ background: "#f8d7da", border: "2px solid #dc3545", borderRadius: "8px", padding: "12px 14px", fontSize: "13px", marginBottom: "8px" }}>
                <div style={{ fontWeight: 700, color: "#721c24", display: "flex", alignItems: "center", gap: "6px" }}>
                  <i className="ti ti-alert-triangle-filled" aria-hidden="true"></i>
                  ⚠️ ALERTA DE ALERGIA: possível conflito com "{a.alergeno}"
                </div>
                <div style={{ marginTop: "4px" }}>Medicação prescrita: <strong>{a.medicacao}</strong></div>
                <div style={{ fontSize: "12px", marginTop: "4px", color: "#721c24" }}>Verifique se há relação com a alergia registrada nos antecedentes antes de manter esta prescrição.</div>
              </div>
            ))}
          </div>
        )}
        {alertasComorbidade.length > 0 && (
          <div style={{ marginBottom: "10px" }}>
            {alertasComorbidade.map((a, i) => (
              <Alert key={i} type={a.tipo}>{a.msg}</Alert>
            ))}
          </div>
        )}
        {alertasDesprescricao.length > 0 && (
          <div style={{ marginBottom: "10px" }}>
            {alertasDesprescricao.map((a, i) => (
              <div key={i} style={{ background: `var(--color-background-${a.tipo})`, border: `0.5px solid var(--color-border-${a.tipo})`, borderRadius: "8px", padding: "12px 14px", fontSize: "13px", marginBottom: "10px" }}>
                <div style={{ fontWeight: 700, color: `var(--color-text-${a.tipo})`, marginBottom: "6px" }}>{a.titulo}</div>
                {a.itens.map((item, j) => (
                  <div key={j} style={{ fontSize: "12px", padding: "2px 0", color: item.startsWith("→") ? "var(--color-text-info)" : "var(--color-text-primary)", fontWeight: item.startsWith("→") ? 500 : 400 }}>
                    {item.startsWith("→") ? item : `• ${item}`}
                  </div>
                ))}
              </div>
            ))}
          </div>
        )}
        {polifarmacia && (
          <div style={{ background: "var(--color-background-warning)", border: "0.5px solid var(--color-border-warning)", borderRadius: "8px", padding: "12px 14px", fontSize: "13px", marginBottom: "10px" }}>
            <div style={{ fontWeight: 700, color: "var(--color-text-warning)", marginBottom: "6px" }}>
              ⚠ {polimedicacao ? "Polimedicação" : "Polifarmácia"}: {numMeds} medicamentos
              {polimedicacao ? " (≥ 10 — risco muito elevado)" : " (≥ 5 — reavaliar indicações)"}
            </div>
            {sugestoesDepresc.length > 0 && (
              <div>
                <div style={{ fontWeight: 600, marginBottom: "4px" }}>Oportunidades de deprescrição identificadas:</div>
                {sugestoesDepresc.map((s, i) => (
                  <div key={i} style={{ marginBottom: "4px" }}>• {s.msg}</div>
                ))}
              </div>
            )}
          </div>
        )}
        {linhas.length > 0 && (
          <div style={{
            marginBottom: "14px", padding: "12px 14px", borderRadius: "10px",
            background: `var(--color-background-${indiceCarga.cor})`, border: `1px solid var(--color-border-${indiceCarga.cor})`,
          }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
              <div style={{ fontWeight: 700, fontSize: "14px", color: `var(--color-text-${indiceCarga.cor})` }}>
                <i className="ti ti-gauge" aria-hidden="true"></i> Índice de carga medicamentosa: {indiceCarga.indice}/10 — {indiceCarga.classificacao}
              </div>
            </div>
            <div style={{ fontSize: "11px", color: `var(--color-text-${indiceCarga.cor})`, marginTop: "4px" }}>
              Composto por: ACB {indiceCarga.componentes.acb.valor} pts · Beers {indiceCarga.componentes.beers.valor} alerta(s) · Interações {indiceCarga.componentes.interacoes.valor} · Polifarmácia {indiceCarga.componentes.polifarmacia.valor} medicação(ões). Visão rápida — consulte os painéis abaixo para detalhes de cada componente.
            </div>
          </div>
        )}
        {beersAlerts.length > 0 && (
          <Alert type="warning">
            <strong>⚠ Critérios de Beers 2023:</strong> {beersAlerts.length} medicação(ões) potencialmente inapropriada(s) para idosos: <em>{beersAlerts.join(", ")}</em>. Avalie risco/benefício individualmente.
          </Alert>
        )}
        {alertasEspeciais.length > 0 && (
          <div style={{ marginBottom: "10px" }}>
            {alertasEspeciais.map((a, i) => (
              <Alert key={i} type={a.tipo}>{a.msg}</Alert>
            ))}
          </div>
        )}
        {interacoes.length > 0 && (
          <div style={{ marginBottom: "10px" }}>
            {interacoes.map((msg, i) => (
              <Alert key={i} type="warning"><strong>⚠ Interação:</strong> {msg}</Alert>
            ))}
          </div>
        )}
        <textarea
          rows={10}
          value={texto}
          onChange={e => updateConsulta(p => ({ ...p, medicacoesTexto: e.target.value }))}
          placeholder={"Liste as medicações em uso, uma por linha. Ex:\nLosartana 50mg - 1cp pela manhã e à noite\nAAS 100mg - 1cp após almoço"}
        />
        <SugestoesMedicacao texto={texto} onEscolher={novo => updateConsulta(p => ({ ...p, medicacoesTexto: novo }))} />
      </SectionCard>

      <SectionCard title="Medicações de uso prévio / descontinuadas" icon="ti-notes" defaultOpen={false}>
        <textarea rows={3} value={consulta.medicacoesPrevias || ""} onChange={e => updateConsulta(p => ({ ...p, medicacoesPrevias: e.target.value }))} placeholder="Medicação, motivo da descontinuação..." />
      </SectionCard>
    </div>
  );
}

// ============================================================
// DETECÇÃO DE NEGAÇÃO — evita falsos positivos em texto livre
// ============================================================
// Verifica se um termo aparece no texto SEM estar negado (ex: "nega tontura", "sem febre")
// Detecta diagnóstico de demência tanto na lista fixa ("Síndrome demencial")
// quanto em comorbidades customizadas (ex: paciente digitou "Demência" ou
// "Doença de Alzheimer" como item livre em vez de usar o item fixo).
function temDiagnosticoDemencia(consulta) {
  const prob = consulta?.problemas || {};
  if (prob["Síndrome demencial"] || prob["Demência"] || prob["Doença de Alzheimer"]) return true;
  const custom = (consulta?.problemasCustom || []).filter(c => c.checked).map(c => (c.nome || "").toLowerCase());
  return custom.some(nome => /\bdem[eê]ncia\b|\balzheimer\b/i.test(nome));
}

function temSemNegacao(texto, termo) {
  if (!texto) return false;
  const lower = texto.toLowerCase();
  const termoLower = termo.toLowerCase();
  // Divide o texto em cláusulas — a negação não deve "vazar" através de conjunções
  // adversativas ou verbos de afirmação para outra parte da frase
  const clausulas = lower.split(/[.;]|(?:\bmas\b)|(?:\bporém\b)|(?:\bporem\b)|(?:\btodavia\b)|(?:\bcontudo\b)|(?:\bentretanto\b)|(?:\brefere\b)|(?:\bapresenta\b)|(?:\brelata\b)|(?:\bqueixa-se de\b)|(?:\bqueixa se de\b)/);

  for (const clausula of clausulas) {
    if (!clausula.includes(termoLower)) continue;
    // Dentro da cláusula, verifica se há palavra de negação antes do termo
    const idxTermo = clausula.indexOf(termoLower);
    const antes = clausula.slice(0, idxTermo);
    // Permite vírgulas, conectores (e/ou/nem) e acentos entre a palavra de negação e o
    // termo, já que é comum negar uma LISTA de sintomas: "nega tontura, dispneia ou palpitação".
    // Usa classe de caracteres com acentos (á-ö,ø-ÿ) em vez de \w, que não reconhece acentuação.
    const negado = /\b(nega|negando|sem|ausência de|ausencia de|não apresenta|nao apresenta|não tem|nao tem|não refere|nao refere|nunca teve|negativo para|exclui|descarta)\s*(?:[a-zà-öø-ÿ,]+\s+){0,6}$/.test(antes);
    if (!negado) return true; // achou ocorrência não negada em alguma cláusula
  }
  return false;
}

// Verifica se QUALQUER um dos termos aparece sem negação
function temAlgumSemNegacao(texto, ...termos) {
  return termos.some(t => temSemNegacao(texto, t));
}

function gerarHipotesesDiagnosticas(consulta, patient) {
  const queixas = garantirString(consulta.queixas).toLowerCase();
  const labs = garantirString(consulta.labsTexto).toLowerCase();
  const meds = expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase();
  const prob = consulta.problemas || {};
  const ef = consulta.exameFisico || {};
  const aga = consulta.aga || {};
  const idade = calcIdade(patient?.ident?.dn);
  const sexo = patient?.ident?.sexo || "";
  const F = sexo === "F";

  // Achata todos os sintomas marcados como positivos no ISDA (Interrogatório
  // Sintomatológico por Sistemas) em um texto único, para que hipóteses diagnósticas
  // considerem também sintomas marcados por lá, mesmo que não estejam escritos nas queixas.
  const isdaTexto = (() => {
    const isda = consulta.isda || {};
    const itens = [];
    Object.values(isda).forEach(sistema => {
      Object.entries(sistema || {}).forEach(([item, valor]) => {
        if (item !== "_obs" && valor) itens.push(item);
      });
    });
    return itens.join(" | ").toLowerCase();
  })();

  const hipoteses = [];

  function tem(...termos) {
    return termos.some(t => temSemNegacao(consulta.queixas || "", t) || labs.includes(t) || isdaTexto.includes(t));
  }
  function temMed(...termos) { return termos.some(t => meds.includes(t)); }
  function temProb(...termos) { return termos.some(t => prob[t]); }
  function mPA() {
    const m = (ef.paSentado || "").match(/(\d+)\s*[xX\/]\s*(\d+)/);
    return m ? { sis: parseInt(m[1]), dia: parseInt(m[2]) } : null;
  }

  // Queixas cardiovasculares
  if (tem("dispneia", "falta de ar", "cansaço", "cansado", "fadiga")) {
    if (temProb("Insuficiência cardíaca", "IC")) hipoteses.push({ diag: "Descompensação de IC", prob: "Alta", cor: "danger", motivo: "Dispneia/fadiga + IC conhecida" });
    if (temProb("DPOC", "Asma")) hipoteses.push({ diag: "Exacerbação de DPOC/Asma", prob: "Alta", cor: "danger", motivo: "Dispneia + doença pulmonar conhecida" });
    hipoteses.push({ diag: "Anemia", prob: "Moderada", cor: "warning", motivo: "Fadiga/dispneia — verificar Hb nos labs" });
    hipoteses.push({ diag: "Hipotireoidismo", prob: "Moderada", cor: "warning", motivo: "Fadiga frequente em idosos — verificar TSH" });
    if (tem("peito", "precordial", "angina", "aperto")) hipoteses.push({ diag: "Síndrome coronariana aguda", prob: "Alta", cor: "danger", motivo: "Dor precordial + dispneia" });
  }

  if (tem("edema", "inchaço", "perna inchada")) {
    if (temProb("Insuficiência cardíaca", "IC")) hipoteses.push({ diag: "Descompensação de IC (edema)", prob: "Alta", cor: "danger", motivo: "Edema + IC conhecida" });
    hipoteses.push({ diag: "Insuficiência venosa crônica", prob: "Moderada", cor: "warning", motivo: "Edema em MMII — comum em idosos" });
    hipoteses.push({ diag: "Hipoalbuminemia", prob: "Moderada", cor: "warning", motivo: "Edema — verificar albumina" });
    hipoteses.push({ diag: "Hipotireoidismo (mixedema)", prob: "Baixa", cor: "info", motivo: "Edema generalizado — verificar TSH" });
    if (tem("trombose", "tvp", "dor na perna", "calor na perna")) hipoteses.push({ diag: "TVP — Trombose venosa profunda", prob: "Alta", cor: "danger", motivo: "Edema unilateral + dor" });
  }

  if (tem("palpitação", "taquicardia", "coração acelerado", "coração batendo forte")) {
    hipoteses.push({ diag: "Fibrilação atrial / Flutter", prob: "Moderada", cor: "warning", motivo: "Palpitações — ECG indicado" });
    hipoteses.push({ diag: "Hipertireoidismo", prob: "Moderada", cor: "warning", motivo: "Palpitações + possível perda de peso — verificar TSH" });
    hipoteses.push({ diag: "Anemia", prob: "Moderada", cor: "warning", motivo: "Palpitações — verificar Hb" });
  }

  // Neurológico / cognitivo
  if (tem("tontura", "vertigem", "desequilíbrio")) {
    hipoteses.push({ diag: "Vertigem posicional paroxística benigna (VPPB)", prob: "Alta", cor: "warning", motivo: "Tontura posicional — mais comum em idosos" });
    hipoteses.push({ diag: "Hipotensão ortostática", prob: "Alta", cor: "warning", motivo: "Tontura ao levantar — verificar PA ortostática" });
    hipoteses.push({ diag: "Efeito adverso de medicação", prob: "Moderada", cor: "warning", motivo: "Tontura — revisar anti-hipertensivos, BZD, diuréticos" });
    if (tem("perda auditiva", "surdez", "ouvido")) hipoteses.push({ diag: "Síndrome de Ménière", prob: "Baixa", cor: "info", motivo: "Tontura + surdez + zumbido" });
  }

  if (tem("confusão", "delirium", "agitação", "desorientado", "desorientada")) {
    hipoteses.push({ diag: "Delirium — buscar causa precipitante", prob: "Alta", cor: "danger", motivo: "Confusão aguda — investigar infecção, med, desidratação, constipação" });
    hipoteses.push({ diag: "ITU (causa de delirium)", prob: "Alta", cor: "danger", motivo: "ITU é causa frequente de delirium em idosos — solicitar EAS/urocultura" });
    hipoteses.push({ diag: "Encefalopatia metabólica", prob: "Moderada", cor: "warning", motivo: "Confusão — verificar sódio, glicemia, função renal, hepática" });
  }

  if (tem("memória", "esquecimento", "cognitivo", "demência", "confundindo")) {
    if (tem("agudo", "súbito", "rápido")) {
      hipoteses.push({ diag: "Delirium / Encefalopatia aguda", prob: "Alta", cor: "danger", motivo: "Declínio cognitivo agudo — investigar causa precipitante" });
    } else {
      hipoteses.push({ diag: "Comprometimento cognitivo leve (CCL)", prob: "Moderada", cor: "warning", motivo: "Queixa de memória — aplicar MoCA/MEEM" });
      hipoteses.push({ diag: "Doença de Alzheimer", prob: "Moderada", cor: "warning", motivo: "Declínio cognitivo progressivo — padrão mais comum" });
      hipoteses.push({ diag: "Demência vascular", prob: "Moderada", cor: "warning", motivo: "Especialmente se HAS, DM, AVC prévio" });
      hipoteses.push({ diag: "Hipotireoidismo (causa reversível)", prob: "Moderada", cor: "warning", motivo: "Verificar TSH — causa tratável de declínio cognitivo" });
      hipoteses.push({ diag: "Deficiência de B12", prob: "Moderada", cor: "warning", motivo: "Causa reversível de declínio cognitivo — verificar B12" });
    }
  }

  if (tem("cefaleia", "dor de cabeça")) {
    hipoteses.push({ diag: "Arterite de células gigantes (ACG)", prob: "Moderada", cor: "danger", motivo: "Cefaleia em idoso > 50 anos — risco de cegueira, verificar VHS/PCR" });
    hipoteses.push({ diag: "Cefaleia tensional", prob: "Alta", cor: "info", motivo: "Causa mais comum de cefaleia" });
    if (tem("visual", "visão", "olho")) hipoteses.push({ diag: "Arterite temporal / Glaucoma agudo", prob: "Alta", cor: "danger", motivo: "Cefaleia + alteração visual — urgência" });
    const pa = mPA();
    if (pa && pa.sis >= 180) hipoteses.push({ diag: "Cefaleia hipertensiva / Urgência hipertensiva", prob: "Alta", cor: "danger", motivo: `PA ${ef.paSentado} + cefaleia` });
  }

  // Gastrointestinal
  if (tem("constipação", "intestino preso", "prisão de ventre")) {
    hipoteses.push({ diag: "Constipação funcional", prob: "Alta", cor: "info", motivo: "Muito prevalente em idosos — revisar dieta, hidratação, exercício, medicações" });
    hipoteses.push({ diag: "Hipotireoidismo", prob: "Moderada", cor: "warning", motivo: "Constipação + outros sintomas — verificar TSH" });
    hipoteses.push({ diag: "Hipercalcemia", prob: "Baixa", cor: "info", motivo: "Constipação + cansaço + poliúria — verificar cálcio" });
    if (temMed("opioide", "morfina", "codeína", "tramadol")) hipoteses.push({ diag: "Constipação induzida por opioides", prob: "Alta", cor: "warning", motivo: "Uso de opioide identificado nas medicações" });
  }

  if (tem("diarreia", "fezes líquidas", "dor abdominal") && !tem("constipação")) {
    hipoteses.push({ diag: "Gastroenterite infecciosa", prob: "Alta", cor: "warning", motivo: "Diarreia aguda — considerar hidratação e cultura de fezes" });
    if (temMed("antibiótico", "amoxicilina", "ciprofloxacino", "clindamicina")) hipoteses.push({ diag: "Infecção por C. difficile", prob: "Alta", cor: "danger", motivo: "Diarreia + uso recente de antibiótico — solicitar toxina C. diff" });
  }

  if (tem("náusea", "vômito") && !tem("tontura")) {
    hipoteses.push({ diag: "Efeito adverso de medicação", prob: "Alta", cor: "warning", motivo: "Náusea — revisar metformina, digoxina, opioide, antibiótico" });
    hipoteses.push({ diag: "Gastroparesia", prob: "Moderada", cor: "warning", motivo: "Especialmente em DM2 de longa data" });
  }

  // Musculoesquelético
  if (tem("dor articular", "artralgia", "artrite", "dor nas juntas")) {
    hipoteses.push({ diag: "Osteoartrite", prob: "Alta", cor: "info", motivo: "Causa mais comum de dor articular no idoso" });
    hipoteses.push({ diag: "Gota / Pseudogota", prob: "Moderada", cor: "warning", motivo: "Artrite aguda monoarticular — verificar ácido úrico" });
    if (tem("rigidez matinal", "rígido", "rigidez")) hipoteses.push({ diag: "Artrite reumatoide / Polimialgia reumática", prob: "Moderada", cor: "warning", motivo: "Rigidez matinal > 1h — verificar PCR/VHS/FR" });
  }

  if (tem("dor lombar", "lombalgia", "dor nas costas")) {
    hipoteses.push({ diag: "Doença degenerativa lombar / Estenose de canal", prob: "Alta", cor: "info", motivo: "Causa mais comum em idosos" });
    hipoteses.push({ diag: "Fratura vertebral por osteoporose", prob: "Moderada", cor: "warning", motivo: "Dor lombar aguda em idoso com osteoporose" });
    hipoteses.push({ diag: "Mieloma múltiplo", prob: "Baixa", cor: "info", motivo: "Dor óssea persistente + anemia — verificar proteinograma se suspeita" });
  }

  // Urinário
  if (tem("itu", "disúria", "ardência urinária", "urina turva", "urina com cheiro")) {
    hipoteses.push({ diag: "Infecção do trato urinário (ITU)", prob: "Alta", cor: "warning", motivo: "Sintomas urinários — solicitar EAS e urocultura" });
    hipoteses.push({ diag: "Bacteriúria assintomática", prob: "Moderada", cor: "info", motivo: "Comum em idosas — não tratar sem sintomas" });
  }

  if (tem("incontinência urinária", "perde urina", "urinar na roupa")) {
    hipoteses.push({ diag: "Incontinência urinária de urgência (hiperatividade vesical)", prob: "Alta", cor: "info", motivo: "Causa mais comum em idosos" });
    hipoteses.push({ diag: "Incontinência urinária de esforço", prob: "Moderada", cor: "info", motivo: F ? "Mais comum em mulheres" : "Menos comum em homens" });
    if (!F) hipoteses.push({ diag: "Hiperplasia prostática benigna (HPB)", prob: "Alta", cor: "warning", motivo: "Sintomas urinários em homem idoso" });
  }

  // Endócrino/metabólico
  if (tem("poliúria", "polidipsia", "sede excessiva", "urinar muito")) {
    hipoteses.push({ diag: "Descompensação de DM2", prob: "Alta", cor: "danger", motivo: "Poliúria/polidipsia + DM conhecido — verificar glicemia e HbA1c" });
    hipoteses.push({ diag: "Hipercalcemia", prob: "Moderada", cor: "warning", motivo: "Poliúria + constipação + fraqueza — verificar cálcio" });
  }

  if (tem("perda de peso", "emagrecimento")) {
    hipoteses.push({ diag: "Investigar neoplasia oculta", prob: "Moderada", cor: "danger", motivo: "Perda de peso não intencional em idoso — rastreio oncológico" });
    hipoteses.push({ diag: "Desnutrição / Sarcopenia", prob: "Alta", cor: "warning", motivo: "Avaliar MNA-SF, ingesta calórica e proteica" });
    hipoteses.push({ diag: "Hipertireoidismo", prob: "Moderada", cor: "warning", motivo: "Perda de peso + taquicardia/palpitações — verificar TSH" });
    hipoteses.push({ diag: "Depressão", prob: "Moderada", cor: "warning", motivo: "Perda de peso + anedonia/tristeza — aplicar PHQ-9" });
  }

  // Respiratório
  if (tem("tosse", "tosse crônica", "tosse seca")) {
    if (temMed("captopril","enalapril","lisinopril","ramipril","perindopril")) hipoteses.push({ diag: "Tosse por IECA", prob: "Alta", cor: "warning", motivo: "Tosse seca em uso de IECA — trocar por BRA" });
    hipoteses.push({ diag: "Doença do refluxo gastroesofágico (DRGE)", prob: "Moderada", cor: "warning", motivo: "Tosse crônica — causa frequente" });
    hipoteses.push({ diag: "Síndrome de gotejamento pós-nasal", prob: "Moderada", cor: "info", motivo: "Tosse com sensação de muco na garganta" });
    if (temProb("DPOC","Asma")) hipoteses.push({ diag: "Exacerbação de DPOC/Asma", prob: "Alta", cor: "danger", motivo: "Tosse + doença pulmonar conhecida" });
  }

  if (tem("hemoptise")) {
    hipoteses.push({ diag: "Investigar neoplasia pulmonar", prob: "Alta", cor: "danger", motivo: "Hemoptise em idoso é bandeira vermelha — solicitar TC de tórax, especialmente se tabagista" });
    hipoteses.push({ diag: "Bronquiectasias", prob: "Moderada", cor: "warning", motivo: "Causa comum de hemoptise recorrente — considerar TC de tórax de alta resolução" });
    if (temMed("varfarina","warfarina","rivaroxabana","apixabana","dabigatrana","edoxabana","clopidogrel","aas")) {
      hipoteses.push({ diag: "Hemoptise relacionada a anticoagulante/antiagregante", prob: "Moderada", cor: "warning", motivo: "Verificar INR/função renal e reavaliar risco-benefício da anticoagulação" });
    }
    hipoteses.push({ diag: "Tromboembolismo pulmonar", prob: "Moderada", cor: "danger", motivo: "Considerar especialmente se dispneia/dor torácica associadas — avaliar D-dímero/angioTC" });
    hipoteses.push({ diag: "Infecção respiratória (pneumonia, tuberculose, bronquite)", prob: "Moderada", cor: "warning", motivo: "Investigar com RX/TC tórax e história epidemiológica" });
  }

  if (tem("dispneia aos esforços", "cansaço ao caminhar", "intolerância ao esforço")) {
    hipoteses.push({ diag: "Insuficiência cardíaca com FE preservada (ICFEp)", prob: "Alta", cor: "warning", motivo: "Dispneia aos esforços em idoso — especialmente se HAS, FA, DM2" });
    hipoteses.push({ diag: "DPOC não diagnosticada", prob: "Moderada", cor: "warning", motivo: "Considerar espirometria em tabagistas ou ex-tabagistas" });
    hipoteses.push({ diag: "Descondicionamento físico / Sarcopenia", prob: "Alta", cor: "info", motivo: "Muito frequente em idosos sedentários" });
  }

  // Reumatológico
  if (tem("dor no ombro", "dor bilateral ombro", "dor na cintura pélvica", "dor no quadril bilateral")) {
    hipoteses.push({ diag: "Polimialgia reumática", prob: "Alta", cor: "warning", motivo: "Dor bilateral em cintura escapular/pélvica em idoso > 50 anos — verificar VHS/PCR" });
    hipoteses.push({ diag: "Osteoartrite glenoumeral", prob: "Moderada", cor: "info", motivo: "Causa degenerativa comum" });
  }

  if (tem("mão inchada", "mão edemaciada", "punho", "dedos inchados")) {
    hipoteses.push({ diag: "Artrite reumatoide", prob: "Moderada", cor: "warning", motivo: "Artrite simétrica de pequenas articulações — verificar FR, anti-CCP" });
    hipoteses.push({ diag: "Pseudogota (condrocalcinose)", prob: "Moderada", cor: "info", motivo: "Artrite cristalina em idoso" });
  }

  // Neurológico avançado
  if (tem("tremor", "mão tremendo", "tremor em repouso")) {
    hipoteses.push({ diag: "Tremor essencial", prob: "Alta", cor: "info", motivo: "Causa mais comum de tremor em idosos — piora com ação, melhora com álcool" });
    hipoteses.push({ diag: "Doença de Parkinson", prob: "Moderada", cor: "warning", motivo: "Tremor em repouso + bradicinesia + rigidez" });
    if (temMed("amiodarona","lítio","valproato","metoclopramida","haloperidol","risperidona")) hipoteses.push({ diag: "Tremor induzido por medicação", prob: "Alta", cor: "warning", motivo: "Fármaco tremorigênico detectado" });
  }

  if (tem("síncope", "desmaio", "perda de consciência", "apagou")) {
    hipoteses.push({ diag: "Síncope vasovagal", prob: "Alta", cor: "info", motivo: "Causa mais comum — precipitada por dor, calor, ortostase" });
    hipoteses.push({ diag: "Hipotensão ortostática", prob: "Alta", cor: "warning", motivo: "Muito prevalente em idosos — verificar PA ortostática" });
    hipoteses.push({ diag: "Arritmia cardíaca (FA, bloqueio AV)", prob: "Moderada", cor: "danger", motivo: "ECG urgente" });
    hipoteses.push({ diag: "Estenose aórtica grave", prob: "Moderada", cor: "danger", motivo: "Síncope de esforço em idoso — ecocardiograma" });
  }

  // Endócrino avançado
  if (tem("calor", "calor excessivo", "intolerância ao calor", "suor excessivo")) {
    hipoteses.push({ diag: "Hipertireoidismo", prob: "Moderada", cor: "warning", motivo: "Intolerância ao calor + palpitações + perda de peso — verificar TSH" });
    hipoteses.push({ diag: "Síndrome menopáusica / Ondas de calor", prob: "Alta", cor: "info", motivo: "Em mulheres na pós-menopausa" });
  }

  if (tem("frio", "intolerância ao frio", "frieira", "pele seca", "cabelo caindo")) {
    hipoteses.push({ diag: "Hipotireoidismo", prob: "Alta", cor: "warning", motivo: "Intolerância ao frio + pele seca + constipação — verificar TSH" });
  }

  // Hematológico
  if (tem("sangramento", "hematoma", "roxo", "equimose fácil")) {
    if (temMed("varfarina","warfarina","rivaroxabana","apixabana","dabigatrana","aas","clopidogrel")) {
      hipoteses.push({ diag: "Sangramento por anticoagulante/antiplaquetário", prob: "Alta", cor: "danger", motivo: "Fármaco anticoagulante ou antiplaquetário detectado" });
    }
    hipoteses.push({ diag: "Púrpura senil", prob: "Alta", cor: "info", motivo: "Muito comum em idosos — fragilidade capilar cutânea" });
    hipoteses.push({ diag: "Plaquetopenia", prob: "Moderada", cor: "warning", motivo: "Verificar plaquetas nos labs" });
  }

  // Psiquiátrico
  if (tem("ansiedade", "preocupação excessiva", "nervoso", "agitado")) {
    hipoteses.push({ diag: "Transtorno de ansiedade generalizada", prob: "Alta", cor: "warning", motivo: "Preocupação persistente e excessiva — PHQ-9 pode identificar componente depressivo" });
    hipoteses.push({ diag: "Ansiedade secundária a medicação", prob: "Moderada", cor: "warning", motivo: "Verificar: corticoide, broncodilatador, levotiroxina em dose excessiva, cafeína" });
    hipoteses.push({ diag: "Ansiedade por dor crônica", prob: "Moderada", cor: "info", motivo: "Dor não controlada é causa frequente de ansiedade em idosos" });
  }

  // Dor
  if (tem("dor nos ossos", "dor óssea", "dor difusa")) {
    hipoteses.push({ diag: "Deficiência de vitamina D / Osteomalácia", prob: "Alta", cor: "warning", motivo: "Dor óssea difusa em idoso — verificar 25-OH vitamina D" });
    hipoteses.push({ diag: "Mieloma múltiplo", prob: "Baixa", cor: "info", motivo: "Dor óssea + anemia + hipercalcemia" });
    hipoteses.push({ diag: "Metástase óssea", prob: "Baixa", cor: "info", motivo: "Se neoplasia conhecida" });
  }

  if (tem("fraqueza", "fraqueza muscular", "cansaço muscular")) {
    hipoteses.push({ diag: "Sarcopenia", prob: "Alta", cor: "warning", motivo: "Fraqueza muscular em idoso — avaliar força de preensão e SPPB" });
    hipoteses.push({ diag: "Hipotireoidismo", prob: "Moderada", cor: "warning", motivo: "Fraqueza + fadiga — verificar TSH" });
    hipoteses.push({ diag: "Hipocalemia", prob: "Moderada", cor: "warning", motivo: "Fraqueza muscular — verificar potássio" });
    hipoteses.push({ diag: "Polimiosite / Polimialgia reumática", prob: "Baixa", cor: "info", motivo: "Fraqueza proximal + dor — verificar CPK, VHS" });
  }

  // ============================================================
  // PONDERAÇÃO POR COMBINAÇÃO DE SINTOMAS
  // ============================================================
  // Quando múltiplos sintomas relacionados co-ocorrem na mesma queixa,
  // reforça hipóteses específicas em vez de apenas somar hipóteses isoladas de cada termo.
  const combinacoes = [
    {
      // Tontura + palpitação → prioriza causa arrítmica
      condicao: tem("tontura", "tonto") && tem("palpitação", "palpitacao", "coração acelerado", "coracao acelerado"),
      diagPromover: "Fibrilação atrial / Flutter",
      novaProb: "Alta",
      motivoExtra: " — combinação com palpitação reforça hipótese arrítmica",
    },
    {
      // Tontura + síncope → prioriza causa cardiovascular grave
      condicao: tem("tontura") && tem("síncope", "sincope", "desmaio", "apagou"),
      diagPromover: "Hipotensão ortostática",
      novaProb: "Alta",
      motivoExtra: " — combinação com síncope aumenta gravidade da investigação",
    },
    {
      // Dispneia + edema → prioriza IC
      condicao: tem("dispneia", "falta de ar") && tem("edema", "inchaço", "inchaco"),
      diagPromover: "Descompensação de IC",
      novaProb: "Alta",
      motivoExtra: " — combinação com edema reforça quadro de congestão",
    },
    {
      // Dispneia + dor torácica → prioriza síndrome coronariana
      condicao: tem("dispneia") && tem("dor no peito", "dor torácica", "dor toracica", "precordial"),
      diagPromover: "Síndrome coronariana aguda",
      novaProb: "Alta",
      motivoExtra: " — combinação com dor torácica é bandeira vermelha",
    },
    {
      // Cefaleia + alteração visual → prioriza urgência
      condicao: tem("cefaleia", "dor de cabeça") && tem("visão", "visao", "enxergar"),
      diagPromover: "Arterite temporal / Glaucoma agudo",
      novaProb: "Alta",
      motivoExtra: " — combinação com alteração visual é urgência oftalmo/neurológica",
    },
    {
      // Perda de peso + febre → prioriza investigação oncológica/infecciosa
      condicao: tem("perda de peso", "emagrecimento") && tem("febre", "febril"),
      diagPromover: "Investigar neoplasia oculta",
      novaProb: "Alta",
      motivoExtra: " — combinação com febre amplia diferencial para infecção crônica/neoplasia",
    },
    {
      // Confusão + febre → prioriza delirium infeccioso
      condicao: tem("confusão", "confusao", "desorientação", "desorientacao") && tem("febre", "febril"),
      diagPromover: "Delirium — buscar causa precipitante",
      novaProb: "Alta",
      motivoExtra: " — febre associada aponta fortemente para causa infecciosa do delirium",
    },
  ];

  combinacoes.forEach(c => {
    if (!c.condicao) return;
    const idx = hipoteses.findIndex(h => h.diag === c.diagPromover);
    if (idx >= 0) {
      hipoteses[idx] = {
        ...hipoteses[idx],
        prob: c.novaProb,
        cor: c.novaProb === "Alta" ? "danger" : hipoteses[idx].cor,
        motivo: hipoteses[idx].motivo + c.motivoExtra,
      };
    }
  });

  // ============================================================
  // HIPÓTESES ADICIONAIS — sintomas geriátricos comuns ainda não cobertos
  // ============================================================
  if (tem("constipação", "constipacao", "intestino preso")) {
    hipoteses.push({ diag: "Constipação funcional/dietética", prob: "Alta", cor: "info", motivo: "Causa mais comum — avaliar ingesta hídrica e de fibras" });
    if (meds.match(/opioide|tramadol|codeína|morfina|oxicodona/)) hipoteses.push({ diag: "Constipação induzida por opioide", prob: "Alta", cor: "warning", motivo: "Uso de opioide — considerar laxante profilático" });
    if (meds.match(/verapamil|anticolinérgico|amitriptilina|oxibutinina/)) hipoteses.push({ diag: "Constipação medicamentosa", prob: "Moderada", cor: "warning", motivo: "Medicação com efeito anticolinérgico/constipante" });
    if (prob["Hipotireoidismo"]) hipoteses.push({ diag: "Hipotireoidismo descompensado", prob: "Moderada", cor: "warning", motivo: "Hipotireoidismo conhecido — verificar TSH atual" });
  }

  if (tem("edema", "inchaço", "inchaco")) {
    hipoteses.push({ diag: "Insuficiência venosa crônica", prob: "Moderada", cor: "info", motivo: "Causa comum de edema de MMII em idosos" });
    if (meds.match(/anlodipino|nifedipino|amlodipino/)) hipoteses.push({ diag: "Edema por bloqueador de canal de cálcio", prob: "Alta", cor: "warning", motivo: "Efeito adverso dose-dependente comum — considerar redução de dose" });
    if (prob["Insuficiência cardíaca"] || prob["IC"]) hipoteses.push({ diag: "Descompensação de IC", prob: "Alta", cor: "danger", motivo: "IC conhecida — avaliar sinais de congestão, BNP, peso" });
    if (prob["DRC"]) hipoteses.push({ diag: "Síndrome nefrótica/sobrecarga volêmica renal", prob: "Moderada", cor: "warning", motivo: "DRC conhecida — avaliar proteinúria e função renal" });
  }

  if (tem("icterícia", "ictericia", "pele amarelada")) {
    hipoteses.push({ diag: "Obstrução biliar (coledocolitíase, neoplasia)", prob: "Alta", cor: "danger", motivo: "Icterícia em idoso — investigar com USG abdome, bilirrubinas, enzimas canaliculares" });
    hipoteses.push({ diag: "Hepatopatia", prob: "Moderada", cor: "warning", motivo: "Avaliar transaminases, tempo de protrombina" });
  }

  if (tem("hematúria", "hematuria", "sangue na urina")) {
    hipoteses.push({ diag: "Investigar neoplasia urotelial/vesical", prob: "Alta", cor: "danger", motivo: "Hematúria em idoso é bandeira vermelha — encaminhar urologia para cistoscopia" });
    hipoteses.push({ diag: "Infecção do trato urinário", prob: "Moderada", cor: "warning", motivo: "Causa mais comum — solicitar EAS/urocultura" });
    if (meds.match(/varfarina|warfarina|rivaroxabana|apixabana|dabigatrana|aas|clopidogrel/)) hipoteses.push({ diag: "Hematúria relacionada a anticoagulante/antiagregante", prob: "Moderada", cor: "warning", motivo: "Avaliar INR/adequação da dose — hematúria não deve ser atribuída só ao anticoagulante sem excluir causa estrutural" });
  }

  if (tem("disfagia", "dificuldade para engolir", "engasgo")) {
    hipoteses.push({ diag: "Disfagia orofaríngea relacionada à idade/sarcopenia", prob: "Moderada", cor: "warning", motivo: "Avaliar com teste de deglutição — risco de aspiração" });
    if (prob["Doença de Parkinson"] || prob["Síndrome demencial"]) hipoteses.push({ diag: "Disfagia neurogênica", prob: "Alta", cor: "danger", motivo: "Doença neurodegenerativa conhecida — risco elevado de pneumonia aspirativa" });
    hipoteses.push({ diag: "Causa estrutural (estenose, neoplasia esofágica)", prob: "Moderada", cor: "warning", motivo: "Considerar EDA especialmente se disfagia progressiva ou perda de peso associada" });
  }

  if (tem("insônia", "insonia", "dificuldade para dormir")) {
    hipoteses.push({ diag: "Insônia primária/higiene do sono inadequada", prob: "Alta", cor: "info", motivo: "Causa mais comum — reforçar higiene do sono antes de medicar" });
    if (tem("tristeza", "anedonia", "humor deprimido")) hipoteses.push({ diag: "Insônia secundária a depressão", prob: "Alta", cor: "warning", motivo: "Sintomas de humor associados — tratar causa base" });
    hipoteses.push({ diag: "Apneia obstrutiva do sono", prob: "Moderada", cor: "warning", motivo: "Considerar rastreio se ronco, pausas respiratórias ou sonolência diurna associados" });
  }

  if (tem("prurido", "coceira")) {
    hipoteses.push({ diag: "Xerose cutânea (pele seca)", prob: "Alta", cor: "info", motivo: "Causa mais comum em idosos — hidratação cutânea" });
    if (labs.match(/tfg\D*(\d+)/i) || prob["DRC"]) hipoteses.push({ diag: "Prurido urêmico", prob: "Moderada", cor: "warning", motivo: "DRC conhecida — prurido pode indicar necessidade de otimizar manejo da DRC" });
    if (labs.match(/bilirrubina/i)) hipoteses.push({ diag: "Prurido colestático", prob: "Moderada", cor: "warning", motivo: "Avaliar função hepática/biliar" });
  }

  if (tem("dor lombar", "lombalgia")) {
    hipoteses.push({ diag: "Osteoartrose/espondiloartrose degenerativa", prob: "Alta", cor: "info", motivo: "Causa mais comum em idosos" });
    if (prob["Osteoporose"]) hipoteses.push({ diag: "Fratura vertebral por compressão", prob: "Alta", cor: "danger", motivo: "Osteoporose conhecida — considerar RX de coluna se dor aguda/intensa" });
    hipoteses.push({ diag: "Estenose de canal lombar", prob: "Moderada", cor: "warning", motivo: "Considerar se claudicação neurogênica associada (dor que piora ao caminhar, melhora ao sentar)" });
  }

  if (tem("febre", "febril") && !tem("tosse", "disúria", "diarreia")) {
    hipoteses.push({ diag: "Investigar foco infeccioso oculto", prob: "Alta", cor: "warning", motivo: "Febre sem foco claro em idoso — considerar ITU atípica, endocardite, abscesso oculto" });
  }

  const vistos = new Set();
  return hipoteses.filter(h => {
    if (vistos.has(h.diag)) return false;
    vistos.add(h.diag);
    return true;
  });
}

// Sugere exame específico mais custo-efetivo baseado em sintoma-chave + tempo de evolução
function sugerirExamePorSintomaTempo(consulta) {
  try {
  const queixas = garantirString(consulta.queixas).toLowerCase();
  const sugestoes = [];

  // Extrai tempo de evolução mencionado (dias/semanas/meses/anos) — reconhece números
  // e também expressões em palavras/aproximadas comuns na linguagem clínica
  function extrairTempo(termoBusca) {
    const regexBase = "(?:" + termoBusca + ")[^.]{0,60}?";

    // 1. Padrão numérico direto: "3 dias", "2 meses"
    const regexNumerico = new RegExp(regexBase + "(\\d+)\\s*(dia|dias|semana|semanas|m[êe]s|meses|ano|anos)", "i");
    const mNum = queixas.match(regexNumerico);
    if (mNum && mNum[1] && mNum[2]) {
      const valor = parseInt(mNum[1]);
      const unidade = mNum[2].toLowerCase();
      let dias = valor;
      if (unidade.startsWith("semana")) dias = valor * 7;
      else if (unidade.startsWith("m")) dias = valor * 30;
      else if (unidade.startsWith("ano")) dias = valor * 365;
      return { valor, unidade, dias };
    }

    // 2. Números por extenso: "um mês", "uma semana", "dois dias"
    const numerosExtenso = { "um":1,"uma":1,"dois":2,"duas":2,"três":3,"tres":3,"quatro":4,"cinco":5,"seis":6,"sete":7,"oito":8,"dez":10 };
    const regexExtenso = new RegExp(regexBase + "(um|uma|dois|duas|três|tres|quatro|cinco|seis|sete|oito|dez)\\s*(dia|dias|semana|semanas|m[êe]s|meses|ano|anos)", "i");
    const mExt = queixas.match(regexExtenso);
    if (mExt) {
      const valor = numerosExtenso[mExt[1].toLowerCase()] || 1;
      const unidade = mExt[2].toLowerCase();
      let dias = valor;
      if (unidade.startsWith("semana")) dias = valor * 7;
      else if (unidade.startsWith("m")) dias = valor * 30;
      else if (unidade.startsWith("ano")) dias = valor * 365;
      return { valor, unidade, dias };
    }

    // 3. Expressões aproximadas: "desde ontem", "recentemente", "há alguns dias", "faz tempo"
    const regexOntem = new RegExp(regexBase + "(desde ontem|ontem)", "i");
    if (regexOntem.test(queixas)) return { valor: 1, unidade: "dia", dias: 1, aproximado: true };

    const regexHoje = new RegExp(regexBase + "(hoje|hoje pela manh[ãa]|neste momento)", "i");
    if (regexHoje.test(queixas)) return { valor: 0, unidade: "dia", dias: 0, aproximado: true };

    const regexAlgunsDias = new RegExp(regexBase + "(alguns dias|poucos dias)", "i");
    if (regexAlgunsDias.test(queixas)) return { valor: 3, unidade: "dias", dias: 3, aproximado: true };

    const regexRecente = new RegExp(regexBase + "(recentemente|recente|há pouco|ha pouco)", "i");
    if (regexRecente.test(queixas)) return { valor: 5, unidade: "dias", dias: 5, aproximado: true };

    const regexFazTempo = new RegExp(regexBase + "(faz tempo|há tempos|ha tempos|de longa data|há muito tempo|ha muito tempo|cr[ôo]nic[ao])", "i");
    if (regexFazTempo.test(queixas)) return { valor: 6, unidade: "meses", dias: 180, aproximado: true };

    const regexSemanaPassada = new RegExp(regexBase + "(semana passada)", "i");
    if (regexSemanaPassada.test(queixas)) return { valor: 1, unidade: "semana", dias: 7, aproximado: true };

    const regexMesPassado = new RegExp(regexBase + "(mês passado|mes passado)", "i");
    if (regexMesPassado.test(queixas)) return { valor: 1, unidade: "mês", dias: 30, aproximado: true };

    return null;
  }

  // Cefaleia
  if (temAlgumSemNegacao(consulta.queixas, "cefaleia", "dor de cabeça")) {
    const tempo = extrairTempo("cefaleia|dor de cabeça");
    if (tempo && tempo.dias <= 7) {
      sugestoes.push({ sintoma: "Cefaleia aguda (< 7 dias)", exame: "TC de crânio sem contraste", motivo: "Cefaleia de início recente em idoso — excluir causa estrutural/hemorrágica antes de tratamento sintomático" });
    } else if (tempo && tempo.dias >= 30) {
      sugestoes.push({ sintoma: `Cefaleia crônica (${tempo.valor} ${tempo.unidade})`, exame: "VHS/PCR + RNM de crânio se sinais de alarme", motivo: "Cefaleia crônica em idoso — rastrear arterite de células gigantes e causas estruturais" });
    }
  }

  // Dispneia
  if (temAlgumSemNegacao(consulta.queixas, "dispneia", "falta de ar")) {
    const tempo = extrairTempo("dispneia|falta de ar");
    if (tempo && tempo.dias <= 3) {
      sugestoes.push({ sintoma: "Dispneia aguda (≤ 3 dias)", exame: "ECG + RX tórax + BNP/troponina se disponível", motivo: "Dispneia aguda — excluir síndrome coronariana, IC descompensada ou TEP" });
    } else if (tempo && tempo.dias >= 30) {
      sugestoes.push({ sintoma: `Dispneia crônica (${tempo.valor} ${tempo.unidade})`, exame: "Ecocardiograma + espirometria", motivo: "Dispneia crônica — diferenciar causa cardíaca vs. pulmonar" });
    }
  }

  // Dor abdominal
  if (temAlgumSemNegacao(consulta.queixas, "dor abdominal", "dor na barriga")) {
    const tempo = extrairTempo("dor abdominal|dor na barriga");
    if (tempo && tempo.dias <= 2) {
      sugestoes.push({ sintoma: "Dor abdominal aguda (≤ 2 dias)", exame: "USG de abdome + hemograma + PCR", motivo: "Dor abdominal aguda em idoso — maior risco de abdome cirúrgico, menor sensibilidade ao exame físico clássico" });
    } else if (tempo && tempo.dias >= 30) {
      sugestoes.push({ sintoma: `Dor abdominal crônica (${tempo.valor} ${tempo.unidade})`, exame: "USG abdome + EDA/colonoscopia conforme localização", motivo: "Dor abdominal crônica — investigar causa estrutural, incluindo rastreio oncológico se indicado" });
    }
  }

  // Tontura/vertigem
  if (temAlgumSemNegacao(consulta.queixas, "tontura", "vertigem")) {
    const tempo = extrairTempo("tontura|vertigem");
    if (tempo && tempo.dias <= 7) {
      sugestoes.push({ sintoma: "Tontura aguda (≤ 7 dias)", exame: "PA ortostática + ECG + glicemia capilar", motivo: "Tontura aguda — descartar causa cardiovascular ou metabólica antes de rotular como labiríntica" });
    } else if (tempo && tempo.dias >= 30) {
      sugestoes.push({ sintoma: `Tontura crônica (${tempo.valor} ${tempo.unidade})`, exame: "Avaliação otoneurológica + revisão de medicações", motivo: "Tontura crônica — frequentemente multifatorial e relacionada a polifarmácia em idosos" });
    }
  }

  // Perda de peso
  if (temAlgumSemNegacao(consulta.queixas, "perda de peso", "emagrecimento")) {
    const tempo = extrairTempo("perda de peso|emagrecimento");
    sugestoes.push({
      sintoma: tempo ? `Perda de peso (${tempo.valor} ${tempo.unidade})` : "Perda de peso não intencional",
      exame: "Hemograma + PCR/VHS + função tireoidiana + rastreio oncológico direcionado por idade/sexo",
      motivo: "Perda de peso não intencional em idoso — investigação inicial ampla antes de atribuir a causas benignas"
    });
  }

  // Fadiga/cansaço
  if (temAlgumSemNegacao(consulta.queixas, "fadiga", "cansaço") && !temSemNegacao(consulta.queixas, "dispneia")) {
    const tempo = extrairTempo("fadiga|cansaço");
    if (tempo && tempo.dias >= 30) {
      sugestoes.push({ sintoma: `Fadiga crônica (${tempo.valor} ${tempo.unidade})`, exame: "Hemograma + TSH + B12/folato + glicemia + função renal/hepática", motivo: "Fadiga crônica — painel básico custo-efetivo para causas reversíveis mais comuns" });
    }
  }

  // Febre
  if (temSemNegacao(consulta.queixas, "febre")) {
    const tempo = extrairTempo("febre");
    if (tempo && tempo.dias <= 3) {
      sugestoes.push({ sintoma: "Febre aguda (≤ 3 dias)", exame: "Hemograma + PCR + EAS/urocultura + RX tórax se sintomas respiratórios", motivo: "Febre aguda em idoso — rastreio direcionado (ITU e pneumonia são as causas mais comuns e podem ter apresentação atípica)" });
    } else if (tempo && tempo.dias > 14) {
      sugestoes.push({ sintoma: `Febre prolongada (${tempo.valor} ${tempo.unidade})`, exame: "Hemograma + PCR/VHS + hemoculturas + USG/TC conforme foco suspeito", motivo: "Febre de origem obscura em idoso — investigação ampliada, incluir endocardite e neoplasia no diagnóstico diferencial" });
    }
  }

  return sugestoes;
  } catch (e) {
    console.error("Erro ao sugerir exames por sintoma:", e);
    return [];
  }
}

// Lista canônica de sistemas/itens do Interrogatório Sintomatológico por Sistemas (ISDA).
// Extraída como função compartilhada para que QueixasTab (preenchimento) e ConsultaCompletaPrint
// (impressão) usem exatamente a mesma lista — evita que a impressão fique desatualizada/divergente.
function getSistemasISDA(sexoPac) {
  return [
    { chave: "geral", label: "Geral", icone: "ti-user", itens: ["Febre", "Calafrios", "Sudorese noturna", "Alteração de peso", "Astenia", "Anorexia", "Edema", "Linfonodomegalia"] },
    { chave: "pele", label: "Pele e Anexos", icone: "ti-hand-finger", itens: ["Prurido", "Ressecamento", "Lesões de pele", "Alteração de cor", "Alteração ungueal", "Alopecia"] },
    { chave: "respiratorio", label: "Sistema Respiratório", icone: "ti-lungs", itens: ["Tosse", "Expectoração", "Hemoptise", "Dispneia aos esforços", "Dispneia em repouso", "Chiado torácico", "Dor torácica ventilatório-dependente", "Roncos", "Apneia do sono", "Obstrução nasal", "Coriza", "Espirros", "Epistaxe", "Prurido nasal", "Hiposmia", "Anosmia", "Rinorreia", "Dor facial"] },
    { chave: "cardio", label: "Sistema Cardiovascular", icone: "ti-heartbeat", itens: ["Dor torácica", "Palpitações", "Dispneia aos esforços", "Dispneia em repouso", "Ortopneia", "Dispneia paroxística noturna", "Edema de membros inferiores", "Claudicação intermitente", "Síncope", "Lipotímia"] },
    { chave: "gastro", label: "Sistema Gastrointestinal", icone: "ti-stomach", itens: ["Xerostomia", "Sialorreia", "Lesões em cavidade oral", "Sangramento gengival", "Halitose", "Alteração do paladar", "Disfagia", "Odinofagia", "Rouquidão", "Disfonia", "Pirose", "Refluxo", "Regurgitação", "Náuseas", "Vômitos", "Dor abdominal", "Hematêmese", "Melena", "Hematoquezia", "Saciedade precoce", "Distensão abdominal", "Flatulência", "Constipação", "Diarreia", "Alternância do hábito intestinal", "Tenesmo", "Colúria", "Acolia fecal"] },
    { chave: "urinario", label: "Sistema Geniturinário", icone: "ti-droplet", itens: ["Disúria", "Polaciúria", "Noctúria", "Oligúria", "Anúria", "Poliúria", "Hesitação", "Jato fraco", "Gotejamento", "Sensação de esvaziamento incompleto", "Retenção urinária", "Hematúria", "Incontinência urinária", "Dor lombar"] },
    ...(sexoPac === "M" ? [{ chave: "masculino", label: "Masculino", icone: "ti-gender-male", itens: ["Disfunção erétil", "Dor testicular", "Massa testicular", "Corrimento uretral"] }] : []),
    ...(sexoPac === "F" ? [{ chave: "feminino", label: "Feminino", icone: "ti-gender-female", itens: ["Corrimento vaginal", "Sangramento vaginal", "Prurido", "Dor pélvica", "Dispareunia", "Menopausa", "Prolapso vaginal"] }] : []),
    { chave: "musculo", label: "Sistema Musculoesquelético", icone: "ti-bone", itens: ["Artralgia", "Rigidez matinal", "Edema articular", "Calor local", "Limitação funcional", "Mialgia", "Fraqueza muscular", "Cãibras"] },
    { chave: "neuro", label: "Sistema Neurológico", icone: "ti-brain", itens: ["Cefaleia", "Tontura", "Síncope", "Lipotímia", "Tremores", "Convulsões", "Alteração de memória", "Alteração da linguagem", "Paresias", "Paralisias", "Dormência", "Formigamentos", "Alteração da marcha", "Incoordenação", "Alteração de equilíbrio", "Movimentos involuntários", "Alteração de sensibilidade"] },
  ];
}

function QueixasTab({ consulta, updateConsulta, patient }) {
  const hipoteses = gerarHipotesesDiagnosticas(consulta, patient);
  const examesSugeridos = sugerirExamePorSintomaTempo(consulta);
  const [showHipoteses, setShowHipoteses] = useState(false);

  return (
    <div>
      <SectionCard title="Queixas" icon="ti-message">
        <textarea rows={8} value={consulta.queixas} onChange={e => updateConsulta(p => ({ ...p, queixas: e.target.value }))} placeholder="Descreva a queixa principal e a história da doença atual..." />
        <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginTop: "6px" }}>
          💡 Dica: mencionar o tempo de evolução (ex: "há 3 dias", "há 2 meses") ativa sugestões automáticas de exames mais direcionados.
        </div>
      </SectionCard>

      <SectionCard title="Interrogatório sintomatológico por sistemas (ISDA)" icon="ti-clipboard-list" defaultOpen={true}>
        <p style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginTop: 0, marginBottom: "10px" }}>
          Marque os sintomas presentes em cada sistema. Sistemas sem nenhum item marcado podem ser considerados "sem queixas" para fins de registro.
        </p>
        {(() => {
          const isda = consulta.isda || {};
          const setIsda = (sistema, item, valor) => updateConsulta(p => ({
            ...p,
            isda: { ...(p.isda || {}), [sistema]: { ...((p.isda || {})[sistema] || {}), [item]: valor } },
          }));
          const setIsdaObs = (sistema, valor) => updateConsulta(p => ({
            ...p,
            isda: { ...(p.isda || {}), [sistema]: { ...((p.isda || {})[sistema] || {}), _obs: valor } },
          }));

          const sexoPac = patient?.ident?.sexo || "";

          const SISTEMAS = getSistemasISDA(sexoPac);

          return (
            <div style={{ display: "grid", gap: "8px" }}>
              {SISTEMAS.map(sis => {
                const dadosSistema = isda[sis.chave] || {};
                const marcados = sis.itens.filter(it => dadosSistema[it]).length;
                return (
                  <div key={sis.chave} style={{ border: "0.5px solid var(--color-border-tertiary)", borderRadius: "8px", padding: "10px 12px" }}>
                    <div style={{ display: "flex", alignItems: "center", gap: "6px", marginBottom: "8px", fontWeight: 600, fontSize: "13px" }}>
                      <i className={"ti " + sis.icone} aria-hidden="true"></i>
                      {sis.label}
                      {marcados > 0 && (
                        <span style={{ fontSize: "10px", padding: "1px 7px", borderRadius: "8px", background: "var(--color-background-warning)", color: "var(--color-text-warning)", fontWeight: 700 }}>
                          {marcados} positivo(s)
                        </span>
                      )}
                    </div>
                    <div style={{ display: "flex", flexWrap: "wrap", gap: "5px", marginBottom: "6px" }}>
                      {sis.itens.map(item => {
                        const sel = !!dadosSistema[item];
                        return (
                          <label key={item} onClick={e => { e.preventDefault(); setIsda(sis.chave, item, !sel); }}
                            style={{
                              fontSize: "12px", cursor: "pointer", padding: "3px 9px", borderRadius: "14px",
                              background: sel ? "var(--color-background-warning)" : "var(--color-background-secondary)",
                              border: `1px solid ${sel ? "var(--color-border-warning)" : "var(--color-border-tertiary)"}`,
                              color: sel ? "var(--color-text-warning)" : "var(--color-text-primary)", userSelect: "none",
                            }}>
                            {item}
                          </label>
                        );
                      })}
                    </div>
                    {marcados > 0 && (
                      <input
                        value={dadosSistema._obs || ""}
                        onChange={e => setIsdaObs(sis.chave, e.target.value)}
                        placeholder="Detalhes adicionais deste sistema (opcional)..."
                        style={{ fontSize: "12px" }}
                      />
                    )}
                  </div>
                );
              })}
            </div>
          );
        })()}
      </SectionCard>

      {examesSugeridos.length > 0 && (
        <SectionCard title={`Exames sugeridos por sintoma (${examesSugeridos.length})`} icon="ti-flask" defaultOpen={true}>
          <Alert type="info">Sugestões de exames mais custo-efetivos baseadas no sintoma-chave e tempo de evolução mencionados nas queixas.</Alert>
          {examesSugeridos.map((s, i) => (
            <div key={i} style={{ background: "var(--color-background-info)", border: "0.5px solid var(--color-border-info)", borderRadius: "8px", padding: "10px 14px", marginBottom: "8px" }}>
              <div style={{ fontWeight: 700, color: "var(--color-text-info)", fontSize: "13px" }}>{s.sintoma}</div>
              <div style={{ fontSize: "13px", marginTop: "4px" }}><strong>Sugestão:</strong> {s.exame}</div>
              <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginTop: "2px" }}>{s.motivo}</div>
            </div>
          ))}
        </SectionCard>
      )}

      {hipoteses.length > 0 && (
        <SectionCard title={`Apoio diagnóstico (${hipoteses.length} hipóteses identificadas)`} icon="ti-bulb" defaultOpen={true}>
          <Alert type="info">
            ⚠ Sugestões automáticas baseadas nas queixas, labs e comorbidades registradas. <strong>Não substituem o raciocínio clínico.</strong> Sempre considere o contexto completo do paciente.
          </Alert>
          <div style={{ display: "grid", gap: "8px" }}>
            {["Alta", "Moderada", "Baixa"].map(nivel => {
              const grupo = hipoteses.filter(h => h.prob === nivel);
              if (grupo.length === 0) return null;
              return (
                <div key={nivel}>
                  <div style={{ fontSize: "12px", fontWeight: 600, color: "var(--color-text-tertiary)", marginBottom: "4px", textTransform: "uppercase", letterSpacing: "0.5px" }}>
                    Probabilidade {nivel}
                  </div>
                  {grupo.map((h, i) => (
                    <div key={i} style={{ display: "flex", gap: "10px", alignItems: "flex-start", padding: "8px 12px", borderRadius: "8px", marginBottom: "4px", background: `var(--color-background-${h.cor})`, border: `0.5px solid var(--color-border-${h.cor})` }}>
                      <div style={{ flex: 1 }}>
                        <div style={{ fontWeight: 600, fontSize: "13px", color: `var(--color-text-${h.cor})` }}>{h.diag}</div>
                        <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginTop: "2px" }}>{h.motivo}</div>
                      </div>
                    </div>
                  ))}
                </div>
              );
            })}
          </div>
        </SectionCard>
      )}

      {(() => {
        const padroes = detectarPadroesMultissistemicos(consulta, patient);
        if (padroes.length === 0) return null;
        return (
          <SectionCard title="🧩 Raciocínio clínico assistido — padrões detectados" icon="ti-puzzle" defaultOpen={true}>
            <Alert type="info">Padrões multissistêmicos identificados a partir de queixas, comorbidades e labs registrados. Apoio ao raciocínio — não substitui avaliação clínica.</Alert>
            {padroes.map((p, i) => (
              <div key={i} style={{ background: "var(--color-background-warning)", border: "0.5px solid var(--color-border-warning)", borderRadius: "8px", padding: "12px 14px", marginBottom: "10px" }}>
                <div style={{ fontWeight: 700, color: "var(--color-text-warning)", marginBottom: "6px" }}>⚠ {p.titulo}</div>
                <div style={{ fontSize: "12px", marginBottom: "6px" }}>
                  <strong>Achados combinados:</strong> {p.achados.join(" + ")}
                </div>
                <div style={{ fontSize: "13px" }}>{p.sugestao}</div>
              </div>
            ))}
          </SectionCard>
        );
      })()}
    </div>
  );
}

function AgaTab({ consulta, updateConsulta, sexoPaciente, patient }) {
  const aga = consulta.aga || {};

  // Busca o valor de um campo (ex: aga.meem) na consulta anterior mais recente que o tenha preenchido,
  // para exibir "resultado prévio" ao lado da pontuação atual (MEEM, MoCA, PHQ-9 etc.)
  function buscarPontuacaoAnterior(campo) {
    const todasConsultas = (patient?.consultas || [])
      .filter(c => !c.deletedAt && c.id !== consulta.id)
      .sort((a, b) => new Date(b.data) - new Date(a.data));
    for (const c of todasConsultas) {
      const valor = (c.aga || {})[campo];
      if (valor !== undefined && valor !== "" && valor !== null) {
        return { valor, data: c.data };
      }
    }
    return null;
  }

  function PontuacaoAnterior({ campo, sufixo }) {
    const anterior = buscarPontuacaoAnterior(campo);
    if (!anterior) return null;
    return (
      <div style={{ fontSize: "12px", color: "var(--color-text-tertiary)", marginTop: "4px" }}>
        <i className="ti ti-history" aria-hidden="true"></i> Resultado anterior: <strong>{anterior.valor}{sufixo || ""}</strong> em {fmtDate(anterior.data)}
      </div>
    );
  }


  // Campos que são radio/toggle e devem ser deletados quando desmarcados
  const CAMPOS_RADIO_AGA = new Set([
    "marcha","dispositivo","quedas","fraturas","tce","visao","visaoLentes",
    "audicao","audicaoAparelho","incontinenciaUrinaria","incontinenciaFecal",
    "constipacao","perdaPeso","problemasDentarios","proteseDentaria",
    "apetite","disfagia","semQueixasCognitivas","semQueixasHumor","semQueixasSono",
    "tabagismo","etilismo","atividadeFisica","minicogRelogio","cdrGlobal",
    "npiImpactoCuidador","sarcfForca","sarcfCaminhada","sarcfLevantarCadeira",
    "sarcfEscadas","sarcfQuedas","mnaPerdaApetite","mnaPerdaPeso","mnaMobilidade",
    "mnaEstresse","mnaCognicao","perguntaSurpresa",
    "autopercepcaoSaude","solidao","sobrecargaCuidador",
    // FRAIL
    "fatigue","resistance","ambulation","illness","loss",
  ]);

  const set = (k, v) => updateConsulta(p => {
    const novaAga = { ...(p.aga || {}), [k]: v };
    // Só deleta a chave se for campo de radio/toggle E valor vazio
    if ((v === "" || v === null || v === undefined) && CAMPOS_RADIO_AGA.has(k)) {
      delete novaAga[k];
    }
    return { ...p, aga: novaAga };
  });

  // Escala numérica 0–10 (chips). Clicar de novo no valor marcado limpa o campo.
  const escala0a10 = (campo, valor) => (
    <div style={{ display: "flex", gap: "6px", flexWrap: "wrap" }}>
      {["0","1","2","3","4","5","6","7","8","9","10"].map(v => (
        <button
          key={v}
          type="button"
          onClick={() => set(campo, String(valor) === v ? "" : v)}
          style={{
            fontSize: "13px", minWidth: "36px", padding: "5px 10px", borderRadius: "14px",
            fontWeight: String(valor) === v ? 700 : 400,
            background: String(valor) === v ? "var(--color-background-info)" : "var(--color-background-secondary)",
            color: String(valor) === v ? "var(--color-text-info)" : "var(--color-text-primary)",
            border: `1px solid ${String(valor) === v ? "var(--color-border-info)" : "var(--color-border-tertiary)"}`,
          }}
        >
          {v}
        </button>
      ))}
    </div>
  );
  const temDadosZarit = !!aga.zaritTotal || Object.values(aga.zarit || {}).some(v => v !== undefined && v !== "");

  const AIVD_ITEMS = ["Telefone","Transporte","Compras","Preparar refeições","Tarefas domésticas","Trabalhos manuais","Lavar roupas","Medicações","Finanças"];
  const ABVD_ITEMS = ["Banho","Vestir-se","Higiene pessoal","Transferência","Continência","Alimentação"];
  const FRAIL_ITEMS = [
    { key: "fatigue", label: "Se sente cansado/fadigado na maior parte do tempo na última semana?" },
    { key: "resistance", label: "Tem dificuldade de subir um lance de escadas sozinho?" },
    { key: "ambulation", label: "Tem dificuldade para caminhar um quarteirão sozinho?" },
    { key: "illness", label: "Tem diagnóstico de 5 ou mais doenças (HAS, DM, CA, IC, DAC, DPOC, ASMA, OA, AVC)?" },
    { key: "loss", label: "Teve perda de peso não intencional nos últimos 6 meses (5%)?" },
  ];

  const aivdCount = AIVD_ITEMS.filter(it => aga.aivd && aga.aivd[it]).length;
  const abvdCount = ABVD_ITEMS.filter(it => aga.abvd && aga.abvd[it]).length;
  const frailCount = FRAIL_ITEMS.filter(it => aga.frail && aga.frail[it.key]).length;
  const frailClass = frailCount === 0 ? "Robusto" : frailCount <= 2 ? "Pré-frágil" : "Frágil";
  const frailColor = frailCount === 0 ? "success" : frailCount <= 2 ? "warning" : "danger";

  const imc = calcIMC(aga.peso, aga.altura);
  const imcLabel = imc
    ? (imc <= 22 ? "⚠ Baixo peso (≤ 22,0)" : imc < 27 ? "Eutrofia (> 22,0 e < 27,0)" : "⚠ Sobrepeso (≥ 27,0)")
    : null;

  // Diagnóstico de sarcopenia (item 3)
  const forcaNum = parseFloat(aga.testeForca);
  const circNum = parseFloat(aga.circPanturrilha);
  const alertaForca = aga.testeForca && !isNaN(forcaNum)
    ? (sexoPaciente === "M" ? forcaNum < 27 : forcaNum < 16) : false;
  const alertaCirc = aga.circPanturrilha && !isNaN(circNum) ? circNum < 31 : false;
  const alertaSarcopenia = alertaForca || alertaCirc;
  const phq9Num = parseInt(aga.phq9, 10);
  const phq9Positive = !isNaN(phq9Num) && phq9Num >= 10;

  const toggleAivd = (item) => set("aivd", { ...(aga.aivd || {}), [item]: !(aga.aivd || {})[item] });
  const toggleAbvd = (item) => set("abvd", { ...(aga.abvd || {}), [item]: !(aga.abvd || {})[item] });
  const toggleFrail = (key) => set("frail", { ...(aga.frail || {}), [key]: !(aga.frail || {})[key] });

  return (
    <div>
      <SectionCard title="Funcionalidade" icon="ti-walk">
        <Field label={`AIVD (Lawton) — independente em ${aivdCount}/9`}>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: "4px" }}>
            {AIVD_ITEMS.map(item => (
              <label key={item} style={{ display: "flex", alignItems: "center", gap: "6px", fontSize: "13px" }}>
                <input type="checkbox" checked={!!(aga.aivd && aga.aivd[item])} onChange={() => toggleAivd(item)} />{item}
              </label>
            ))}
          </div>
          {aivdCount < 9 && (
            <Field label="Justificativa para perda de AIVD">
              <textarea rows={2} value={aga.aivdJustificativa || ""} onChange={e => set("aivdJustificativa", e.target.value)} placeholder="Ex: não faz compras por não sair de casa, não lida com finanças por demência..." />
            </Field>
          )}
        </Field>
        <Field label={`ABVD (Katz) — independente em ${abvdCount}/6`}>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))", gap: "4px" }}>
            {ABVD_ITEMS.map(item => (
              <label key={item} style={{ display: "flex", alignItems: "center", gap: "6px", fontSize: "13px" }}>
                <input type="checkbox" checked={!!(aga.abvd && aga.abvd[item])} onChange={() => toggleAbvd(item)} />{item}
              </label>
            ))}
          </div>
          {abvdCount < 6 && (
            <Field label="Justificativa para perda de ABVD">
              <textarea rows={2} value={aga.abvdJustificativa || ""} onChange={e => set("abvdJustificativa", e.target.value)} placeholder="Ex: dependente para banho por artrose grave, necessita auxílio para transferência por fraqueza..." />
            </Field>
          )}
        </Field>
      </SectionCard>

      <SectionCard title="Mobilidade" icon="ti-wheelchair">
        <Field label="Marcha"><RadioGroup name="marcha" value={aga.marcha} onChange={v => set("marcha", v)} options={[{value:"preservada",label:"Preservada"},{value:"lentificada",label:"Lentificada"},{value:"auxilio",label:"Com auxílio"}]} /></Field>
        {aga.marcha === "auxilio" && (
          <Field label="Detalhes do auxílio na marcha">
            <input value={aga.marchaAuxilioDescricao || ""} onChange={e => set("marchaAuxilioDescricao", e.target.value)} placeholder="Ex: auxílio de acompanhante, apoio unilateral, uso de bengala canadense..." />
          </Field>
        )}
        <Field label="Dispositivo"><RadioGroup name="disp" value={aga.dispositivo} onChange={v => set("dispositivo", v)} options={[{value:"nenhum",label:"Nenhum"},{value:"bengala",label:"Bengala"},{value:"andador",label:"Andador"},{value:"cadeira",label:"Cadeira de rodas"}]} /></Field>
        <Field label="Queda no último ano">
          <RadioGroup name="quedas" value={aga.quedas} onChange={v => set("quedas", v)} options={[{value:"nao",label:"Não"},{value:"sim",label:"Sim"}]} />
        </Field>
        {aga.quedas === "sim" && (<>
          <Field label="Número de quedas"><input value={aga.quedasNum || ""} onChange={e => set("quedasNum", e.target.value)} style={{ maxWidth: "100px" }} /></Field>
          <Field label="Descrição da queda (circunstância, local, mecanismo, consequências)">
            <textarea rows={2} value={aga.quedasDescricao || ""} onChange={e => set("quedasDescricao", e.target.value)} />
          </Field>
          <Row>
            <div>
              <Field label="Fratura associada">
                <RadioGroup name="fraturas" value={aga.fraturas} onChange={v => set("fraturas", v)} options={[{value:"nao",label:"Não"},{value:"sim",label:"Sim"}]} />
              </Field>
              {aga.fraturas === "sim" && (
                <Field label="Descreva a fratura"><textarea rows={2} value={aga.fraturasDescricao || ""} onChange={e => set("fraturasDescricao", e.target.value)} placeholder="ex: fratura de fêmur proximal, tratamento cirúrgico..." /></Field>
              )}
            </div>
            <div>
              <Field label="TCE associado">
                <RadioGroup name="tce" value={aga.tce} onChange={v => set("tce", v)} options={[{value:"nao",label:"Não"},{value:"sim",label:"Sim"}]} />
              </Field>
              {aga.tce === "sim" && (
                <Field label="Descreva o TCE"><textarea rows={2} value={aga.tceDescricao || ""} onChange={e => set("tceDescricao", e.target.value)} placeholder="ex: perda de consciência, hematoma subdural..." /></Field>
              )}
            </div>
          </Row>
        </>)}
      </SectionCard>

      <SectionCard title="Fragilidade (FRAIL)" icon="ti-heart-rate-monitor">
        <p style={{ fontSize: "12px", color: "var(--color-text-tertiary)", marginTop: 0 }}>Resposta "Sim" = 1 ponto em cada item</p>
        <div style={{ display: "grid", gap: "8px", marginBottom: "10px" }}>
          {FRAIL_ITEMS.map(it => (
            <label key={it.key} style={{ display: "flex", alignItems: "flex-start", gap: "8px", fontSize: "14px", cursor: "pointer" }}>
              <input type="checkbox" checked={!!(aga.frail && aga.frail[it.key])} onChange={() => toggleFrail(it.key)} style={{ marginTop: "3px", flexShrink: 0 }} />
              <span>{it.label}</span>
            </label>
          ))}
        </div>
        <Pill color={frailColor}>{frailClass} ({frailCount}/5 critérios)</Pill>
      </SectionCard>

      <SectionCard title="Cognição" icon="ti-brain">
        <Field label="">
          <label style={{ display: "flex", alignItems: "center", gap: "8px", fontSize: "14px", cursor: "pointer" }}>
            <input type="checkbox" checked={!!aga.semQueixasCognitivas} onChange={e => set("semQueixasCognitivas", e.target.checked)} />
            Sem queixas cognitivas
          </label>
        </Field>
        {!aga.semQueixasCognitivas && (
          <>
            <Field label="Descrição da queixa cognitiva"><textarea rows={2} value={aga.queixasCognitivasDescricao || ""} onChange={e => set("queixasCognitivasDescricao", e.target.value)} placeholder="ex: esquecimento de compromissos, dificuldade para encontrar palavras..." /></Field>

            <SectionCard title="📋 Domínios cognitivos — guia de avaliação por sistemas" icon="ti-table" defaultOpen={false}>
              <p style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginTop: 0, marginBottom: "10px" }}>
                Referência rápida para exame cognitivo à beira do leito, complementar às escalas estruturadas (MEEM, MoCA, Mini-Cog).
              </p>
              <div style={{ overflowX: "auto" }}>
                <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "12px" }}>
                  <thead>
                    <tr style={{ borderBottom: "2px solid var(--color-border-tertiary)" }}>
                      <th style={{ textAlign: "left", padding: "6px 8px", fontWeight: 700 }}>Domínio</th>
                      <th style={{ textAlign: "left", padding: "6px 8px", fontWeight: 700 }}>Perguntas/tarefas sugeridas</th>
                    </tr>
                  </thead>
                  <tbody>
                    {[
                      { dominio: "Atenção", perguntas: "Soletrar \"MUNDO\" de trás para frente; subtrair 7 seriadamente de 100; repetir dígitos em ordem direta e inversa." },
                      { dominio: "Memória recente", perguntas: "Registrar 3 palavras não relacionadas e pedir para repetir após 5 minutos de distração; perguntar o que comeu no café da manhã." },
                      { dominio: "Memória remota", perguntas: "Perguntar data de nascimento, nome de escola, eventos históricos marcantes vividos, nome de familiares próximos." },
                      { dominio: "Linguagem", perguntas: "Nomear objetos comuns (relógio, caneta); repetir frase complexa; fluência verbal (nomear animais em 1 minuto); compreensão de comando simples." },
                      { dominio: "Orientação temporal", perguntas: "Dia da semana, data, mês, ano, estação do ano." },
                      { dominio: "Orientação espacial", perguntas: "Local atual (cidade, bairro, hospital/consultório), andar, país." },
                      { dominio: "Praxias", perguntas: "Desenhar o relógio (teste do relógio); copiar figura geométrica (pentágonos entrelaçados); pantomima de uso de objeto (\"mostre como escova os dentes\")." },
                      { dominio: "Função executiva", perguntas: "Trail Making (ligar números e letras alternadamente); fluência verbal por categoria; interpretação de provérbio/semelhanças; sequência de Luria (mão)." },
                      { dominio: "Gnosia", perguntas: "Reconhecimento de objetos pelo tato (estereognosia); reconhecimento de faces familiares; identificar partes do corpo (autotopagnosia)." },
                    ].map((row, i) => (
                      <tr key={i} style={{ borderBottom: "1px solid var(--color-border-tertiary)" }}>
                        <td style={{ padding: "6px 8px", fontWeight: 600, verticalAlign: "top", whiteSpace: "nowrap" }}>{row.dominio}</td>
                        <td style={{ padding: "6px 8px", color: "var(--color-text-secondary)" }}>{row.perguntas}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </SectionCard>

            {/* MEEM estruturado */}
            <SectionCard title="MEEM — Mini Exame do Estado Mental" icon="ti-clipboard-list" defaultOpen={false}>
              {(() => {
                const escolaridade = patient?.ident?.escolaridade || "";
                const anosEscol = anosEscolaridade(escolaridade);
                const itens = [
                  { key: "meemOrientacaoTempo", label: "Orientação no tempo (ano, estação, mês, dia, dia da semana)", max: 5 },
                  { key: "meemOrientacaoEspaco", label: "Orientação no espaço (país, estado, cidade, local, andar)", max: 5 },
                  { key: "meemRegistro", label: "Registro (repetir 3 palavras)", max: 3 },
                  { key: "meemAtencao", label: "Atenção e cálculo (serial 7s ou soletrar MUNDO)", max: 5 },
                  { key: "meemEvocacao", label: "Evocação (recordar 3 palavras)", max: 3 },
                  { key: "meemLinguagemNomeacao", label: "Nomeação (relógio e caneta)", max: 2 },
                  { key: "meemLinguagemRepetir", label: "Repetição ('Nem aqui, nem ali, nem lá')", max: 1 },
                  { key: "meemLinguagemComando", label: "Comando de 3 etapas", max: 3 },
                  { key: "meemLinguagemLer", label: "Leitura ('Feche os olhos')", max: 1 },
                  { key: "meemLinguagemEscrever", label: "Escrever uma frase", max: 1 },
                  { key: "meemCopia", label: "Cópia do pentágono", max: 1 },
                ];
                const total = itens.reduce((s, it) => s + (parseInt(aga[it.key]) || 0), 0);
                const maxTotal = 30;
                // Pontos de corte por escolaridade (Bertolucci et al.)
                const cutoff = cutoffMEEM(anosEscol);
                const alterado = total < cutoff;
                return (
                  <div>
                    {itens.map(it => (
                      <div key={it.key} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "6px", gap: "8px" }}>
                        <span style={{ fontSize: "13px", flex: 1 }}>{it.label}</span>
                        <div style={{ display: "flex", alignItems: "center", gap: "4px" }}>
                          <input type="number" min="0" max={it.max} value={aga[it.key] ?? ""} onChange={e => set(it.key, e.target.value)} style={{ width: "52px", textAlign: "center" }} />
                          <span style={{ fontSize: "12px", color: "var(--color-text-tertiary)" }}>/{it.max}</span>
                        </div>
                      </div>
                    ))}
                    <div style={{ marginTop: "10px", padding: "10px", background: alterado ? "var(--color-background-warning)" : "var(--color-background-success)", borderRadius: "8px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                      <span style={{ fontWeight: 700, color: alterado ? "var(--color-text-warning)" : "var(--color-text-success)" }}>
                        MEEM Total: {total}/{maxTotal} {alterado ? "⚠ Abaixo do ponto de corte" : "✓ Dentro do esperado"}
                      </span>
                      <span style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>Ponto de corte: {cutoff} {escolaridade ? `(${escolaridade}, ~${anosEscol} anos)` : "(escolaridade não informada — usando padrão)"}</span>
                    </div>
                    <PontuacaoAnterior campo="meem" sufixo="/30" />
                    {total !== (parseInt(aga.meem) || 0) && (
                      <button onClick={() => set("meem", String(total))} style={{ marginTop: "6px", fontSize: "12px" }}>
                        Salvar pontuação ({total}) no campo MEEM
                      </button>
                    )}
                  </div>
                );
              })()}
            </SectionCard>

            {/* Mini-Cog estruturado */}
            <SectionCard title="Mini-Cog" icon="ti-clock" defaultOpen={false}>
              {(() => {
                const evocacao = parseInt(aga.minicogEvocacao) || 0;
                const relogio = parseInt(aga.minicogRelogio) || 0; // 0=anormal, 1=normal
                let resultado = "";
                if (evocacao === 3) resultado = "Normal (baixo risco de demência)";
                else if (evocacao === 0) resultado = "Alterado (alta suspeita de demência)";
                else if (evocacao <= 2 && relogio === 1) resultado = "Normal (baixo risco)";
                else if (evocacao <= 2 && relogio === 0) resultado = "Alterado (suspeita de demência)";
                const alterado = resultado.includes("Alterado");
                return (
                  <div>
                    <Field label="Evocação das 3 palavras (0–3)">
                      <input type="number" min="0" max="3" value={aga.minicogEvocacao ?? ""} onChange={e => set("minicogEvocacao", e.target.value)} style={{ maxWidth: "80px" }} />
                    </Field>
                    <Field label="Desenho do relógio">
                      <select value={aga.minicogRelogio ?? ""} onChange={e => set("minicogRelogio", e.target.value)}>
                        <option value="">Selecione...</option>
                        <option value="1">Normal (ponteiros e números corretos)</option>
                        <option value="0">Anormal</option>
                      </select>
                    </Field>
                    {resultado && (
                      <Alert type={alterado ? "warning" : "success"}>{resultado}</Alert>
                    )}
                    {resultado && parseInt(aga.minicogEvocacao) !== undefined && (
                      <button onClick={() => set("minicog", alterado ? "Alterado" : "Normal")} style={{ fontSize: "12px" }}>
                        Salvar resultado no campo Mini-Cog
                      </button>
                    )}
                  </div>
                );
              })()}
            </SectionCard>

            {/* MoCA */}
            <SectionCard title="MoCA — Montreal Cognitive Assessment" icon="ti-brain" defaultOpen={false}>
              {(() => {
                const itensMoca = [
                  { key: "mocaVisuoespacial", label: "Visuoespacial/Executivo (trilha, cubo, relógio)", max: 5 },
                  { key: "mocaNomeacao", label: "Nomeação (leão, rinoceronte, camelo)", max: 3 },
                  { key: "mocaMemoria", label: "Memória (evocação das 5 palavras)", max: 5 },
                  { key: "mocaAtencao", label: "Atenção (dígitos, vigilância, serial 7)", max: 6 },
                  { key: "mocaLinguagem", label: "Linguagem (frases, fluência verbal)", max: 3 },
                  { key: "mocaAbstracao", label: "Abstração (semelhanças)", max: 2 },
                  { key: "mocaEvocacao", label: "Evocação tardia (5 palavras)", max: 5 },
                  { key: "mocaOrientacao", label: "Orientação (data, mês, ano, dia, local, cidade)", max: 6 },
                ];
                const total = itensMoca.reduce((s, it) => s + (parseInt(aga[it.key]) || 0), 0);
                // +1 ponto se escolaridade ≤ 12 anos (correção padrão do MoCA)
                const escolaridadeMoca = patient?.ident?.escolaridade || "";
                const anosEscolMoca = anosEscolaridade(escolaridadeMoca);
                const bonus = (anosEscolMoca === null || anosEscolMoca <= 12) ? 1 : 0;
                const totalCorrigido = Math.min(total + bonus, 30);
                const alterado = totalCorrigido < 26;
                return (
                  <div>
                    {itensMoca.map(it => (
                      <div key={it.key} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "6px", gap: "8px" }}>
                        <span style={{ fontSize: "13px", flex: 1 }}>{it.label}</span>
                        <div style={{ display: "flex", alignItems: "center", gap: "4px" }}>
                          <input type="number" min="0" max={it.max} value={aga[it.key] ?? ""} onChange={e => set(it.key, e.target.value)} style={{ width: "52px", textAlign: "center" }} />
                          <span style={{ fontSize: "12px", color: "var(--color-text-tertiary)" }}>/{it.max}</span>
                        </div>
                      </div>
                    ))}
                    <div style={{ marginTop: "10px", padding: "10px", background: alterado ? "var(--color-background-warning)" : "var(--color-background-success)", borderRadius: "8px" }}>
                      <div style={{ fontWeight: 700, color: alterado ? "var(--color-text-warning)" : "var(--color-text-success)" }}>
                        MoCA: {total} {bonus ? `+1 (escolaridade) = ${totalCorrigido}` : ""}/30 {alterado ? "⚠ Abaixo de 26 — rastreio positivo" : "✓ Normal (≥ 26)"}
                      </div>
                    </div>
                    <PontuacaoAnterior campo="moca" sufixo="/30" />
                    {totalCorrigido !== (parseInt(aga.moca) || 0) && (
                      <button onClick={() => set("moca", String(totalCorrigido))} style={{ marginTop: "6px", fontSize: "12px" }}>
                        Salvar pontuação ({totalCorrigido}) no campo MoCA
                      </button>
                    )}
                  </div>
                );
              })()}
            </SectionCard>

            {/* CDR */}
            {temDiagnosticoDemencia(consulta) && (
              <>
              <SectionCard title="CDR — Clinical Dementia Rating" icon="ti-chart-line" defaultOpen={false}>
                {(() => {
                  const dominios = [
                    {
                      key: "cdrMemoria", label: "Memória",
                      opts: [
                        { value: "0", label: "0 — Sem perda de memória ou esquecimento leve inconsistente" },
                        { value: "0.5", label: "0,5 — Esquecimento leve consistente; lembrança parcial de eventos" },
                        { value: "1", label: "1 — Perda moderada, mais acentuada para fatos recentes; interfere em atividades" },
                        { value: "2", label: "2 — Perda grave; só retém material muito aprendido; esquece rapidamente" },
                        { value: "3", label: "3 — Perda grave; apenas fragmentos de memória" },
                      ]
                    },
                    {
                      key: "cdrOrientacao", label: "Orientação",
                      opts: [
                        { value: "0", label: "0 — Totalmente orientado" },
                        { value: "0.5", label: "0,5 — Dificuldade leve com relações temporais" },
                        { value: "1", label: "1 — Dificuldade moderada com tempo; orientado no exame, mas pode se perder em locais" },
                        { value: "2", label: "2 — Dificuldade grave com tempo; geralmente desorientado no tempo, frequentemente no local" },
                        { value: "3", label: "3 — Orientado apenas para pessoa" },
                      ]
                    },
                    {
                      key: "cdrJulgamento", label: "Julgamento e resolução de problemas",
                      opts: [
                        { value: "0", label: "0 — Resolve bem problemas do dia a dia; julgamento bom" },
                        { value: "0.5", label: "0,5 — Dificuldade leve com problemas complexos" },
                        { value: "1", label: "1 — Dificuldade moderada; julgamento social geralmente mantido" },
                        { value: "2", label: "2 — Dificuldade grave; julgamento social comprometido" },
                        { value: "3", label: "3 — Incapaz de julgar ou resolver problemas" },
                      ]
                    },
                    {
                      key: "cdrComunidade", label: "Atividades na comunidade",
                      opts: [
                        { value: "0", label: "0 — Função independente no nível habitual (trabalho, compras, finanças)" },
                        { value: "0.5", label: "0,5 — Dificuldade leve nessas atividades" },
                        { value: "1", label: "1 — Incapaz de funcionar independentemente, mas ainda pode participar de algumas atividades" },
                        { value: "2", label: "2 — Nenhuma pretensão de função independente fora de casa" },
                        { value: "3", label: "3 — Nenhuma pretensão de função independente fora de casa" },
                      ]
                    },
                    {
                      key: "cdrLar", label: "Lar e hobbies",
                      opts: [
                        { value: "0", label: "0 — Vida em casa, hobbies e interesses intelectuais bem mantidos" },
                        { value: "0.5", label: "0,5 — Vida em casa, hobbies levemente prejudicados" },
                        { value: "1", label: "1 — Prejuízo leve mas definido na função em casa; hobbies mais complexos abandonados" },
                        { value: "2", label: "2 — Apenas tarefas simples preservadas; interesses muito restritos" },
                        { value: "3", label: "3 — Nenhuma função significativa em casa" },
                      ]
                    },
                    {
                      key: "cdrCuidado", label: "Cuidados pessoais",
                      opts: [
                        { value: "0", label: "0 — Totalmente capaz de autocuidado" },
                        { value: "1", label: "1 — Necessita de estímulo ocasional" },
                        { value: "2", label: "2 — Necessita de ajuda para se vestir, higiene, cuidar de pertences" },
                        { value: "3", label: "3 — Necessita de muita ajuda para cuidado pessoal; frequentemente incontinente" },
                      ]
                    },
                  ];
                  const optsGlobal = [
                    { value: "0", label: "0 — Normal" },
                    { value: "0.5", label: "0,5 — Questionável (CCL)" },
                    { value: "1", label: "1 — Demência leve" },
                    { value: "2", label: "2 — Demência moderada" },
                    { value: "3", label: "3 — Demência grave" },
                  ];
                  const cdrGlobal = aga.cdrGlobal || "";
                  return (
                    <div>
                      <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginBottom: "10px" }}>
                        Escala original de Hughes et al. (1982) — cada domínio tem descrição comportamental específica. Selecione a opção mais compatível com o quadro atual do paciente.
                      </div>
                      {dominios.map(d => (
                        <Field key={d.key} label={d.label}>
                          <select value={aga[d.key] || ""} onChange={e => set(d.key, e.target.value)}>
                            <option value="">Selecione...</option>
                            {d.opts.map(o => <option key={o.value} value={o.value}>{o.label}</option>)}
                          </select>
                        </Field>
                      ))}
                      <Field label="CDR Global (julgamento clínico final)" hint="Ponderado principalmente por memória, com ajuste pelos demais domínios (algoritmo de Hughes)">
                        <select value={cdrGlobal} onChange={e => set("cdrGlobal", e.target.value)}>
                          <option value="">Selecione...</option>
                          {optsGlobal.map(o => <option key={o.value} value={o.value}>{o.label}</option>)}
                        </select>
                      </Field>
                      {cdrGlobal && (
                        <Alert type={cdrGlobal === "0" ? "success" : cdrGlobal === "0.5" ? "info" : cdrGlobal === "1" ? "warning" : "danger"}>
                          CDR {cdrGlobal}: {cdrGlobal === "0" ? "Sem demência" : cdrGlobal === "0.5" ? "Comprometimento cognitivo leve / Questionável" : cdrGlobal === "1" ? "Demência leve" : cdrGlobal === "2" ? "Demência moderada" : "Demência grave"}
                        </Alert>
                      )}
                    </div>
                  );
                })()}
              </SectionCard>

              {/* FAST — Functional Assessment Staging Tool */}
              <SectionCard title="FAST — Estadiamento Funcional da Demência" icon="ti-stairs" defaultOpen={false}>
                {(() => {
                  const ESTAGIOS_FAST = [
                    { value: "1", label: "1 — Sem dificuldades, objetivas ou subjetivas" },
                    { value: "2", label: "2 — Queixa subjetiva de esquecimento (ex: onde colocou objetos); sem prejuízo funcional evidente" },
                    { value: "3", label: "3 — Dificuldade em tarefas ocupacionais complexas, percebida por colegas; dificuldade para viajar a locais novos" },
                    { value: "4", label: "4 — Dificuldade em tarefas complexas do dia a dia (planejar jantar para visitas, lidar com finanças, fazer compras) — demência leve" },
                    { value: "5", label: "5 — Necessita de ajuda para escolher roupa adequada à ocasião/clima; pode precisar de estímulo para tomar banho — demência moderada" },
                    { value: "6a", label: "6a — Veste-se incorretamente sem assistência/estímulo (ex: veste roupas na ordem errada)" },
                    { value: "6b", label: "6b — Incapaz de tomar banho corretamente sem assistência (ex: temperatura da água incorreta)" },
                    { value: "6c", label: "6c — Incapaz de lidar com mecânica do banheiro (descarga, limpeza, papel higiênico) sem assistência" },
                    { value: "6d", label: "6d — Incontinência urinária (ocasional ou mais frequente)" },
                    { value: "6e", label: "6e — Incontinência fecal (ocasional ou mais frequente) — demência moderadamente grave" },
                    { value: "7a", label: "7a — Capacidade de fala limitada a cerca de 6 palavras inteligíveis ou menos no dia" },
                    { value: "7b", label: "7b — Capacidade de fala limitada a uma única palavra inteligível em um dia típico" },
                    { value: "7c", label: "7c — Perda da capacidade de deambular (não anda sem assistência pessoal)" },
                    { value: "7d", label: "7d — Incapaz de sentar-se sem assistência" },
                    { value: "7e", label: "7e — Incapaz de sorrir" },
                    { value: "7f", label: "7f — Incapaz de sustentar a cabeça ereta — demência muito grave" },
                  ];
                  const fastAtual = aga.fastEstagio || "";
                  const grupoAtual = ESTAGIOS_FAST.find(e => e.value === fastAtual);
                  const numero = fastAtual ? parseInt(fastAtual) : null;
                  const elegivelPaliativo = fastAtual && ["7a","7b","7c","7d","7e","7f"].includes(fastAtual);
                  return (
                    <div>
                      <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginBottom: "10px" }}>
                        Reisberg (1988) — mede o declínio funcional progressivo na Doença de Alzheimer, especialmente útil nos estágios avançados (7) para decisões de cuidados paliativos e elegibilidade para hospice.
                      </div>
                      <Field label="Estágio FAST atual">
                        <select value={fastAtual} onChange={e => set("fastEstagio", e.target.value)}>
                          <option value="">Selecione...</option>
                          {ESTAGIOS_FAST.map(e => <option key={e.value} value={e.value}>{e.label}</option>)}
                        </select>
                      </Field>
                      {fastAtual && (
                        <Alert type={numero <= 3 ? "success" : numero <= 5 ? "info" : numero === 6 ? "warning" : "danger"}>
                          FAST {fastAtual} — {numero <= 3 ? "Envelhecimento normal / Comprometimento muito leve" : numero === 4 ? "Demência leve" : numero === 5 ? "Demência moderada" : numero === 6 ? "Demência moderadamente grave" : "Demência muito grave"}
                          {elegivelPaliativo && (
                            <div style={{ marginTop: "6px", fontWeight: 700 }}>
                              ⚕ FAST ≥ 7a: critério funcional compatível com elegibilidade para cuidados paliativos/hospice (junto a outros critérios clínicos, ex: complicações no último ano — pneumonia aspirativa, ITU de repetição, sepse, úlceras de pressão estágio 3-4, perda ponderal significativa).
                            </div>
                          )}
                        </Alert>
                      )}
                    </div>
                  );
                })()}
              </SectionCard>
              </>
            )}

        {/* NPI — se demência na lista de problemas OU queixa cognitiva presente nesta consulta */}
        {(temDiagnosticoDemencia(consulta) || !aga.semQueixasCognitivas) && (
          <SectionCard title="NPI — Inventário Neuropsiquiátrico (simplificado)" icon="ti-brain" defaultOpen={false}>
            {(() => {
              const NPI_SINTOMAS = [
                { key: "npiDelirios", label: "Delírios (crenças falsas fixas)" },
                { key: "npiAlucinacoes", label: "Alucinações (visuais, auditivas)" },
                { key: "npiAgitacao", label: "Agitação / Agressividade" },
                { key: "npiDepressao", label: "Depressão / Disforia" },
                { key: "npiAnsiedade", label: "Ansiedade" },
                { key: "npiEuforia", label: "Euforia / Elação" },
                { key: "npiApatia", label: "Apatia / Indiferença" },
                { key: "npiDesinibicao", label: "Desinibição" },
                { key: "npiIrritabilidade", label: "Irritabilidade / Labilidade emocional" },
                { key: "npiMotor", label: "Comportamento motor aberrante (agitação motora)" },
                { key: "npiSono", label: "Distúrbios do sono e comportamento noturno" },
                { key: "npiApetite", label: "Distúrbios do apetite e alimentação" },
              ];
              const presentes = NPI_SINTOMAS.filter(s => aga[s.key] === "sim");
              return (
                <div>
                  <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "10px" }}>
                    Marque os sintomas neuropsiquiátricos presentes no último mês. Para cada sintoma presente, descreva a intensidade e o impacto no campo de observações.
                  </div>
                  <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(240px, 1fr))", gap: "6px", marginBottom: "12px" }}>
                    {NPI_SINTOMAS.map(s => (
                      <label key={s.key} style={{ display: "flex", alignItems: "center", gap: "8px", fontSize: "13px", cursor: "pointer", padding: "6px 8px", borderRadius: "6px", background: aga[s.key] === "sim" ? "var(--color-background-warning)" : "var(--color-background-secondary)" }}>
                        <input type="checkbox" checked={aga[s.key] === "sim"} onChange={e => set(s.key, e.target.checked ? "sim" : "nao")} />
                        {s.label}
                      </label>
                    ))}
                  </div>
                  {presentes.length > 0 && (
                    <Alert type="warning">
                      {presentes.length} sintoma(s) neuropsiquiátrico(s) presente(s): {presentes.map(s => s.label).join(", ")}
                    </Alert>
                  )}
                  <Field label="Observações / Intensidade dos sintomas">
                    <textarea rows={3} value={aga.npiObservacoes || ""} onChange={e => set("npiObservacoes", e.target.value)} placeholder="Ex: agitação vespertina, alucinações visuais noturnas, recusa alimentar..." />
                  </Field>
                  <Field label="Impacto no cuidador">
                    <select value={aga.npiImpactoCuidador || ""} onChange={e => set("npiImpactoCuidador", e.target.value)}>
                      <option value="">Selecione...</option>
                      <option value="0">Sem impacto</option>
                      <option value="1">Mínimo</option>
                      <option value="2">Leve</option>
                      <option value="3">Moderado</option>
                      <option value="4">Grave</option>
                      <option value="5">Extremo</option>
                    </select>
                  </Field>
                </div>
              );
            })()}
          </SectionCard>
        )}
          </>
        )}
      </SectionCard>

      <SectionCard title="Humor" icon="ti-mood-sad">
        <Field label="">
          <label style={{ display: "flex", alignItems: "center", gap: "8px", fontSize: "14px", cursor: "pointer" }}>
            <input type="checkbox" checked={!!aga.semQueixasHumor} onChange={e => set("semQueixasHumor", e.target.checked)} />
            Sem queixas de humor
          </label>
        </Field>
        {!aga.semQueixasHumor && (
          <>
            <Field label="Descrição da queixa de humor">
              <textarea rows={2} value={aga.queixasHumorDescricao || ""} onChange={e => set("queixasHumorDescricao", e.target.value)} placeholder="ex: tristeza, anedonia, irritabilidade..." />
              <ChipsSugestao
                valor={aga.queixasHumorDescricao}
                onChange={v => set("queixasHumorDescricao", v)}
                opcoes={["Tristeza", "Anedonia", "Ansiedade", "Irritabilidade", "Agitação", "Apatia", "Alucinações", "Delírios", "Ideação suicida", "Alterações comportamentais", "Déficit de concentração"]}
              />
            </Field>

            {/* PHQ-9 estruturado */}
            <SectionCard title="PHQ-9 — Questionário de Saúde do Paciente" icon="ti-clipboard-list" defaultOpen={false}>
              {(() => {
                const PHQ9_QUESTOES = [
                  { key: "phq9Q1", texto: "1. Pouco interesse ou prazer em fazer as coisas" },
                  { key: "phq9Q2", texto: "2. Sentir-se para baixo, deprimido(a) ou sem esperança" },
                  { key: "phq9Q3", texto: "3. Dificuldade para pegar no sono, continuar dormindo ou dormir demais" },
                  { key: "phq9Q4", texto: "4. Sentir-se cansado(a) ou com pouca energia" },
                  { key: "phq9Q5", texto: "5. Falta de apetite ou comer demais" },
                  { key: "phq9Q6", texto: "6. Sentir-se mal consigo mesmo(a) — ou achar que é um fracasso ou decepcionou-se ou à família" },
                  { key: "phq9Q7", texto: "7. Dificuldade de concentração (ex: ler o jornal, ver televisão)" },
                  { key: "phq9Q8", texto: "8. Lentidão para se movimentar/falar (a ponto de outros notarem), ou agitação/inquietação" },
                  { key: "phq9Q9", texto: "9. Pensamentos de que seria melhor estar morto(a) ou de se machucar de alguma forma" },
                ];
                const OPCOES = [
                  { value: "0", label: "Nenhum dia" },
                  { value: "1", label: "Vários dias" },
                  { value: "2", label: "Mais da metade dos dias" },
                  { value: "3", label: "Quase todos os dias" },
                ];
                const pontos = PHQ9_QUESTOES.reduce((s, q) => s + (parseInt(aga[q.key]) || 0), 0);
                const respondidas = PHQ9_QUESTOES.filter(q => aga[q.key] !== undefined && aga[q.key] !== "").length;
                const item9Positivo = parseInt(aga.phq9Q9) > 0;
                const nivel = pontos <= 4 ? "Mínima/ausente" : pontos <= 9 ? "Leve" : pontos <= 14 ? "Moderada" : pontos <= 19 ? "Moderadamente grave" : "Grave";
                const corNivel = pontos <= 4 ? "success" : pontos <= 9 ? "info" : pontos <= 14 ? "warning" : "danger";
                return (
                  <div>
                    <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "10px" }}>
                      Nas últimas 2 semanas, com que frequência você foi incomodado(a) por algum dos problemas abaixo?
                    </div>
                    {PHQ9_QUESTOES.map(q => (
                      <div key={q.key} style={{ marginBottom: "10px", padding: "8px 0", borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
                        <div style={{ fontSize: "13px", marginBottom: "6px" }}>{q.texto}</div>
                        <div style={{ display: "flex", gap: "6px", flexWrap: "wrap" }}>
                          {OPCOES.map(opt => {
                            const sel = aga[q.key] === opt.value;
                            return (
                              <label key={opt.value} onClick={e => {
                                e.preventDefault();
                                if (sel) {
                                  updateConsulta(p => {
                                    const novaAga = { ...(p.aga || {}) };
                                    delete novaAga[q.key];
                                    return { ...p, aga: novaAga };
                                  });
                                } else {
                                  set(q.key, opt.value);
                                }
                              }}
                                style={{ display: "flex", alignItems: "center", gap: "4px", fontSize: "12px", cursor: "pointer",
                                  padding: "3px 10px", borderRadius: "16px",
                                  background: sel ? "var(--color-background-info)" : "var(--color-background-secondary)",
                                  border: `1px solid ${sel ? "var(--color-border-info)" : "var(--color-border-tertiary)"}`,
                                  color: sel ? "var(--color-text-info)" : "var(--color-text-primary)", userSelect: "none" }}>
                                {opt.label} ({opt.value})
                              </label>
                            );
                          })}
                        </div>
                      </div>
                    ))}
                    {respondidas > 0 && (
                      <div style={{ marginTop: "12px", padding: "10px 14px", background: `var(--color-background-${corNivel})`, borderRadius: "8px" }}>
                        <div style={{ fontWeight: 700, color: `var(--color-text-${corNivel})` }}>
                          PHQ-9: {pontos}/27 — Depressão {nivel}
                          {respondidas < 9 && <span style={{ fontWeight: 400, fontSize: "12px" }}> ({respondidas}/9 respondidas)</span>}
                        </div>
                        {item9Positivo && (
                          <div style={{ fontSize: "12px", marginTop: "6px", fontWeight: 700, color: "var(--color-text-danger)" }}>
                            ⚠ Item 9 positivo — pensamentos de morte ou autolesão relatados. Avaliar risco de suicídio imediatamente e considerar encaminhamento urgente à saúde mental.
                          </div>
                        )}
                      </div>
                    )}
                    <PontuacaoAnterior campo="phq9" sufixo="/27" />
                    {pontos !== (parseInt(aga.phq9) || 0) && respondidas === 9 && (
                      <button onClick={() => set("phq9", String(pontos))} style={{ marginTop: "8px", fontSize: "12px" }}>
                        Salvar pontuação ({pontos}) no campo PHQ-9
                      </button>
                    )}
                  </div>
                );
              })()}
            </SectionCard>

{phq9Positive && <Alert type="warning">PHQ-9 = {phq9Num}: rastreio positivo para sintomas depressivos (≥10 pontos). Considerar avaliação complementar.</Alert>}
          </>
        )}
      </SectionCard>

      <SectionCard title="Cuidador" icon="ti-hand-heart">
        <Field label="">
          <label style={{ display: "flex", alignItems: "center", gap: "8px", fontSize: "14px", cursor: "pointer" }}>
            <input type="checkbox" checked={!!aga.sobrecargaCuidador} onChange={e => set("sobrecargaCuidador", e.target.checked ? true : "")} />
            Sobrecarga do cuidador (abre a escala de Zarit)
          </label>
        </Field>
      </SectionCard>

      {(aga.sobrecargaCuidador || temDadosZarit) && (
      <SectionCard title="Zarit (ZBI-12) — sobrecarga do cuidador" icon="ti-hand-heart" defaultOpen={true}>
        <p style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginTop: 0, marginBottom: "10px" }}>
          Versão curta validada (12 itens) do Zarit Burden Interview. Aplicar com o cuidador principal quando houver dependência funcional/cognitiva relevante. Cada item: 0 (nunca) a 4 (quase sempre).
        </p>
        {(() => {
          const ITENS_ZARIT = [
            "Sente que seu familiar pede mais ajuda do que precisa?",
            "Sente que, por causa do tempo que gasta com seu familiar, não tem tempo suficiente para si mesmo?",
            "Sente-se estressado(a) entre cuidar do seu familiar e as outras responsabilidades (trabalho/família)?",
            "Sente-se envergonhado(a) com o comportamento do seu familiar?",
            "Sente-se irritado(a) quando está perto do seu familiar?",
            "Sente que sua saúde foi afetada por cuidar do seu familiar?",
            "Sente que não tem tanta privacidade quanto gostaria por causa do seu familiar?",
            "Sente que sua vida social foi prejudicada por cuidar do seu familiar?",
            "Sente-se inseguro(a) sobre o que fazer com seu familiar?",
            "Sente que deveria estar fazendo mais pelo seu familiar?",
            "Sente que poderia cuidar melhor do seu familiar?",
            "De um modo geral, o quanto se sente sobrecarregado(a) por cuidar do seu familiar?",
          ];
          const respostas = aga.zarit || {};
          const setResposta = (i, valor) => updateConsulta(p => ({ ...p, aga: { ...p.aga, zarit: { ...(p.aga.zarit || {}), [i]: valor } } }));
          const respondidas = Object.keys(respostas).filter(k => respostas[k] !== undefined && respostas[k] !== "").length;
          const total = Object.values(respostas).reduce((s, v) => s + (parseInt(v) || 0), 0);
          const classificacao = total <= 20 ? "Sobrecarga ausente/leve" : total <= 40 ? "Sobrecarga moderada" : "Sobrecarga severa";
          const corClassificacao = total <= 20 ? "success" : total <= 40 ? "warning" : "danger";

          return (
            <div>
              {ITENS_ZARIT.map((pergunta, i) => (
                <div key={i} style={{ marginBottom: "10px", paddingBottom: "8px", borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
                  <div style={{ fontSize: "13px", marginBottom: "4px" }}>{i + 1}. {pergunta}</div>
                  <div style={{ display: "flex", gap: "6px", flexWrap: "wrap" }}>
                    {["0", "1", "2", "3", "4"].map(v => (
                      <button
                        key={v}
                        onClick={() => setResposta(i, respostas[i] === v ? "" : v)}
                        style={{
                          fontSize: "12px", padding: "3px 10px", borderRadius: "14px",
                          background: respostas[i] === v ? "var(--color-background-warning)" : "var(--color-background-secondary)",
                          border: `1px solid ${respostas[i] === v ? "var(--color-border-warning)" : "var(--color-border-tertiary)"}`,
                        }}
                      >
                        {v}
                      </button>
                    ))}
                  </div>
                </div>
              ))}
              {respondidas > 0 && (
                <div style={{ marginTop: "10px", padding: "10px", background: `var(--color-background-${corClassificacao})`, borderRadius: "8px" }}>
                  <div style={{ fontWeight: 700, color: `var(--color-text-${corClassificacao})` }}>
                    Zarit: {total}/48 ({respondidas}/12 itens respondidos) — {classificacao}
                  </div>
                  {respondidas === 12 && total !== (parseInt(aga.zaritTotal) || 0) && (
                    <button onClick={() => set("zaritTotal", String(total))} style={{ marginTop: "6px", fontSize: "12px" }}>
                      Salvar pontuação ({total}) no campo Zarit
                    </button>
                  )}
                </div>
              )}
              <PontuacaoAnterior campo="zaritTotal" sufixo="/48" />
            </div>
          );
        })()}
      </SectionCard>
      )}

      <SectionCard title="Sono" icon="ti-moon">
        <Field label="">
          <label style={{ display: "flex", alignItems: "center", gap: "8px", fontSize: "14px", cursor: "pointer" }}>
            <input type="checkbox" checked={!!aga.semQueixasSono} onChange={e => set("semQueixasSono", e.target.checked)} />
            Sem queixas de sono
          </label>
        </Field>
        {!aga.semQueixasSono && (
          <Row>
            <Field label="Roncos"><input value={aga.roncos || ""} onChange={e => set("roncos", e.target.value)} placeholder="Sim / Não / frequência..." /></Field>
            <Field label="Sonolência diurna / Cochilos"><input value={aga.sonolenciaDiurna || ""} onChange={e => set("sonolenciaDiurna", e.target.value)} /></Field>
            <Field label="Higiene do sono"><input value={aga.higieneSono || ""} onChange={e => set("higieneSono", e.target.value)} placeholder="adequada / inadequada..." /></Field>
          </Row>
        )}
        <Field label="Observações sobre o sono">
          <textarea rows={2} value={aga.sonoObservacoes || ""} onChange={e => set("sonoObservacoes", e.target.value)} placeholder="Descreva queixas, padrão de sono, uso de medicações para dormir..." />
          <ChipsSugestao
            valor={aga.sonoObservacoes}
            onChange={v => set("sonoObservacoes", v)}
            opcoes={["Dificuldade para iniciar o sono", "Dificuldade para manter o sono", "Despertar precoce", "Sono não reparador", "Pausas respiratórias", "Pesadelos", "Sonambulismo", "Movimentos periódicos dos membros", "Síndrome das pernas inquietas"]}
          />
        </Field>
      </SectionCard>

      <SectionCard title="Sensorial" icon="ti-eye">
        <Row>
          <Field label="Visão"><RadioGroup name="visao" value={aga.visao} onChange={v => set("visao", v)} options={[{value:"preservada",label:"Preservada"},{value:"alterada",label:"Alterada"}]} /></Field>
          <Field label="Uso de lentes corretivas?"><RadioGroup name="visaoLentes" value={aga.visaoLentes} onChange={v => set("visaoLentes", v)} options={[{value:"nao",label:"Não"},{value:"sim",label:"Sim"}]} /></Field>
        </Row>
        {aga.visao === "alterada" && (
          <Field label="Detalhes da alteração visual">
            <textarea rows={2} value={aga.visaoDescricao || ""} onChange={e => set("visaoDescricao", e.target.value)} placeholder="Descreva a alteração visual..." />
            <ChipsSugestao
              valor={aga.visaoDescricao}
              onChange={v => set("visaoDescricao", v)}
              opcoes={["Baixa acuidade visual", "Diplopia", "Escotomas", "Fotofobia", "Dor ocular", "Lacrimejamento", "Olho seco", "Secreção", "Prurido", "Hiperemia", "Moscas volantes", "Fotopsias"]}
            />
          </Field>
        )}
        <Row>
          <Field label="Audição"><RadioGroup name="audicao" value={aga.audicao} onChange={v => set("audicao", v)} options={[{value:"preservada",label:"Preservada"},{value:"alterada",label:"Alterada"}]} /></Field>
          <Field label="Uso de aparelho auditivo?"><RadioGroup name="audicaoAparelho" value={aga.audicaoAparelho} onChange={v => set("audicaoAparelho", v)} options={[{value:"nao",label:"Não"},{value:"sim",label:"Sim"}]} /></Field>
        </Row>
        {aga.audicao === "alterada" && (
          <Field label="Detalhes da alteração auditiva">
            <textarea rows={2} value={aga.audicaoDescricao || ""} onChange={e => set("audicaoDescricao", e.target.value)} placeholder="Descreva a alteração auditiva..." />
            <ChipsSugestao
              valor={aga.audicaoDescricao}
              onChange={v => set("audicaoDescricao", v)}
              opcoes={["Hipoacusia", "Surdez", "Otalgia", "Otorreia", "Zumbido"]}
            />
          </Field>
        )}
      </SectionCard>

      <SectionCard title="Continências" icon="ti-droplet">
        <Row>
          <div>
            <Field label="Incontinência urinária?"><RadioGroup name="incUrin" value={aga.incontinenciaUrinaria} onChange={v => set("incontinenciaUrinaria", v)} options={[{value:"nao",label:"Não"},{value:"sim",label:"Sim"}]} /></Field>
            {aga.incontinenciaUrinaria === "sim" && (
              <Field label="Descreva (tipo, frequência, uso de fralda...)">
                <textarea rows={2} value={aga.incontinenciaUrinariaDes || ""} onChange={e => set("incontinenciaUrinariaDes", e.target.value)} placeholder="ex: urgência, esforço, mista, usa fralda..." />
              </Field>
            )}
          </div>
          <div>
            <Field label="Incontinência fecal?"><RadioGroup name="incFecal" value={aga.incontinenciaFecal} onChange={v => set("incontinenciaFecal", v)} options={[{value:"nao",label:"Não"},{value:"sim",label:"Sim"}]} /></Field>
            {aga.incontinenciaFecal === "sim" && (
              <Field label="Descreva (frequência, consistência...)">
                <textarea rows={2} value={aga.incontinenciaFecalDes || ""} onChange={e => set("incontinenciaFecalDes", e.target.value)} placeholder="ex: episódios frequentes, fezes líquidas..." />
              </Field>
            )}
          </div>
          <div>
            <Field label="Constipação?"><RadioGroup name="constipacao" value={aga.constipacao} onChange={v => set("constipacao", v)} options={[{value:"nao",label:"Não"},{value:"sim",label:"Sim"}]} /></Field>
            {aga.constipacao === "sim" && (
              <Field label="Descreva (frequência, consistência, há quanto tempo...)">
                <textarea rows={2} value={aga.constipacaoDescricao || ""} onChange={e => set("constipacaoDescricao", e.target.value)} placeholder="ex: evacua 1x/semana, fezes ressecadas, há 2 anos..." />
              </Field>
            )}
          </div>
        </Row>
      </SectionCard>

      {/* TUG e SPPB */}
      <SectionCard title="Desempenho físico — TUG e SPPB" icon="ti-run" defaultOpen={false}>
        {/* TUG */}
        <Field label="TUG — Timed Up and Go (segundos)" hint="Paciente levanta, caminha 3m, retorna e senta">
          <div style={{ display: "flex", alignItems: "center", gap: "12px" }}>
            <input type="number" step="0.1" value={aga.tug || ""} onChange={e => set("tug", e.target.value)} style={{ maxWidth: "100px" }} placeholder="seg" />
            {aga.tug && (() => {
              const t = parseFloat(aga.tug);
              const risco = t < 10 ? { label: "Baixo risco de queda", tipo: "success" } : t <= 20 ? { label: "Risco moderado de queda", tipo: "warning" } : { label: "⚠ Alto risco de queda", tipo: "danger" };
              return <Pill color={risco.tipo}>{risco.label} ({t}s)</Pill>;
            })()}
          </div>
        </Field>

        {/* SPPB */}
        <div style={{ fontWeight: 600, fontSize: "13px", margin: "12px 0 8px" }}>SPPB — Short Physical Performance Battery</div>
        <Row cols="repeat(3, 1fr)">
          <Field label="Teste de equilíbrio (0–4)" hint="0=incapaz, 4=tandem 10s">
            <input type="number" min="0" max="4" value={aga.sppbEquilibrio ?? ""} onChange={e => set("sppbEquilibrio", e.target.value)} />
          </Field>
          <Field label="Velocidade de marcha (0–4)" hint="0=incapaz, 4=<4,82s para 4m">
            <input type="number" min="0" max="4" value={aga.sppbMarcha ?? ""} onChange={e => set("sppbMarcha", e.target.value)} />
          </Field>
          <Field label="Levantar/sentar 5x (0–4)" hint="0=incapaz, 4=<11,2s">
            <input type="number" min="0" max="4" value={aga.sppbLevantarSentar ?? ""} onChange={e => set("sppbLevantarSentar", e.target.value)} />
          </Field>
        </Row>
        {(() => {
          const sppbTotal = (parseInt(aga.sppbEquilibrio) || 0) + (parseInt(aga.sppbMarcha) || 0) + (parseInt(aga.sppbLevantarSentar) || 0);
          if (!aga.sppbEquilibrio && !aga.sppbMarcha && !aga.sppbLevantarSentar) return null;
          const nivel = sppbTotal <= 3 ? { label: "Limitação grave", tipo: "danger" } : sppbTotal <= 6 ? { label: "Limitação moderada", tipo: "warning" } : sppbTotal <= 9 ? { label: "Limitação leve", tipo: "warning" } : { label: "Desempenho preservado", tipo: "success" };
          return (
            <Alert type={nivel.tipo}>
              SPPB Total: {sppbTotal}/12 — {nivel.label}
              {sppbTotal <= 9 && " · Risco aumentado de incapacidade e mortalidade"}
            </Alert>
          );
        })()}
      </SectionCard>

      {/* SARC-F */}
      <SectionCard title="SARC-F — Rastreio de sarcopenia" icon="ti-activity" defaultOpen={false}>
        {(() => {
          const questoes = [
            { key: "sarcfForca", label: "Força: Quanta dificuldade para carregar 4,5 kg?", opts: [["0","Nenhuma"],["1","Alguma"],["2","Muita/incapaz"]] },
            { key: "sarcfCaminhada", label: "Caminhada: Quanta dificuldade para cruzar um cômodo?", opts: [["0","Nenhuma"],["1","Alguma"],["2","Muita/usa apoio/incapaz"]] },
            { key: "sarcfLevantarCadeira", label: "Levantar da cadeira: Quanta dificuldade?", opts: [["0","Nenhuma"],["1","Alguma"],["2","Muita/incapaz sem ajuda"]] },
            { key: "sarcfEscadas", label: "Subir 10 degraus: Quanta dificuldade?", opts: [["0","Nenhuma"],["1","Alguma"],["2","Muita/incapaz"]] },
            { key: "sarcfQuedas", label: "Quedas: Quantas vezes caiu no último ano?", opts: [["0","Nenhuma"],["1","1–3 quedas"],["2","4 ou mais quedas"]] },
          ];
          const total = questoes.reduce((s, q) => s + (parseInt(aga[q.key]) || 0), 0);
          const positivo = total >= 4;
          return (
            <div>
              {questoes.map(q => (
                <Field key={q.key} label={q.label}>
                  <select value={aga[q.key] ?? ""} onChange={e => set(q.key, e.target.value)}>
                    <option value="">Selecione...</option>
                    {q.opts.map(([v, l]) => <option key={v} value={v}>{l} ({v} pt)</option>)}
                  </select>
                </Field>
              ))}
              {questoes.some(q => aga[q.key] !== undefined && aga[q.key] !== "") && (
                <Alert type={positivo ? "warning" : "success"}>
                  SARC-F: {total}/10 — {positivo ? "⚠ Rastreio POSITIVO para sarcopenia (≥4 pontos) — confirmar com força de preensão e circunferência de panturrilha" : "Rastreio negativo (<4 pontos)"}
                </Alert>
              )}
            </div>
          );
        })()}
      </SectionCard>

      <SectionCard title="Nutrição" icon="ti-apple">
        {(() => {
          const peso = parseFloat(aga.peso);
          const frailScore = Object.values(aga.frail || {}).filter(Boolean).length;
          const temDRC = consulta.problemas?.["DRC"];
          const labs = consulta.labsTexto || "";
          const mTFG2 = labs.match(/(?:tfg|tgf|egfr)[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
          const tfgNutri = mTFG2 ? parseInt(mTFG2[1]) : null;
          if (!peso || isNaN(peso)) return null;

          // Necessidade proteica por perfil (ESPEN 2022)
          let proteina, proteinaLabel;
          if (temDRC && tfgNutri && tfgNutri < 30 && !consulta.problemas?.["DM2"]) {
            proteina = [0.6, 0.8]; proteinaLabel = "DRC grave (TFG < 30) sem diálise: restringir proteína";
          } else if (temDRC && tfgNutri && tfgNutri < 30) {
            proteina = [0.8, 1.0]; proteinaLabel = "DRC grave com DM2";
          } else if (frailScore >= 3) {
            proteina = [1.2, 1.5]; proteinaLabel = "Idoso frágil";
          } else if (frailScore >= 1) {
            proteina = [1.2, 1.4]; proteinaLabel = "Idoso pré-frágil";
          } else {
            proteina = [1.0, 1.2]; proteinaLabel = "Idoso robusto";
          }

          const minProt = (peso * proteina[0]).toFixed(0);
          const maxProt = (peso * proteina[1]).toFixed(0);
          // Calorias: 25-30 kcal/kg/dia
          const minCal = (peso * 25).toFixed(0);
          const maxCal = (peso * 30).toFixed(0);

          return (
            <div style={{ background: "var(--color-background-info)", border: "0.5px solid var(--color-border-info)", borderRadius: "8px", padding: "10px 14px", fontSize: "13px", marginBottom: "12px" }}>
              <div style={{ fontWeight: 700, color: "var(--color-text-info)", marginBottom: "4px" }}>
                🥩 Necessidade proteica — {proteinaLabel}
              </div>
              <div>Proteína: <strong>{minProt}–{maxProt} g/dia</strong> ({proteina[0]}–{proteina[1]} g/kg/dia para {peso} kg)</div>
              <div>Energia: <strong>{minCal}–{maxCal} kcal/dia</strong> (25–30 kcal/kg/dia)</div>
              {temDRC && tfgNutri && tfgNutri < 30 && (
                <div style={{ fontSize: "12px", marginTop: "4px", color: "var(--color-text-warning)" }}>
                  ⚠ DRC grave: restrição proteica pode retardar progressão — acompanhamento com nutrição renal recomendado
                </div>
              )}
            </div>
          );
        })()}
        {/* MNA-SF integrado */}
        <SectionCard title="MNA-SF — Mini Avaliação Nutricional" icon="ti-salad" defaultOpen={false}>
          {(() => {
            const imc = parseFloat(calcIMC(aga.peso, aga.altura));
            const questoes = [
              { key: "mnaPerdaApetite", label: "A) Ingestão alimentar diminuiu nos últimos 3 meses por falta de apetite, problemas digestivos ou dificuldade de mastigar/deglutir?", opts: [["0","Diminuição acentuada"],["1","Diminuição moderada"],["2","Sem diminuição"]] },
              { key: "mnaPerdaPeso", label: "B) Perda de peso nos últimos 3 meses?", opts: [["0",">3 kg"],["1","Não sabe"],["2","Entre 1–3 kg"],["3","Sem perda"]] },
              { key: "mnaMobilidade", label: "C) Mobilidade?", opts: [["0","Acamado ou cadeira de rodas"],["1","Levanta mas não sai de casa"],["2","Sai de casa"]] },
              { key: "mnaEstresse", label: "D) Estresse psicológico ou doença aguda nos últimos 3 meses?", opts: [["0","Sim"],["2","Não"]] },
              { key: "mnaCognicao", label: "E) Problemas neuropsicológicos?", opts: [["0","Demência ou depressão grave"],["1","Demência leve"],["2","Sem problemas"]] },
            ];
            const qImc = !isNaN(imc) ? (imc < 19 ? 0 : imc < 21 ? 1 : imc < 23 ? 2 : 3) : null;
            const total = questoes.reduce((s, q) => s + (parseInt(aga[q.key]) || 0), 0) + (qImc !== null ? qImc : 0);
            const status = total <= 7 ? { label: "Desnutrição", tipo: "danger" } : total <= 11 ? { label: "Risco de desnutrição", tipo: "warning" } : { label: "Estado nutricional normal", tipo: "success" };
            return (
              <div>
                {questoes.map(q => (
                  <Field key={q.key} label={q.label}>
                    <select value={aga[q.key] ?? ""} onChange={e => set(q.key, e.target.value)}>
                      <option value="">Selecione...</option>
                      {q.opts.map(([v, l]) => <option key={v} value={v}>{l} ({v} pt)</option>)}
                    </select>
                  </Field>
                ))}
                <Field label="F) IMC (calculado automaticamente)">
                  <div style={{ fontSize: "13px", padding: "6px 0" }}>
                    {!isNaN(imc) ? `IMC ${imc} → ${qImc} ponto(s)` : "Preencha peso e altura para calcular"}
                  </div>
                </Field>
                {questoes.some(q => aga[q.key] !== undefined && aga[q.key] !== "") && (
                  <Alert type={status.tipo}>MNA-SF: {total}/14 — {status.label}</Alert>
                )}
              </div>
            );
          })()}
        </SectionCard>
        <Row cols="repeat(4, 1fr)">
          <Field label="Peso atual (kg)">
            <input type="number" value={aga.peso || ""} onChange={e => {
              const v = e.target.value;
              updateConsulta(p => ({ ...p, aga: { ...p.aga, peso: v }, exameFisico: { ...p.exameFisico, peso: v } }));
            }} />
            {(() => { const a = verificarPlausibilidade("peso", aga.peso); return a ? <div style={{ fontSize: "11px", color: "var(--color-text-danger)", marginTop: "3px" }}>{a}</div> : null; })()}
            <div style={{ fontSize: "10px", color: "var(--color-text-tertiary)", marginTop: "2px" }}>Sincronizado automaticamente com o Exame Físico</div>
          </Field>
          <Field label="Peso habitual (kg)"><input type="number" value={aga.pesoHabitual || ""} onChange={e => set("pesoHabitual", e.target.value)} /></Field>
          <Field label="Altura (m)"><input type="number" step="0.01" value={aga.altura || ""} onChange={e => set("altura", e.target.value)} /></Field>
          <Field label="IMC calculado" hint={imcLabel}>
            <input value={imc || ""} disabled style={{ background: "var(--color-background-secondary)" }} />
          </Field>
        </Row>
        <Field label="Perda de peso não intencional?">
          <RadioGroup name="perdapeso" value={aga.perdaPeso} onChange={v => set("perdaPeso", v)} options={[{value:"nao",label:"Não"},{value:"sim",label:"Sim"}]} />
        </Field>
        {aga.perdaPeso === "sim" && (
          <Row cols="repeat(2, 1fr)">
            <Field label="Quanto (kg)?"><input type="number" value={aga.perdaPesoKg || ""} onChange={e => set("perdaPesoKg", e.target.value)} /></Field>
            <Field label="Em quanto tempo?"><input value={aga.perdaPesoTempo || ""} onChange={e => set("perdaPesoTempo", e.target.value)} placeholder="ex: 3 meses, 1 ano..." /></Field>
          </Row>
        )}
        <Field label="Dieta">
          <textarea rows={2} value={aga.dieta || ""} onChange={e => set("dieta", e.target.value)} placeholder="Descreva livremente: tipo de dieta, restrições, consistência dos alimentos, quem prepara, adesão..." />
        </Field>
        <Row>
          <Field label="Apetite"><RadioGroup name="apetite" value={aga.apetite} onChange={v => set("apetite", v)} options={[{value:"preservado",label:"Preservado"},{value:"reduzido",label:"Reduzido"},{value:"aumentado",label:"Aumentado"}]} /></Field>
          <Field label="Disfagia"><RadioGroup name="disfagia" value={aga.disfagia} onChange={v => set("disfagia", v)} options={[{value:"ausente",label:"Ausente"},{value:"presente",label:"Presente"}]} /></Field>
        </Row>
        {aga.disfagia === "presente" && (
          <Field label="Tipo de dieta"><input value={aga.disfagiaDieta || ""} onChange={e => set("disfagiaDieta", e.target.value)} placeholder="ex: pastosa, líquidos espessados" /></Field>
        )}
        <Row cols="repeat(2, 1fr)">
          <div>
            <Field label="Problemas dentários?"><RadioGroup name="dentarios" value={aga.problemasDentarios} onChange={v => set("problemasDentarios", v)} options={[{value:"nao",label:"Não"},{value:"sim",label:"Sim"}]} /></Field>
            {aga.problemasDentarios === "sim" && (
              <Field label="Descreva">
                <textarea rows={2} value={aga.problemasDentariosDes || ""} onChange={e => set("problemasDentariosDes", e.target.value)} placeholder="ex: cáries, edentado, dor..." />
              </Field>
            )}
          </div>
          <Field label="Prótese dentária?"><RadioGroup name="protese" value={aga.proteseDentaria} onChange={v => set("proteseDentaria", v)} options={[{value:"nao",label:"Não"},{value:"sim",label:"Sim"}]} /></Field>
        </Row>
        <Row>
          <Field label="Teste de força de preensão palmar (kgf)" hint={alertaForca ? "⚠ Abaixo do esperado — critério para sarcopenia" : (sexoPaciente === "M" ? "Normal: ≥ 27 kgf (homens)" : "Normal: ≥ 16 kgf (mulheres)")}>
            <input value={aga.testeForca || ""} onChange={e => set("testeForca", e.target.value)} style={alertaForca ? { borderColor: "var(--color-border-warning)" } : {}} />
          </Field>
          <Field label="Circunferência da panturrilha (cm)" hint={alertaCirc ? "⚠ < 31 cm — critério para sarcopenia" : "Normal: ≥ 31 cm"}>
            <input value={aga.circPanturrilha || ""} onChange={e => set("circPanturrilha", e.target.value)} style={alertaCirc ? { borderColor: "var(--color-border-warning)" } : {}} />
          </Field>
          <Field label="Atividade física"><input value={aga.atividadeFisica || ""} onChange={e => set("atividadeFisica", e.target.value)} placeholder="ex: caminhada 3x/semana..." /></Field>
        </Row>
        {alertaSarcopenia && (
          <div style={{ background: "var(--color-background-warning)", border: "0.5px solid var(--color-border-warning)", borderRadius: "8px", padding: "10px 14px", fontSize: "13px", color: "var(--color-text-warning)", marginTop: "4px" }}>
            ⚠ <strong>Possível sarcopenia:</strong> {alertaForca ? `Força de preensão palmar abaixo do ponto de corte (${sexoPaciente === "M" ? "< 27 kgf em homens" : "< 16 kgf em mulheres"})` : ""}{alertaForca && alertaCirc ? " · " : ""}{alertaCirc ? "Circunferência de panturrilha < 31 cm" : ""}. Considere avaliação complementar (velocidade de marcha, SPPB, BIA).
          </div>
        )}
      </SectionCard>

      <SectionCard title="Sexualidade" icon="ti-heart">
        <textarea
          rows={3}
          value={aga.sexualidade || ""}
          onChange={e => set("sexualidade", e.target.value)}
          placeholder="Registre livremente: atividade sexual, disfunções, preocupações, uso de terapias/dispositivos, orientações fornecidas..."
        />
        <ChipsSugestao
          valor={aga.sexualidade}
          onChange={v => set("sexualidade", v)}
          opcoes={["Atividade sexual", "Libido", "Disfunção sexual", "Dor durante relação", "IST prévias"]}
        />
      </SectionCard>

      <SectionCard title="Autopercepção de saúde" icon="ti-heart-rate-monitor">
        <Field label="Como o(a) paciente avalia a própria saúde hoje? (0–10)" hint="0 = pior saúde possível · 10 = melhor saúde possível">
          {escala0a10("autopercepcaoSaude", aga.autopercepcaoSaude)}
          <PontuacaoAnterior campo="autopercepcaoSaude" sufixo="/10" />
        </Field>
        <Row>
          <Field label="O que melhora">
            <textarea rows={2} value={aga.autopercepcaoMelhora || ""} onChange={e => set("autopercepcaoMelhora", e.target.value)} placeholder="O que o(a) paciente refere que melhora a sua saúde/bem-estar..." />
          </Field>
          <Field label="O que piora">
            <textarea rows={2} value={aga.autopercepcaoPiora || ""} onChange={e => set("autopercepcaoPiora", e.target.value)} placeholder="O que o(a) paciente refere que piora a sua saúde/bem-estar..." />
          </Field>
        </Row>
      </SectionCard>

      <SectionCard title="Solidão" icon="ti-user-question">
        <Field label="Quanto se sente sozinho(a)? (0–10)" hint="0 = nada solitário(a) · 10 = extremamente solitário(a)">
          {escala0a10("solidao", aga.solidao)}
          <PontuacaoAnterior campo="solidao" sufixo="/10" />
        </Field>
      </SectionCard>

      <SectionCard title="Cuidados paliativos — triagem" icon="ti-flower">
        <Field label="Pergunta surpresa" hint='"Você se surpreenderia se este paciente morresse no próximo ano?"'>
          <RadioGroup
            name="perguntaSurpresa"
            value={aga.perguntaSurpresa}
            onChange={v => set("perguntaSurpresa", v)}
            options={[{ value: "sim", label: "Sim, me surpreenderia" }, { value: "nao", label: "Não me surpreenderia" }]}
          />
        </Field>
        {aga.perguntaSurpresa === "nao" && (
          <Alert type="warning">
            Resposta "Não me surpreenderia" sugere prognóstico limitado — considerar discussão sobre metas de cuidado, diretivas antecipadas de vontade e revisão de intervenções/rastreios com o paciente/família (evitar tratamento excessivamente agressivo sem alinhamento de objetivos).
          </Alert>
        )}
        <Field label="Observações sobre metas de cuidado (opcional)">
          <textarea rows={2} value={aga.metasDeCuidadoObs || ""} onChange={e => set("metasDeCuidadoObs", e.target.value)} placeholder="Ex: discutido com família, paciente prefere foco em conforto, diretiva antecipada registrada..." />
        </Field>
      </SectionCard>
    </div>
  );
}

function mesesDesde(dateStr, referencia) {
  if (!dateStr) return null;
  const d = new Date(normalizarDataOuAno(dateStr) + "T00:00:00");
  if (isNaN(d.getTime())) return null;
  const ref = referencia || new Date();
  const meses = (ref.getFullYear() - d.getFullYear()) * 12 + (ref.getMonth() - d.getMonth());
  return meses >= 0 ? meses : null;
}

function addDays(dateStr, days) {
  if (!dateStr) return "";
  const d = new Date(dateStr + "T00:00:00");
  if (isNaN(d.getTime())) return "";
  d.setDate(d.getDate() + days);
  return dataLocalISO(d);
}

// Sugere prazo de retorno baseado no perfil clínico do paciente
function sugerirRetorno(consulta, patient) {
  const prob = consulta.problemas || {};
  const aga = consulta.aga || {};
  const ef = consulta.exameFisico || {};
  const labs = garantirString(consulta.labsTexto).toLowerCase();
  const frailScore = Object.values(aga.frail || {}).filter(Boolean).length;
  const ehFragil = frailScore >= 3;

  // DM2 descompensado — HbA1c alta ou glicemia alta
  if (prob["DM2"]) {
    const mHbA1c = labs.match(/(?:hba1c|glicada)[^\d]*(\d+[,.]\d+|\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
    const hba1c = mHbA1c ? parseFloat(mHbA1c[1].replace(",", ".")) : null;
    if (hba1c && hba1c > 9) return { dias: 30, motivo: "DM2 descompensado (HbA1c > 9%)" };
  }

  // HAS descompensada — PA muito alta
  const mPA = (ef.paSentado || "").match(/(\d+)/);
  const PAS = mPA ? parseInt(mPA[1]) : null;
  if (prob["HAS"] && PAS && PAS >= 160) return { dias: 15, motivo: "PA não controlada (≥160 mmHg)" };

  // IC descompensada
  if ((prob["Insuficiência cardíaca"] || prob["IC"]) && (ef.ext || "").toLowerCase().includes("edema")) {
    return { dias: 15, motivo: "sinais de possível descompensação de IC" };
  }

  // Ajuste de medicação recente (plano com ajuste preenchido)
  if ((consulta.plano || {}).ajuste && (consulta.plano.ajuste || "").trim().length > 10) {
    return { dias: 30, motivo: "ajuste medicamentoso recente — reavaliar resposta" };
  }

  // Frágil ou complexo — seguimento mais próximo
  if (ehFragil) return { dias: 60, motivo: "paciente frágil — seguimento mais próximo" };

  const numComorbidades = PROBLEMAS.filter(p => prob[p]).length + (consulta.problemasCustom || []).filter(c => c.checked).length;
  if (numComorbidades >= 5) return { dias: 60, motivo: "múltiplas comorbidades (complexidade elevada)" };

  // Estável — retorno de rotina
  return { dias: 90, motivo: "quadro estável — retorno de rotina" };
}

function addMonths(dateStr, months) {
  if (!dateStr) return "";
  const d = new Date(normalizarDataOuAno(dateStr) + "T00:00:00");
  if (isNaN(d.getTime())) return "";
  // Proteção contra valores intermediários inválidos vindos do <input type="date">
  // (alguns navegadores disparam onChange enquanto o usuário ainda está digitando o ano,
  // ex: ao teclar "2026" caractere por caractere, pode passar por "0002", "0020" etc.)
  if (d.getFullYear() < 2015 || d.getFullYear() > 2100) return "";
  const originalDay = d.getDate();
  d.setDate(1);
  d.setMonth(d.getMonth() + months);
  const lastDayOfTargetMonth = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
  d.setDate(Math.min(originalDay, lastDayOfTargetMonth));
  return dataLocalISO(d);
}

function addYears(dateStr, years) {
  return addMonths(dateStr, years * 12);
}

// Mapeia, para cada vacina e campo de "dose anterior", qual campo de "próxima dose" deve
// ser sugerido automaticamente e com qual intervalo (em meses).
const VACINA_SUGESTOES = {
  influenza: { dose: { campoDestino: "reforco", meses: 12 } },
  covid: { dose: { campoDestino: "reforco", meses: 6 } },
  pneumo: { vpc13: { campoDestino: "vpp23_1", meses: 2 }, vpp23_1: { campoDestino: "vpp23_2", meses: 60 } },
  dtpa: { dt1: { campoDestino: "dt2", meses: 2 }, dt2: { campoDestino: "dtpa1", meses: 2 }, dtpa1: { campoDestino: "reforco", meses: 120 } },
  hepB: { dose1: { campoDestino: "dose2", meses: 1 }, dose2: { campoDestino: "dose3", meses: 5 } },
  vzr: { dose1: { campoDestino: "dose2", meses: 2 } },
};

function PrevencaoTab({ patient, consulta, updateConsulta }) {
  const rg = consulta.rastreioGeral || {};
  const addRgRegistro = (nome) => updateConsulta(p => {
    const atuais = Array.isArray((p.rastreioGeral || {})[nome]) ? p.rastreioGeral[nome] : [];
    return { ...p, rastreioGeral: { ...p.rastreioGeral, [nome]: [...atuais, { id: uid(), data: "", resultado: "" }] } };
  });
  const setRgRegistro = (nome, registroId, campo, v) => updateConsulta(p => {
    const atuais = Array.isArray((p.rastreioGeral || {})[nome]) ? p.rastreioGeral[nome] : [];
    return { ...p, rastreioGeral: { ...p.rastreioGeral, [nome]: atuais.map(r => r.id === registroId ? { ...r, [campo]: v } : r) } };
  });
  const removeRgRegistro = (nome, registroId) => updateConsulta(p => {
    const atuais = Array.isArray((p.rastreioGeral || {})[nome]) ? p.rastreioGeral[nome] : [];
    return { ...p, rastreioGeral: { ...p.rastreioGeral, [nome]: atuais.filter(r => r.id !== registroId) } };
  });

  const re = consulta.rastreioEspecifico || {};
  const addReRegistro = (key) => updateConsulta(p => {
    const atuais = Array.isArray((p.rastreioEspecifico || {})[key]) ? p.rastreioEspecifico[key] : [];
    return { ...p, rastreioEspecifico: { ...p.rastreioEspecifico, [key]: [...atuais, { id: uid(), data: "", resultado: "" }] } };
  });
  const setReRegistro = (key, registroId, campo, v) => updateConsulta(p => {
    const atuais = Array.isArray((p.rastreioEspecifico || {})[key]) ? p.rastreioEspecifico[key] : [];
    return { ...p, rastreioEspecifico: { ...p.rastreioEspecifico, [key]: atuais.map(r => r.id === registroId ? { ...r, [campo]: v } : r) } };
  });
  const removeReRegistro = (key, registroId) => updateConsulta(p => {
    const atuais = Array.isArray((p.rastreioEspecifico || {})[key]) ? p.rastreioEspecifico[key] : [];
    return { ...p, rastreioEspecifico: { ...p.rastreioEspecifico, [key]: atuais.filter(r => r.id !== registroId) } };
  });

  const ativos = PROBLEMAS.filter(p => consulta.problemas && consulta.problemas[p] && PREVENCAO_ESPECIFICA[p]);

  const sexoPaciente = patient?.ident?.sexo;
  const tabagismoAtual = consulta.antecedentes?.tabagismo;
  const ehTabagista = tabagismoAtual === "Ex-tabagista" || tabagismoAtual === "Tabagista atual";
  const rastreioGeralVisivel = RASTREIO_GERAL.filter(r => {
    if (r.sexo && sexoPaciente && r.sexo !== sexoPaciente) return false;
    if (r.requerTabagismo && !ehTabagista) return false;
    return true;
  });

  return (
    <div>
      <SectionCard title="Prevenção — rastreio geral" icon="ti-shield-check" defaultOpen={true}>
        {rastreioGeralVisivel.map(r => {
          const registros = Array.isArray(rg[r.nome]) ? rg[r.nome] : [];
          return (
            <div key={r.nome} style={{ borderBottom: "0.5px solid var(--color-border-tertiary)", padding: "10px 0" }}>
              <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: "6px" }}>
                <div>
                  <div style={{ fontWeight: 500, fontSize: "14px" }}>{r.nome}</div>
                  <div style={{ fontSize: "12px", color: "var(--color-text-tertiary)" }}>{r.criterio}</div>
                </div>
                <button onClick={() => addRgRegistro(r.nome)} style={{ display: "flex", alignItems: "center", gap: "4px", fontSize: "12px", padding: "4px 8px" }}>
                  <i className="ti ti-plus" aria-hidden="true"></i>Adicionar registro
                </button>
              </div>
              {registros.length === 0 && <p style={{ fontSize: "12px", color: "var(--color-text-tertiary)", margin: "4px 0" }}>Nenhum registro ainda.</p>}
              {registros.map((reg, idx) => (
                <div key={reg.id} style={{ display: "flex", gap: "10px", flexWrap: "wrap", alignItems: "flex-start", marginBottom: "8px", paddingLeft: "8px", borderLeft: "2px solid var(--color-border-tertiary)" }}>
                  <Field label={`Realizado em (registro ${idx + 1})`}><input type="date" value={reg.data || ""} onChange={e => setRgRegistro(r.nome, reg.id, "data", e.target.value)} /></Field>
                  <div style={{ flex: "1 1 240px" }}>
                    <Field label="Resultado"><textarea rows={3} value={reg.resultado || ""} onChange={e => setRgRegistro(r.nome, reg.id, "resultado", e.target.value)} /></Field>
                  </div>
                  <button onClick={() => removeRgRegistro(r.nome, reg.id)} aria-label="Remover registro" style={{ marginTop: "20px" }}><i className="ti ti-trash" aria-hidden="true"></i></button>
                </div>
              ))}
              {r.nome === "Densitometria óssea" && (
                <div style={{ marginTop: "10px" }}>
                  <FraxCalc consulta={consulta} patient={patient} />
                </div>
              )}
            </div>
          );
        })}
      </SectionCard>

      <SectionCard title="Prevenção específica por comorbidade ativa" icon="ti-stethoscope">
        {ativos.length === 0 && <p style={{ fontSize: "13px", color: "var(--color-text-secondary)" }}>Nenhuma comorbidade com rastreio específico foi marcada na aba Lista de problemas.</p>}
        {ativos.length > 0 && (() => {
          // Monta lista única de exames sem repetição e sem duplicar do rastreio geral
          const nomesRastreioGeral = RASTREIO_GERAL.map(r => r.nome.toLowerCase().replace(/\(.*?\)/g,"").trim());

          // Normaliza nome do exame para comparação — pega as 2 primeiras palavras significativas
          function normalizar(nome) {
            return nome.toLowerCase()
              .replace(/\(.*?\)/g, "")   // remove parênteses
              .replace(/,.*$/, "")        // remove após vírgula
              .replace(/\s+(anual|bianual|a cada|toda|se |com |sem |de |do |da |dos |das |e\/ou|e |ou )\S*/g, "") // remove qualificadores
              .trim()
              .split(/\s+/).slice(0, 3).join(" "); // pega primeiras 3 palavras
          }

          const exameParaComorbidades = {};
          const normalizadosVistos = new Set();

          // Primeiro adiciona os do rastreio geral como já vistos
          nomesRastreioGeral.forEach(n => normalizadosVistos.add(normalizar(n)));

          ativos.forEach(comorbidade => {
            (PREVENCAO_ESPECIFICA[comorbidade] || []).forEach(item => {
              const normItem = normalizar(item);
              // Verifica se é duplicata de rastreio geral
              const jaNoGeral = Array.from(normalizadosVistos).some(g => {
                return normItem.startsWith(g) || g.startsWith(normItem) ||
                  normItem === g ||
                  (normItem.length >= 3 && g.includes(normItem.slice(0,4)));
              });
              if (jaNoGeral && !exameParaComorbidades[item]) return;

              if (!exameParaComorbidades[item]) {
                // Verifica se já existe um exame similar na lista
                const jaExiste = Object.keys(exameParaComorbidades).find(k => normalizar(k) === normItem);
                if (jaExiste) {
                  // Adiciona comorbidade ao exame já existente
                  if (!exameParaComorbidades[jaExiste].includes(comorbidade))
                    exameParaComorbidades[jaExiste].push(comorbidade);
                  return;
                }
                exameParaComorbidades[item] = [];
                normalizadosVistos.add(normItem);
              }
              if (!exameParaComorbidades[item].includes(comorbidade))
                exameParaComorbidades[item].push(comorbidade);
            });
          });

          const examesUnicos = Object.entries(exameParaComorbidades);

          return (
            <div>
              <Alert type="info" style={{ marginBottom: "10px" }}>
                {examesUnicos.length} exame(s)/rastreio(s) específico(s) indicado(s) para: {ativos.join(", ")}. Exames já presentes no rastreio geral não são repetidos.
              </Alert>
              {examesUnicos.map(([item, comorbidades]) => {
                // Key estável baseada no nome do exame, não na comorbidade
                // Mantém compatibilidade com chaves antigas (comorbidade::exame)
                const keyNova = "exame::" + item;
                const keyAntiga = comorbidades[0] + "::" + item;
                // Usa dados da key antiga se existirem, senão usa a nova
                const registros = Array.isArray(re[keyNova]) ? re[keyNova] :
                                  Array.isArray(re[keyAntiga]) ? re[keyAntiga] : [];
                const key = Array.isArray(re[keyNova]) ? keyNova :
                            Array.isArray(re[keyAntiga]) ? keyAntiga : keyNova;
                return (
                  <div key={item} style={{ borderBottom: "0.5px solid var(--color-border-tertiary)", padding: "8px 0" }}>
                    <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: "4px" }}>
                      <div>
                        <div style={{ fontSize: "13px", fontWeight: 500 }}>{item}</div>
                        <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)" }}>
                          Indicado por: {comorbidades.join(", ")}
                        </div>
                      </div>
                      <button onClick={() => addReRegistro(key)} style={{ display: "flex", alignItems: "center", gap: "4px", fontSize: "12px", padding: "4px 8px" }}>
                        <i className="ti ti-plus" aria-hidden="true"></i>Registrar
                      </button>
                    </div>
                    {registros.length === 0 && <p style={{ fontSize: "12px", color: "var(--color-text-tertiary)", margin: "4px 0" }}>Nenhum registro ainda.</p>}
                    {registros.map((reg, idx) => (
                      <div key={reg.id} style={{ display: "flex", gap: "10px", flexWrap: "wrap", alignItems: "flex-start", marginBottom: "8px", paddingLeft: "8px", borderLeft: "2px solid var(--color-border-tertiary)" }}>
                        <Field label={`Data (registro ${idx + 1})`}><input type="date" value={reg.data || ""} onChange={e => setReRegistro(key, reg.id, "data", e.target.value)} /></Field>
                        <div style={{ flex: "1 1 240px" }}>
                          <Field label="Resultado"><textarea rows={3} value={reg.resultado || ""} onChange={e => setReRegistro(key, reg.id, "resultado", e.target.value)} /></Field>
                        </div>
                        <button onClick={() => removeReRegistro(key, reg.id)} aria-label="Remover registro" style={{ marginTop: "20px" }}><i className="ti ti-trash" aria-hidden="true"></i></button>
                      </div>
                    ))}
                  </div>
                );
              })}
            </div>
          );
        })()}
      </SectionCard>

    </div>
  );
}

// ============================================================
// CAMPO DE DATA OU ANO — para vacinas quando a data exata não é conhecida
// ============================================================
function CampoDataOuAno({ value, onChange }) {
  const soAno = ehAnoApenas(value);
  const [modoAno, setModoAno] = useState(soAno);

  return (
    <div>
      <div style={{ display: "flex", gap: "6px", alignItems: "center" }}>
        {modoAno ? (
          <input
            type="number"
            min="1950"
            max="2100"
            value={value || ""}
            onChange={e => onChange(e.target.value)}
            placeholder="Ex: 2022"
            style={{ flex: 1 }}
          />
        ) : (
          <input type="date" value={value || ""} onChange={e => onChange(e.target.value)} style={{ flex: 1 }} />
        )}
        <button
          type="button"
          onClick={() => { setModoAno(!modoAno); onChange(""); }}
          title={modoAno ? "Informar data completa" : "Não sei a data exata — informar só o ano"}
          style={{ fontSize: "10px", padding: "4px 8px", whiteSpace: "nowrap" }}
        >
          {modoAno ? <><i className="ti ti-calendar" aria-hidden="true"></i> Data completa</> : <><i className="ti ti-calendar-off" aria-hidden="true"></i> Só o ano</>}
        </button>
      </div>
      {soAno && <div style={{ fontSize: "10px", color: "var(--color-text-tertiary)", marginTop: "2px" }}>Ano aproximado — cálculos de reforço usam 1º de julho como referência</div>}
    </div>
  );
}

function VacinasTab({ patient, consulta, updateConsulta }) {
  const vac = consulta.vacinas || {};
  const setVacField = (nome, campo, v) => {
    updateConsulta(p => {
      const vacinaAtual = { ...((p.vacinas || {})[nome] || {}), [campo]: v };
      const sugestao = VACINA_SUGESTOES[nome] && VACINA_SUGESTOES[nome][campo];
      const dataValida = v && /^\d{4}-\d{2}-\d{2}$/.test(v) && parseInt(v.slice(0, 4), 10) >= 2015;
      if (sugestao && dataValida && !vacinaAtual[sugestao.campoDestino]) {
        const sugerida = addMonths(v, sugestao.meses);
        if (sugerida) vacinaAtual[sugestao.campoDestino] = sugerida;
      }
      return { ...p, vacinas: { ...p.vacinas, [nome]: vacinaAtual } };
    });
  };
  return (
    <div>
      <SectionCard title="Situação vacinal" icon="ti-vaccine">
        {(() => {
          const hoje = new Date();
          const alertasVac = [];

          // Influenza — anual (12 meses)
          if (vac.influenza?.dose) {
            const meses = mesesDesde(vac.influenza.dose, hoje);
            if (meses !== null && meses >= 12) {
              alertasVac.push({ nome: "Influenza", msg: `Última dose há ${meses} meses (${fmtDate(vac.influenza.dose)}) — vencida, dose anual recomendada.` });
            }
          }

          // COVID-19 — reforço a cada 6 meses (idosos)
          if (vac.covid?.dose) {
            const meses = mesesDesde(vac.covid.dose, hoje);
            if (meses !== null && meses >= 6) {
              alertasVac.push({ nome: "COVID-19", msg: `Última dose há ${meses} meses (${fmtDate(vac.covid.dose)}) — reforço recomendado a cada 6 meses em idosos.` });
            }
          }

          // dTpa — reforço a cada 10 anos
          if (vac.dtpa?.reforco) {
            const anos = mesesDesde(vac.dtpa.reforco, hoje);
            if (anos !== null && anos >= 120) {
              alertasVac.push({ nome: "dTpa", msg: `Último reforço há ${Math.floor(anos/12)} anos (${fmtDate(vac.dtpa.reforco)}) — vencido, reforço a cada 10 anos.` });
            }
          }

          // Herpes-zóster — dose única (recombinante) ou reforço se vivo atenuada
          if (vac.vzr?.dose2 === undefined && vac.vzr?.dose1) {
            const meses = mesesDesde(vac.vzr.dose1, hoje);
            if (meses !== null && meses >= 3 && !vac.vzr?.dose2) {
              alertasVac.push({ nome: "Herpes-zóster", msg: `1ª dose há ${meses} meses (${fmtDate(vac.vzr.dose1)}) — verificar se 2ª dose (2–6 meses após) foi aplicada.` });
            }
          }

          if (alertasVac.length === 0) return null;
          return (
            <div style={{ marginBottom: "12px" }}>
              {alertasVac.map((a, i) => (
                <Alert key={i} type="warning">⚠ <strong>{a.nome}</strong>: {a.msg}</Alert>
              ))}
            </div>
          );
        })()}
        <p style={{ fontSize: "12px", color: "var(--color-text-tertiary)", marginTop: 0 }}>Campos de data conforme o esquema completo de cada vacina (calendário de vacinação do idoso). Ao preencher uma dose, a próxima data é sugerida automaticamente — você pode ajustar livremente.</p>

        <div style={{ marginBottom: "16px" }}>
          <div style={{ fontWeight: 500, fontSize: "14px", marginBottom: "6px" }}>Influenza (dose anual)</div>
          <Row cols="repeat(2, 1fr)">
            <Field label="Última dose"><CampoDataOuAno value={vac.influenza?.dose || ""} onChange={v => setVacField("influenza", "dose", v)} /></Field>
            <Field label="Próximo reforço (sugerido)"><CampoDataOuAno value={vac.influenza?.reforco || ""} onChange={v => setVacField("influenza", "reforco", v)} /></Field>
          </Row>
        </div>

        <div style={{ marginBottom: "16px" }}>
          <div style={{ fontWeight: 500, fontSize: "14px", marginBottom: "6px" }}>COVID-19 (reforço a cada 6 meses)</div>
          <Row cols="repeat(2, 1fr)">
            <Field label="Dose"><CampoDataOuAno value={vac.covid?.dose || ""} onChange={v => setVacField("covid", "dose", v)} /></Field>
            <Field label="Próximo reforço (sugerido, 6 meses)"><CampoDataOuAno value={vac.covid?.reforco || ""} onChange={v => setVacField("covid", "reforco", v)} /></Field>
          </Row>
        </div>

        <div style={{ marginBottom: "16px" }}>
          <div style={{ fontWeight: 500, fontSize: "14px", marginBottom: "6px" }}>Pneumocócica</div>
          <Field label="VPC20 (dose única)"><CampoDataOuAno value={vac.pneumo?.vpc20 || ""} onChange={v => setVacField("pneumo", "vpc20", v)} /></Field>
          <p style={{ fontSize: "11px", color: "var(--color-text-tertiary)", margin: "0 0 8px" }}>Se indisponibilidade de VPC20:</p>
          <Row cols="repeat(3, 1fr)">
            <Field label="VPC13/15"><CampoDataOuAno value={vac.pneumo?.vpc13 || ""} onChange={v => setVacField("pneumo", "vpc13", v)} /></Field>
            <Field label="VPP23 (sugerido, após 2m)"><CampoDataOuAno value={vac.pneumo?.vpp23_1 || ""} onChange={v => setVacField("pneumo", "vpp23_1", v)} /></Field>
            <Field label="VPP23 (sugerido, reforço 5a)"><CampoDataOuAno value={vac.pneumo?.vpp23_2 || ""} onChange={v => setVacField("pneumo", "vpp23_2", v)} /></Field>
          </Row>
        </div>

        <div style={{ marginBottom: "16px" }}>
          <div style={{ fontWeight: 500, fontSize: "14px", marginBottom: "6px" }}>dT / dTpa</div>
          <p style={{ fontSize: "11px", color: "var(--color-text-tertiary)", margin: "0 0 8px" }}>Sem esquema prévio:</p>
          <Row cols="repeat(3, 1fr)">
            <Field label="dT (1ª dose)"><CampoDataOuAno value={vac.dtpa?.dt1 || ""} onChange={v => setVacField("dtpa", "dt1", v)} /></Field>
            <Field label="dT (sugerido, após 2m)"><CampoDataOuAno value={vac.dtpa?.dt2 || ""} onChange={v => setVacField("dtpa", "dt2", v)} /></Field>
            <Field label="dTpa (sugerido, após 2m da última)"><CampoDataOuAno value={vac.dtpa?.dtpa1 || ""} onChange={v => setVacField("dtpa", "dtpa1", v)} /></Field>
          </Row>
          <p style={{ fontSize: "11px", color: "var(--color-text-tertiary)", margin: "8px 0" }}>Com esquema prévio:</p>
          <Field label="dTpa (reforço sugerido a cada 10 anos)"><CampoDataOuAno value={vac.dtpa?.reforco || ""} onChange={v => setVacField("dtpa", "reforco", v)} /></Field>
        </div>

        <div style={{ marginBottom: "16px" }}>
          <div style={{ fontWeight: 500, fontSize: "14px", marginBottom: "6px" }}>Hepatite B</div>
          <Row cols="repeat(3, 1fr)">
            <Field label="1ª dose"><CampoDataOuAno value={vac.hepB?.dose1 || ""} onChange={v => setVacField("hepB", "dose1", v)} /></Field>
            <Field label="2ª dose (sugerido, após 1 mês)"><CampoDataOuAno value={vac.hepB?.dose2 || ""} onChange={v => setVacField("hepB", "dose2", v)} /></Field>
            <Field label="3ª dose (sugerido, após 6 meses da 1ª)"><CampoDataOuAno value={vac.hepB?.dose3 || ""} onChange={v => setVacField("hepB", "dose3", v)} /></Field>
          </Row>
        </div>

        <div style={{ marginBottom: "16px" }}>
          <div style={{ fontWeight: 500, fontSize: "14px", marginBottom: "6px" }}>Vírus sincicial respiratório (VSR) — dose única</div>
          <Field label="Dose"><CampoDataOuAno value={vac.vsr?.dose || ""} onChange={v => setVacField("vsr", "dose", v)} /></Field>
        </div>

        <div>
          <div style={{ fontWeight: 500, fontSize: "14px", marginBottom: "6px" }}>Herpes-zóster (VZR recombinante)</div>
          <Row cols="repeat(2, 1fr)">
            <Field label="1ª dose"><CampoDataOuAno value={vac.vzr?.dose1 || ""} onChange={v => setVacField("vzr", "dose1", v)} /></Field>
            <Field label="2ª dose (sugerido, após 2 meses)"><CampoDataOuAno value={vac.vzr?.dose2 || ""} onChange={v => setVacField("vzr", "dose2", v)} /></Field>
          </Row>
        </div>
      </SectionCard>
    </div>
  );
}

// Verifica se um valor clínico está dentro de faixa plausível — alerta sem bloquear
function verificarPlausibilidade(tipo, valor) {
  if (!valor) return null;
  const limites = {
    peso: { min: 20, max: 250, unidade: "kg" },
    pa_sistolica: { min: 50, max: 260, unidade: "mmHg" },
    pa_diastolica: { min: 30, max: 160, unidade: "mmHg" },
    fc: { min: 25, max: 220, unidade: "bpm" },
    temp: { min: 32, max: 42, unidade: "°C" },
    sato2: { min: 50, max: 100, unidade: "%" },
    hgt: { min: 20, max: 700, unidade: "mg/dL" },
    altura: { min: 1.0, max: 2.2, unidade: "m" },
  };
  const lim = limites[tipo];
  if (!lim) return null;
  const num = parseFloat(String(valor).replace(",", "."));
  if (isNaN(num)) return null;
  if (num < lim.min || num > lim.max) {
    return `⚠ Valor ${num}${lim.unidade} fora da faixa plausível (${lim.min}–${lim.max}${lim.unidade}) — confira se não é erro de digitação`;
  }
  return null;
}

function ExameTab({ consulta, updateConsulta, patient, todasConsultas }) {
  const e = consulta.exameFisico || {};
  const set = (k, v) => updateConsulta(p => ({ ...p, exameFisico: { ...p.exameFisico, [k]: v } }));
  const sexo = patient?.ident?.sexo;
  const F = sexo === "F";

  // Consulta anterior para copiar exame físico
  const consultaAnterior = (() => {
    if (!todasConsultas) return null;
    const sorted = [...todasConsultas].filter(c => !c.deletedAt && c.id !== consulta.id).sort((a, b) => new Date(b.data) - new Date(a.data));
    return sorted[0] || null;
  })();

  function copiarExameFisico() {
    if (!consultaAnterior?.exameFisico) return;
    const { peso, hgt, paSentado, paEmPe, fc, sato2, fr, temp, eva, ...segmentar } = consultaAnterior.exameFisico;
    // Copia apenas o segmentar (não copia sinais vitais)
    updateConsulta(p => ({ ...p, exameFisico: { ...p.exameFisico, ...segmentar } }));
  }

  // Perfil do paciente para metas
  const aga = consulta.aga || {};
  const frailScore = Object.values(aga.frail || {}).filter(Boolean).length;
  const ehFragil = frailScore >= 3;
  const ativos = PROBLEMAS.filter(p => consulta.problemas && consulta.problemas[p]);
  const nComorbidades = ativos.length + (consulta.problemasCustom || []).filter(c => c.checked).length;
  const ehMultimorbido = nComorbidades >= 3;
  const idade = calcIdade(patient?.ident?.dn);
  const idade80 = idade != null && idade >= 80;
  const temDAC = consulta.problemas?.["DAC"];
  const temHASLocal = consulta.problemas?.["HAS"];

  // Meta de PA — prioridade: DAC > HAS > geral; sempre mostra meta frágil e robusta
  let metaPA, perfilPA, metaPAFragil, metaPARobusto;
  metaPAFragil = "< 150/90 mmHg";
  metaPARobusto = temDAC ? "< 130/80 mmHg (DAC: reduz eventos)" : idade80 ? "< 140/90 mmHg" : "< 130/80 mmHg";
  if (ehFragil) {
    metaPA = metaPAFragil; perfilPA = "Idoso frágil";
  } else if (temDAC) {
    metaPA = "< 130/80 mmHg"; perfilPA = "DAC estabelecida";
  } else if (idade80) {
    metaPA = "< 140/90 mmHg"; perfilPA = "Idoso ≥ 80 anos";
  } else {
    metaPA = "< 130/80 mmHg"; perfilPA = "Idoso robusto";
  }

  // Verifica PA atual e rastreio de HAS secundária
  const paValor = e.paSentado || "";
  let alertaPA = null;
  let alertaHASSecundaria = false;
  if (paValor) {
    const match = paValor.match(/(\d+)\s*[xX\/]\s*(\d+)/);
    if (match) {
      const sis = parseInt(match[1]);
      const dia = parseInt(match[2]);
      const metaMatch = metaPA.match(/(\d+)\/(\d+)/);
      if (metaMatch) {
        const metaSis = parseInt(metaMatch[1]);
        const metaDia = parseInt(metaMatch[2]);
        if (sis >= metaSis || dia >= metaDia) {
          alertaPA = `⚠ PA acima da meta para ${perfilPA}: ${metaPA}`;
          // Alerta de rastreio de HAS secundária se for hipertenso com PA fora da meta
          if (consulta.problemas?.["HAS"]) alertaHASSecundaria = true;
        }
      }
    }
  }

  // H2FPEF Score — probabilidade de ICFEp
  const icfepScore = (() => {
    const prob = consulta.problemas || {};
    const custom = (consulta.problemasCustom || []).filter(c => c.checked).map(c => c.nome.toLowerCase());
    const temIC = prob["Insuficiência cardíaca"] || prob["IC"] || custom.some(c => /insufici.ncia card/.test(c));
    if (!temIC) return null;
    const idade = calcIdade(patient?.ident?.dn);
    const aga = consulta.aga || {};
    const peso = parseFloat(aga.peso || e.peso || 0);
    const altura = parseFloat(aga.altura || 0);
    const imc = peso && altura ? peso / (altura * altura) : null;
    const meds = expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase();
    const temFA = prob["FA"] || prob["Flutter atrial"];
    const temHAS = prob["HAS"];
    const numAntihiper = (meds.match(/losartana|enalapril|captopril|ramipril|valsartana|anlodipino|hidroclorotiazida|furosemida|indapamida|metoprolol|atenolol|carvedilol|bisoprolol|amlodipino/g) || []).length;
    const mPA2 = paValor.match(/(\d+)/);
    const PAS = mPA2 ? parseInt(mPA2[1]) : null;
    let score = 0; const fatores = [];
    if (imc && imc >= 30) { score += 2; fatores.push(`IMC ≥ 30 (${imc.toFixed(1)}): +2`); }
    if (temHAS && numAntihiper >= 2) { score += 1; fatores.push(`≥ 2 anti-HAS: +1`); }
    if (temFA) { score += 3; fatores.push("FA: +3"); }
    if (idade && idade > 60) { score += 1; fatores.push(`Idade > 60a: +1`); }
    if (PAS && PAS >= 140) { score += 1; fatores.push(`PA elevada: +1`); }
    if (prob["DM2"]) { score += 1; fatores.push("DM2: +1"); }
    const probICFEp = score <= 1 ? "Baixa (<10%)" : score <= 5 ? "Intermediária (10–90%)" : "Alta (>90%)";
    const cor = score <= 1 ? "success" : score <= 5 ? "warning" : "danger";
    return { score, probICFEp, cor, fatores };
  })();

  const geralPadrao = F
    ? "EG bom, consciente, orientada, eupneica, corada, hidratada, anictérica, acianótica, afebril ao toque."
    : "EG bom, consciente, orientado, eupneico, corado, hidratado, anictérico, acianótico, afebril ao toque.";
  const acvPadrao = "RCR em 2T, BNF, S/S.";
  const arPadrao = "MV+ em AHT, S/RA.";
  const abdPadrao = "Semigloboso, depressível, normotimpânico, indolor à palpação superficial e profunda, sem VMG ou massas palpáveis, RHA+.";
  const extPadrao = "Sem edemas, TEC 2s, panturrilhas livres.";
  const snPadrao = F
    ? "Glasgow 15, PIFR, sem déficits focais, sem sinais meníngeos."
    : "Glasgow 15, PIFR, sem déficits focais, sem sinais meníngeos.";
  const pelePadrao = F
    ? "Normocorada, hidratada, íntegra."
    : "Xerótica, íntegra.";

  const campos = [
    ["geral", "Geral", geralPadrao],
    ["acv", "ACV", acvPadrao],
    ["ar", "AR", arPadrao],
    ["abd", "ABD", abdPadrao],
    ["ext", "EXT", extPadrao],
    ["sn", "SN", snPadrao],
    ["pele", "Pele", pelePadrao],
    ["outros", "Outros", ""],
  ];

  return (
    <div>
      <SectionCard compact title="Sinais vitais" icon="ti-heartbeat">
        <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "8px", padding: "8px 10px", background: "var(--color-background-secondary)", borderRadius: "6px" }}>
          🎯 <strong>Meta de PA — {perfilPA}:</strong> {metaPA}
          {!ehFragil && (
            <span style={{ marginLeft: "8px", color: "var(--color-text-tertiary)" }}>· Se frágil: {metaPAFragil}</span>
          )}
          {ehFragil && (
            <span style={{ marginLeft: "8px", color: "var(--color-text-tertiary)" }}>· Se robusto: {metaPARobusto}</span>
          )}
        </div>
        {alertaPA && <Alert type="warning">{alertaPA}</Alert>}
        {icfepScore && (
          <div style={{ background: `var(--color-background-${icfepScore.cor})`, border: `0.5px solid var(--color-border-${icfepScore.cor})`, borderRadius: "8px", padding: "10px 14px", fontSize: "13px", marginBottom: "8px" }}>
            <div style={{ fontWeight: 700, color: `var(--color-text-${icfepScore.cor})`, marginBottom: "4px" }}>
              🫀 H2FPEF Score: {icfepScore.score} — Probabilidade de ICFEp: {icfepScore.probICFEp}
            </div>
            <div style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>{icfepScore.fatores.join(" · ")}</div>
            <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginTop: "4px" }}>Reddy et al., JACC 2018 · Confirmar com ecocardiograma (E/e', PSAP, volume atrial)</div>
          </div>
        )}
        {alertaHASSecundaria && (
          <div style={{ background: "var(--color-background-warning)", border: "0.5px solid var(--color-border-warning)", borderRadius: "8px", padding: "12px 14px", fontSize: "13px", marginBottom: "10px" }}>
            <div style={{ fontWeight: 700, color: "var(--color-text-warning)", marginBottom: "8px" }}>
              ⚠ Considerar rastreio de Hipertensão Arterial Secundária
            </div>
            <div style={{ color: "var(--color-text-primary)", lineHeight: 1.7 }}>
              <div style={{ fontWeight: 600, marginBottom: "2px" }}>📋 Investigação inicial:</div>
              <div>• Ur, Cr, Na, K, Ca, PTH, Vit D, EAS, RAC (relação albumina/creatinina), USG rins e VVUU</div>
              <div>• TSH, T4 livre</div>
              <div style={{ fontWeight: 600, marginTop: "6px", marginBottom: "2px" }}>📋 Hiperaldosteronismo primário:</div>
              <div>• Aldosterona plasmática, Atividade de renina plasmática, Relação aldosterona/renina</div>
              <div style={{ fontWeight: 600, marginTop: "6px", marginBottom: "2px" }}>📋 Feocromocitoma:</div>
              <div>• Metanefrinas plasmáticas ou urinárias de 24h</div>
              <div style={{ fontWeight: 600, marginTop: "6px", marginBottom: "2px" }}>📋 HAS renovascular:</div>
              <div>• Doppler de artérias renais</div>
              <div style={{ fontWeight: 600, marginTop: "6px", marginBottom: "2px" }}>📋 Síndrome da Apneia Obstrutiva do Sono (SAOS):</div>
              <div>• Polissonografia</div>
              <div style={{ fontWeight: 600, marginTop: "6px", marginBottom: "2px" }}>📋 Síndrome de Cushing:</div>
              <div>• Cortisol sérico 8–9h após supressão com Dexametasona 1mg às 23h</div>
            </div>
          </div>
        )}
        <Row compact cols="repeat(3, 1fr)">
          <Field compact label="PA sentado (mmHg)">
            <input value={e.paSentado || ""} onChange={ev => set("paSentado", ev.target.value)} placeholder="ex: 130/80" />
            {(() => {
              const m = (e.paSentado || "").match(/(\d+)\s*[xX\/]\s*(\d+)/);
              if (!m) return null;
              const avisoSis = verificarPlausibilidade("pa_sistolica", m[1]);
              const avisoDia = verificarPlausibilidade("pa_diastolica", m[2]);
              return (avisoSis || avisoDia) ? <div style={{ fontSize: "11px", color: "var(--color-text-danger)", marginTop: "3px" }}>{avisoSis || avisoDia}</div> : null;
            })()}
          </Field>
          <Field compact label="PA em pé após 3 min (mmHg)" hint="Triagem de hipotensão ortostática"><input value={e.paEmPe || ""} onChange={ev => set("paEmPe", ev.target.value)} placeholder="ex: 120/75" /></Field>
          <Field compact label="FC (bpm)">
            <input value={e.fc || ""} onChange={ev => set("fc", ev.target.value)} />
            {(() => { const a = verificarPlausibilidade("fc", e.fc); return a ? <div style={{ fontSize: "11px", color: "var(--color-text-danger)", marginTop: "3px" }}>{a}</div> : null; })()}
          </Field>
        </Row>
        <Row compact cols="repeat(3, 1fr)">
          <Field compact label="SatO2 (%)"><input value={e.sato2 || ""} onChange={ev => set("sato2", ev.target.value)} /></Field>
          <Field compact label="FR (irpm)"><input value={e.fr || ""} onChange={ev => set("fr", ev.target.value)} /></Field>
          <Field compact label="Temp (°C)"><input value={e.temp || ""} onChange={ev => set("temp", ev.target.value)} /></Field>
        </Row>
        <Row compact cols="repeat(2, 1fr)">
          <Field compact label="Peso (kg)" hint="Aferido na consulta — sincronizado automaticamente com a AGA">
            <input value={e.peso || ""} onChange={ev => {
              const v = ev.target.value;
              updateConsulta(p => ({ ...p, exameFisico: { ...p.exameFisico, peso: v }, aga: { ...p.aga, peso: v } }));
            }} />
            {(() => { const a = verificarPlausibilidade("peso", e.peso); return a ? <div style={{ fontSize: "11px", color: "var(--color-text-danger)", marginTop: "3px" }}>{a}</div> : null; })()}
          </Field>
          <Field compact label="HGT (mg/dL)"><input value={e.hgt || ""} onChange={ev => set("hgt", ev.target.value)} /></Field>
        </Row>
        <Field compact label="Dor (EVA 0–10)" hint="0 = sem dor · 10 = pior dor imaginável">
          <div style={{ display: "flex", alignItems: "center", gap: "12px" }}>
            <input
              type="number" min="0" max="10" step="1"
              value={e.eva ?? ""}
              onChange={ev => {
                const v = ev.target.value;
                if (v === "" || (parseInt(v) >= 0 && parseInt(v) <= 10)) set("eva", v);
              }}
              style={{ maxWidth: "80px", fontSize: "18px", fontWeight: 700, textAlign: "center" }}
            />
            {e.eva !== "" && e.eva !== undefined && (
              <span style={{
                fontSize: "13px", fontWeight: 600,
                color: e.eva >= 7 ? "var(--color-text-danger)" : e.eva >= 4 ? "var(--color-text-warning)" : "var(--color-text-success)"
              }}>
                {e.eva >= 7 ? "Dor intensa" : e.eva >= 4 ? "Dor moderada" : e.eva > 0 ? "Dor leve" : "Sem dor"}
              </span>
            )}
          </div>
        </Field>
        {(() => {
          // Hipotensão ortostática: queda ≥ 20 sistólica ou ≥ 10 diastólica
          const mSentado = (e.paSentado || "").match(/(\d+)\s*[xX\/]\s*(\d+)/);
          const mEmp = (e.paEmPe || "").match(/(\d+)\s*[xX\/]\s*(\d+)/);
          if (!mSentado || !mEmp) return null;
          const quedaSis = parseInt(mSentado[1]) - parseInt(mEmp[1]);
          const quedaDia = parseInt(mSentado[2]) - parseInt(mEmp[2]);
          if (quedaSis >= 20 || quedaDia >= 10) {
            return (
              <div style={{ background: "var(--color-background-danger)", border: "0.5px solid var(--color-border-danger)", borderRadius: "8px", padding: "10px 14px", fontSize: "13px", marginBottom: "10px" }}>
                <div style={{ fontWeight: 700, color: "var(--color-text-danger)", marginBottom: "4px" }}>
                  ⚠ Hipotensão Ortostática detectada
                </div>
                <div>Queda de {quedaSis > 0 ? quedaSis : 0} mmHg sistólica e {quedaDia > 0 ? quedaDia : 0} mmHg diastólica ao ortostatismo.</div>
                <div style={{ marginTop: "6px", fontSize: "12px" }}>
                  <strong>Causas a investigar:</strong> hipovolemia, medicamentos (anti-hipertensivos, diuréticos, alfa-bloqueadores, antidepressivos), neuropatia autonômica, Parkinson, insuficiência adrenal.<br />
                  <strong>Conduta:</strong> revisar medicações, orientar hidratação, levantar devagar, meias de compressão, elevar cabeceira da cama 30°.
                </div>
              </div>
            );
          }
          return null;
        })()}
      </SectionCard>
      <SectionCard compact title="Exame físico segmentar" icon="ti-stethoscope">
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "8px" }}>
          <p style={{ fontSize: "12px", color: "var(--color-text-tertiary)", margin: 0 }}>
            Achados padrão pré-preenchidos conforme sexo {sexo ? `(${F ? "Feminino" : "Masculino"})` : "— informe o sexo na aba Identificação"} — edite conforme o exame real.
          </p>
          {consultaAnterior?.exameFisico && (
            <button onClick={copiarExameFisico} style={{ fontSize: "12px", whiteSpace: "nowrap", display: "flex", alignItems: "center", gap: "4px", padding: "4px 10px" }}>
              <i className="ti ti-copy" aria-hidden="true"></i>Sem novidades (copiar anterior)
            </button>
          )}
        </div>
        {campos.map(([k, label, padrao]) => (
          <Field key={k} label={label}>
            <textarea rows={2} value={e[k] !== undefined ? e[k] : padrao} onChange={ev => set(k, ev.target.value)} placeholder={k === "outros" ? "Outros achados relevantes..." : undefined} />
          </Field>
        ))}
      </SectionCard>
    </div>
  );
}

// ============================================================
// RACIOCÍNIO CLÍNICO ASSISTIDO — padrões multissistêmicos
// ============================================================
function detectarPadroesMultissistemicos(consulta, patient) {
  const labs = garantirString(consulta.labsTexto).toLowerCase();
  const prob = consulta.problemas || {};
  const custom = (consulta.problemasCustom || []).filter(c => c.checked).map(c => c.nome.toLowerCase());
  const aga = consulta.aga || {};
  const queixas = garantirString(consulta.queixas).toLowerCase();

  // Sintomas marcados no ISDA também contam para a detecção de padrões, mesmo
  // que não estejam escritos no texto livre de queixas.
  const isdaTexto = (() => {
    const isda = consulta.isda || {};
    const itens = [];
    Object.values(isda).forEach(sistema => {
      Object.entries(sistema || {}).forEach(([item, valor]) => {
        if (item !== "_obs" && valor) itens.push(item);
      });
    });
    return itens.join(" | ").toLowerCase();
  })();

  function tem(...termos) { return termos.some(t => labs.includes(t) || temSemNegacao(consulta.queixas || "", t) || isdaTexto.includes(t)); }
  function temValorBaixo(regex, limite) {
    const m = labs.match(regex);
    if (!m) return false;
    return parseFloat(m[1].replace(",", ".")) < limite;
  }

  const padroes = [];

  // Insuficiência adrenal: hipotireoidismo + constipação + fraqueza + hiponatremia
  const temHipotireoidismo = prob["Hipotireoidismo"];
  const temConstipacao = aga.constipacao === "sim" || tem("constipação", "constipacao");
  const temFraqueza = tem("fraqueza", "cansaço", "fadiga", "astenia");
  const temHiponatremia = temValorBaixo(/\b(?:na|s[oó]dio)\b[^\d]*(\d+)/i, 135);
  if (temHipotireoidismo && temConstipacao && temFraqueza && temHiponatremia) {
    padroes.push({
      titulo: "Possível Insuficiência Adrenal",
      achados: ["Hipotireoidismo conhecido", "Constipação", "Fraqueza/fadiga", "Hiponatremia"],
      sugestao: "Considerar dosagem de cortisol basal (8h) e ACTH — a combinação de hipotireoidismo + hiponatremia + fraqueza pode mascarar insuficiência adrenal concomitante (síndrome poliglandular autoimune tipo 2).",
    });
  }

  // Hipercalcemia + confusão + constipação + poliúria: síndrome hipercalcêmica
  const mCa = labs.match(/(?:\bca\b(?!\s*[-\s]?(?:125|19-9|15-3|72-4|72\.4))|cálcio)[^\d]*(\d+[,.]\d+|\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const caVal = mCa ? parseFloat(mCa[1].replace(",",".")) : null;
  const temConfusao = tem("confusão", "confusao", "desorientação", "desorientacao");
  const temPoliuria = tem("poliúria", "poliuria", "urina muito", "sede excessiva");
  if (caVal && caVal > 10.5 && (temConfusao || temPoliuria) && temConstipacao) {
    padroes.push({
      titulo: "Síndrome Hipercalcêmica",
      achados: [`Cálcio elevado (${caVal})`, temConfusao ? "Confusão" : "", temPoliuria ? "Poliúria" : "", "Constipação"].filter(Boolean),
      sugestao: "Investigar causa: PTH, eletroforese de proteínas (mieloma), rastreio de neoplasia oculta, vitamina D. 'Stones, bones, groans, psychiatric overtones'.",
    });
  }

  // Anemia + macrocitose + declínio cognitivo: deficiência de B12
  const mB12 = labs.match(/(?:b12|vitamina\s*b12)[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const b12Val = mB12 ? parseInt(mB12[1]) : null;
  const temDeclinioCognitivo = !aga.semQueixasCognitivas || tem("memória", "memoria", "esquecimento");
  const mHb = labs.match(/\b(?:hb|hemoglobina)\b[^\d]*(\d+[,.]\d+|\d+)\b(?!\s*a1c)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const hbVal = mHb ? parseFloat(mHb[1].replace(",",".")) : null;
  if (b12Val && b12Val < 300 && hbVal && hbVal < 12 && temDeclinioCognitivo) {
    padroes.push({
      titulo: "Anemia Macrocítica + Declínio Cognitivo — Suspeita de Deficiência de B12",
      achados: [`B12 baixa (${b12Val})`, `Anemia (Hb ${hbVal})`, "Queixa cognitiva"],
      sugestao: "Causa reversível de declínio cognitivo. Solicitar VCM, homocisteína, ácido metilmalônico se disponível. Repor B12 e reavaliar cognição em 3 meses.",
    });
  }

  // Hipotireoidismo + dislipidemia refratária + fraqueza muscular
  const temDislipidemia = prob["Dislipidemia"];
  const mCK = labs.match(/\b(?:cpk|ck)\b[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const ckVal = mCK ? parseInt(mCK[1]) : null;
  if (temHipotireoidismo && temDislipidemia && temFraqueza && ckVal && ckVal > 200) {
    padroes.push({
      titulo: "Miopatia Hipotireoidea",
      achados: ["Hipotireoidismo", "Dislipidemia", "Fraqueza muscular", `CK elevada (${ckVal})`],
      sugestao: "Ajustar dose de levotiroxina antes de atribuir miopatia à estatina. TSH descompensado pode causar CK elevada e mialgia — repetir TSH e CK após otimização da reposição hormonal.",
    });
  }

  // Depressão refratária + fadiga + constipação + intolerância ao frio: hipotireoidismo não diagnosticado
  const mTSH = labs.match(/(?:tsh)[^\d]*(\d+[,.]\d+|\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const tshVal = mTSH ? parseFloat(mTSH[1].replace(",",".")) : null;
  const temDepressao = prob["Transtorno depressivo"] || tem("tristeza", "depressão", "depressao");
  const temIntoleranciaFrio = tem("frio", "intolerância ao frio");
  if (!temHipotireoidismo && temDepressao && temFraqueza && (temConstipacao || temIntoleranciaFrio) && (!tshVal || tshVal > 4.5)) {
    padroes.push({
      titulo: "Possível Hipotireoidismo Não Diagnosticado",
      achados: ["Sintomas depressivos", "Fadiga", temConstipacao ? "Constipação" : "Intolerância ao frio"],
      sugestao: "Padrão sugestivo de hipotireoidismo mascarado como depressão — se TSH não estiver nos labs recentes, solicitar TSH e T4 livre antes de escalonar tratamento antidepressivo.",
    });
  }

  // Quedas + hipotensão ortostática + polifarmácia + tontura: síndrome de fragilidade cardiovascular
  const numMeds = garantirString(consulta.medicacoesTexto).split("\n").filter(l => l.trim()).length;
  const temTontura = tem("tontura", "tonto", "vertigem");
  if (aga.quedas === "sim" && temTontura && numMeds >= 5) {
    padroes.push({
      titulo: "Síndrome de Fragilidade Cardiovascular (queda + polifarmácia)",
      achados: ["Quedas relatadas", "Tontura", `Polifarmácia (${numMeds} medicamentos)`],
      sugestao: "Investigar hipotensão ortostática (medir PA deitado/em pé), revisar anti-hipertensivos e psicotrópicos, considerar Holter se suspeita de arritmia.",
    });
  }

  // Síndrome metabólica: obesidade + HAS + DM2 + dislipidemia
  const temObesidade = tem("obesidade", "sobrepeso") || prob["Obesidade"];
  const temHAS = prob["HAS"];
  const temDM2 = prob["DM2"];
  const criteriosMetabolicos = [temObesidade, temHAS, temDM2, temDislipidemia].filter(Boolean).length;
  if (criteriosMetabolicos >= 3) {
    padroes.push({
      titulo: "Síndrome Metabólica",
      achados: [temObesidade && "Obesidade/sobrepeso", temHAS && "HAS", temDM2 && "DM2", temDislipidemia && "Dislipidemia"].filter(Boolean),
      sugestao: "Combinação de 3+ componentes de síndrome metabólica — reforçar abordagem conjunta (dieta, atividade física) e rastrear esteatose hepática (USG abdome) e risco cardiovascular global.",
    });
  }

  // Polifarmácia + declínio funcional: possível cascata iatrogênica
  const aivdCount = Object.values(aga.aivd || {}).filter(Boolean).length;
  const abvdCount = Object.values(aga.abvd || {}).filter(Boolean).length;
  const temDeclinioFuncional = (aivdCount > 0 && aivdCount < 9) || (abvdCount > 0 && abvdCount < 6);
  if (numMeds >= 8 && temDeclinioFuncional) {
    padroes.push({
      titulo: "Possível Cascata Iatrogênica (polifarmácia + declínio funcional)",
      achados: [`Polimedicação (${numMeds} medicamentos)`, `AIVD ${aivdCount}/9`, `ABVD ${abvdCount}/6`],
      sugestao: "Polifarmácia acentuada associada a perda de funcionalidade — revisar criticamente cada medicação (critérios STOPP/START), investigar se algum efeito adverso está sendo tratado com nova medicação em vez de suspender a causadora.",
    });
  }

  // Sarcopenia + desnutrição + fragilidade: síndrome de exaustão
  const forcaNum = parseFloat(aga.testeForca);
  const circNum = parseFloat(aga.circPanturrilha);
  const sexoPacientePadrao = patient?.ident?.sexo || "";
  const temSarcopenia = (!isNaN(forcaNum) && (sexoPacientePadrao === "M" ? forcaNum < 27 : forcaNum < 16)) || (!isNaN(circNum) && circNum < 31);
  const imcCalc = parseFloat(calcIMC(aga.peso, aga.altura));
  const temBaixoPeso = !isNaN(imcCalc) && imcCalc <= 22;
  const frailScorePad = Object.values(aga.frail || {}).filter(Boolean).length;
  if (temSarcopenia && temBaixoPeso && frailScorePad >= 3) {
    padroes.push({
      titulo: "Síndrome de Exaustão Geriátrica (sarcopenia + desnutrição + fragilidade)",
      achados: ["Sarcopenia provável", `IMC baixo (${imcCalc})`, "Fragilidade (FRAIL ≥3)"],
      sugestao: "Combinação de alto risco para desfechos adversos — priorizar avaliação nutricional urgente, suporte proteico-calórico, fisioterapia motora e investigar causas reversíveis de perda de peso (disfagia, depressão, neoplasia oculta).",
    });
  }

  // Anemia + DRC + fadiga: possível anemia da doença renal crônica
  const temDRC = prob["DRC"];
  if (temDRC && hbVal && hbVal < 11 && temFraqueza) {
    padroes.push({
      titulo: "Possível Anemia da Doença Renal Crônica",
      achados: [`DRC conhecida`, `Anemia (Hb ${hbVal})`, "Fadiga"],
      sugestao: "Investigar ferritina, saturação de transferrina e considerar eritropoetina se anemia normocítica normocrômica sem outra causa identificada — comum em DRC estágio 3b+.",
    });
  }

  // Confusão aguda + febre + sintomas urinários: delirium por ITU
  const temFebre = tem("febre", "febril");
  const temSintomaUrinario = tem("disúria", "urina turva", "urina com odor", "polaciúria", "urgência urinária");
  if (temConfusao && (temFebre || temSintomaUrinario)) {
    padroes.push({
      titulo: "Possível Delirium Secundário a ITU",
      achados: ["Confusão aguda", temFebre ? "Febre" : "Sintomas urinários"],
      sugestao: "ITU é causa muito comum de delirium em idosos, podendo cursar sem sintomas urinários típicos — solicitar EAS/urocultura e avaliar outras causas de delirium concomitantemente (fármacos, retenção urinária, constipação).",
    });
  }

  return padroes;
}

function ExamesTab({ consulta, updateConsulta, patient }) {
  // Perfil para meta de HbA1c
  const temDM2 = consulta.problemas?.["DM2"];
  const aga = consulta.aga || {};
  const frailScore = Object.values(aga.frail || {}).filter(Boolean).length;
  const ehFragil = frailScore >= 3;
  const ativos = PROBLEMAS.filter(p => consulta.problemas && consulta.problemas[p]);
  const nComorbidades = ativos.length + (consulta.problemasCustom || []).filter(c => c.checked).length;
  const ehMultimorbido = nComorbidades >= 3;
  const labs = consulta.labsTexto || "";
  const idade = calcIdade(patient?.ident?.dn);

  // ============================================================
  // ESTRATIFICAÇÃO DE RISCO CARDIOVASCULAR ESC + META DE LDL
  // ============================================================
  const temDAC   = ativos.includes("DAC");
  const temAVC   = ativos.includes("AVC");
  const temDAOP  = ativos.includes("DAOP");
  const temDRC   = ativos.includes("DRC");
  const temHAS   = ativos.includes("HAS");
  const temDislipi = ativos.includes("Dislipidemia");

  // Extrai TFG dos labs — ou calcula por CKD-EPI se tiver creatinina
  const mTFG = labs.match(/(?:tfg|tgf|egfr|taxa de filtra)[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  let tfg = mTFG ? parseInt(mTFG[1]) : null;

  // CKD-EPI 2021 a partir da creatinina se TFG não estiver nos labs
  if (!tfg && idade) {
    const mCr = labs.match(/\b(?:cr(?:eatinina)?)\b[^\d]*(\d+[,.]\d+|\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
    if (mCr) {
      const cr = parseFloat(mCr[1].replace(',', '.'));
      const sexo = patient?.ident?.sexo || "";
      if (cr > 0 && cr < 20) {
        // CKD-EPI 2021 (sem raça)
        const kappa = sexo === "F" ? 0.7 : 0.9;
        const alpha = sexo === "F" ? -0.241 : -0.302;
        const crK = cr / kappa;
        const tfgCalc = 142 *
          Math.pow(Math.min(crK, 1), alpha) *
          Math.pow(Math.max(crK, 1), -1.200) *
          Math.pow(0.9938, idade) *
          (sexo === "F" ? 1.012 : 1);
        tfg = Math.round(tfgCalc);
      }
    }
  }

  // Extrai LDL dos labs
  const mLDL = labs.match(/\b(?:ldl|ld)\b[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const ldlValor = mLDL ? parseInt(mLDL[1]) : null;

  // Extrai CT dos labs
  const mCT = labs.match(/\b(?:ct|col(?:esterol)?\s*total)\b[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const ctValor = mCT ? parseInt(mCT[1]) : null;

  // Extrai PA sistólica
  const ef = consulta.exameFisico || {};
  const mPA = (ef.paSentado || "").match(/(\d+)/);
  const PAS = mPA ? parseInt(mPA[1]) : null;

  // Estratificação ESC
  function estratificarRiscoESC() {
    // Muito alto risco
    if (temDAC || temAVC || temDAOP) return { nivel: "Muito alto risco", metaLDL: 55, cor: "danger", motivo: "ASCVD documentada (DAC/AVC/DAOP)" };
    if (temDM2 && (temDAC || temAVC || temDAOP)) return { nivel: "Muito alto risco", metaLDL: 55, cor: "danger", motivo: "DM2 com ASCVD" };
    if (tfg !== null && tfg < 30) return { nivel: "Muito alto risco", metaLDL: 55, cor: "danger", motivo: `DRC grave (TFG ${tfg} mL/min/1,73m²)` };
    if (ctValor !== null && ctValor > 310) return { nivel: "Muito alto risco", metaLDL: 55, cor: "danger", motivo: `CT muito elevado (${ctValor} mg/dL)` };
    if (ldlValor !== null && ldlValor > 190) return { nivel: "Muito alto risco", metaLDL: 55, cor: "danger", motivo: `LDL muito elevado (${ldlValor} mg/dL)` };
    if (PAS !== null && PAS >= 180) return { nivel: "Muito alto risco", metaLDL: 55, cor: "danger", motivo: `PA muito elevada (${ef.paSentado})` };

    // Alto risco
    if (temDM2 && (nComorbidades >= 3 || (idade && idade > 50))) return { nivel: "Alto risco", metaLDL: 70, cor: "warning", motivo: "DM2 com fatores de risco adicionais" };
    if (tfg !== null && tfg >= 30 && tfg < 60) return { nivel: "Alto risco", metaLDL: 70, cor: "warning", motivo: `DRC moderada (TFG ${tfg} mL/min/1,73m²)` };
    if (temHAS && nComorbidades >= 3) return { nivel: "Alto risco", metaLDL: 70, cor: "warning", motivo: "HAS com múltiplos fatores de risco" };

    // Moderado risco
    if (temDM2) return { nivel: "Moderado risco", metaLDL: 100, cor: "warning", motivo: "DM2 sem complicações" };
    if (nComorbidades >= 2) return { nivel: "Moderado risco", metaLDL: 100, cor: "warning", motivo: "Múltiplos fatores de risco" };

    // Baixo risco
    return { nivel: "Baixo risco", metaLDL: 116, cor: "success", motivo: "Sem fatores de risco maiores identificados" };
  }

  const riscoESC = (temDAC || temAVC || temDAOP || temDRC || temDM2 || temHAS || temDislipi || ldlValor || ctValor)
    ? estratificarRiscoESC() : null;

  // Alerta de LDL
  let alertaLDL = null;
  if (riscoESC && ldlValor !== null) {
    if (ldlValor >= riscoESC.metaLDL) {
      alertaLDL = { tipo: "warning", msg: `⚠ LDL ${ldlValor} mg/dL acima da meta para ${riscoESC.nivel}: < ${riscoESC.metaLDL} mg/dL` };
    } else {
      alertaLDL = { tipo: "success", msg: `✓ LDL ${ldlValor} mg/dL dentro da meta para ${riscoESC.nivel}: < ${riscoESC.metaLDL} mg/dL` };
    }
  }

  let metaHbA1c = null, perfilHbA1c = null;
  if (temDM2) {
    if (ehFragil || ehMultimorbido) {
      metaHbA1c = "< 8%"; perfilHbA1c = ehFragil ? "Idoso frágil" : "Idoso multimórbido";
    } else {
      metaHbA1c = "< 7–7,5%"; perfilHbA1c = "Idoso robusto";
    }
  }

  // Detecta HbA1c no texto de labs
  let alertaHbA1c = null;
  if (temDM2 && metaHbA1c) {
    const matchHb = labs.match(/(?:hba1c|glicada|hemoglobina glicada)[^0-9]*(\d+[,.]?\d*)\s*%?/i);
    if (matchHb) {
      const valor = parseFloat(matchHb[1].replace(',', '.'));
      const limite = ehFragil || ehMultimorbido ? 8.0 : 7.5;
      if (valor > limite) {
        alertaHbA1c = `⚠ HbA1c ${valor}% acima da meta para ${perfilHbA1c}: ${metaHbA1c}`;
      } else {
        alertaHbA1c = `✓ HbA1c ${valor}% dentro da meta para ${perfilHbA1c}: ${metaHbA1c}`;
      }
    }
  }

  // Meta glicêmica personalizada completa
  const metaGlicemica = temDM2 ? (() => {
    if (ehFragil) return { jejum: "90–150 mg/dL", posPrandial: "< 180 mg/dL", hba1c: "< 8%", perfil: "Frágil/alto risco de hipoglicemia" };
    if (ehMultimorbido) return { jejum: "80–130 mg/dL", posPrandial: "< 180 mg/dL", hba1c: "< 7,5–8%", perfil: "Multimórbido" };
    return { jejum: "80–130 mg/dL", posPrandial: "< 180 mg/dL", hba1c: "< 7–7,5%", perfil: "Robusto" };
  })() : null;

  // Calculadora de insulina (simplificada)
  const calcInsulina = temDM2 ? (() => {
    const peso = parseFloat((consulta.aga || {}).peso || 0);
    if (!peso) return null;
    const dose_total = ehFragil ? peso * 0.3 : peso * 0.5; // U/dia
    const basal = Math.round(dose_total * 0.5);
    const bolusRefeicao = Math.round((dose_total * 0.5) / 3);
    let ajusteTFG = "";
    if (tfg && tfg < 30) ajusteTFG = "⚠ TFG < 30: reduzir dose em 25-50%, risco aumentado de hipoglicemia";
    else if (tfg && tfg < 60) ajusteTFG = "Atenção: TFG 30-60, monitorar hipoglicemia";
    return { basal, bolusRefeicao, dose_total: Math.round(dose_total), ajusteTFG, peso };
  })() : null;

  // Alertas de medicações contraindicadas/ajuste por TFG
  const alertasTFGMeds = (() => {
    if (!tfg) return [];
    const meds = expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase();
    const alertas = [];

    if (tfg < 30 && meds.includes("metformina")) {
      alertas.push({ tipo: "danger", msg: "⚠ METFORMINA CONTRAINDICADA: TFG < 30 mL/min — risco de acidose lática. Suspender imediatamente." });
    } else if (tfg < 45 && meds.includes("metformina")) {
      alertas.push({ tipo: "warning", msg: `⚠ Metformina: TFG ${tfg} mL/min (30–45) — usar com cautela, reduzir dose pela metade. Suspender se doença aguda ou contraste.` });
    }

    const temAINE = /ibuprofeno|diclofenaco|naproxeno|indometacina|meloxicam|nimesulida|celecoxibe/i.test(meds);
    if (temAINE && tfg < 60) {
      alertas.push({ tipo: "danger", msg: `⚠ AINEs CONTRAINDICADOS: TFG ${tfg} mL/min < 60 — risco de IRA e progressão da DRC. Substituir por paracetamol.` });
    }

    if (tfg < 30 && /espironolactona/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ Espironolactona: TFG ${tfg} < 30 — risco de hipercalemia grave. Monitorar potássio.` });
    }

    if (tfg < 45 && /nitrofurantoína/i.test(meds)) {
      alertas.push({ tipo: "danger", msg: `⚠ Nitrofurantoína CONTRAINDICADA: TFG < 45 — sem eficácia e acúmulo tóxico.` });
    }

    if (tfg < 30 && /sitagliptina|alogliptina|saxagliptina/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ Inibidor de DPP-4: TFG ${tfg} < 30 — reduzir dose para metade (exceto linagliptina, que é segura).` });
    }

    // iSGLT2 — alertas específicos por droga e TFG (guidelines 2023–2024)
    const temDapa = /dapagliflozina/i.test(meds);
    const temEmpa = /empagliflozina/i.test(meds);
    const temCana = /canagliflozina/i.test(meds);
    const temErtugliflozina = /ertugliflozina/i.test(meds);
    const temDRC = consulta.problemas?.["DRC"];
    const temIC = consulta.problemas?.["Insuficiência cardíaca"] || consulta.problemas?.["IC"];

    if (temDapa) {
      // Dapagliflozina: indicada em DRC (DAPA-CKD) até TFG ≥ 25; sem efeito glicêmico < 45
      if (tfg < 25) {
        alertas.push({ tipo: "warning", msg: `⚠ Dapagliflozina: TFG ${tfg} < 25 mL/min — abaixo do limiar de eficácia nefroprotetora. Avaliar suspensão (benefício incerto e risco de DKA).` });
      } else if (tfg >= 25 && tfg < 45) {
        alertas.push({ tipo: "info", msg: `ℹ Dapagliflozina: TFG ${tfg} (25–45) — sem efeito hipoglicemiante, mas indicada para nefroproteção em DRC (DAPA-CKD) e proteção cardiovascular em IC. Manter se essas indicações presentes.` });
      }
    }

    if (temEmpa) {
      // Empagliflozina: EMPA-KIDNEY mostrou benefício até TFG ≥ 20
      if (tfg < 20) {
        alertas.push({ tipo: "warning", msg: `⚠ Empagliflozina: TFG ${tfg} < 20 mL/min — abaixo do limiar estudado (EMPA-KIDNEY: TFG ≥ 20). Avaliar risco-benefício.` });
      } else if (tfg >= 20 && tfg < 45) {
        alertas.push({ tipo: "info", msg: `ℹ Empagliflozina: TFG ${tfg} (20–45) — sem efeito hipoglicemiante, mas indicada para nefroproteção (EMPA-KIDNEY) e IC (EMPEROR-Reduced/Preserved). Manter se DRC ou IC presentes.` });
      }
    }

    if (temCana) {
      // Canagliflozina: CREDENCE até TFG ≥ 30 (nefropatia diabética)
      if (tfg < 30) {
        alertas.push({ tipo: "warning", msg: `⚠ Canagliflozina: TFG ${tfg} < 30 mL/min — sem evidência de benefício e risco aumentado de amputação e fraturas. Considerar substituição por dapagliflozina ou empagliflozina se indicação renal.` });
      } else if (tfg >= 30 && tfg < 45) {
        alertas.push({ tipo: "info", msg: `ℹ Canagliflozina: TFG ${tfg} (30–45) — sem efeito hipoglicemiante. Indicada em nefropatia diabética (CREDENCE). Manter se proteinúria + DM2.` });
      }
    }

    if (temErtugliflozina && tfg < 45) {
      alertas.push({ tipo: "warning", msg: `⚠ Ertugliflozina: TFG ${tfg} < 45 — contraindicada. Sem dados de nefroproteção. Substituir por dapa ou empa se indicação cardiorrenal.` });
    }

    // Alerta geral se nenhum iSGLT2 em uso mas DRC + proteinúria identificada
    if (!temDapa && !temEmpa && !temCana && temDRC) {
      const mLabs = garantirString(consulta.labsTexto).toLowerCase();
      const temProteinuria = /proteín|albumin.*urin|rac|microalbumin/i.test(mLabs);
      if (temProteinuria && tfg >= 20) {
        alertas.push({ tipo: "info", msg: `ℹ DRC com proteinúria: considerar iSGLT2 (dapagliflozina ou empagliflozina) para nefroproteção — evidência de grau A para TFG ≥ 20–25 mL/min.` });
      }
    }

    if (tfg < 60 && /colchicina/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ Colchicina: TFG ${tfg} < 60 — reduzir dose, risco de toxicidade neuromuscular.` });
    }

    if (tfg < 30 && /gabapentina|pregabalina/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ Gabapentina/Pregabalina: TFG ${tfg} < 30 — reduzir dose em 50-75%, risco de sedação excessiva e quedas.` });
    }

    // Ajustes adicionais por TFG
    if (tfg < 30 && /alopurinol/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ Alopurinol: TFG ${tfg} < 30 — reduzir dose para 50–100 mg/dia (max); dose habitual causa toxicidade acumulada.` });
    }

    if (tfg < 30 && /atenolol/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ Atenolol: TFG ${tfg} < 30 — excreção renal; reduzir frequência (1x/2 dias). Considerar metoprolol ou bisoprolol.` });
    }

    if (tfg < 45 && /metformina/i.test(meds) && tfg >= 30) {
      // já coberto acima
    }

    if (tfg < 30 && /digoxina/i.test(meds)) {
      alertas.push({ tipo: "danger", msg: `⚠ Digoxina: TFG ${tfg} < 30 — redução drástica da excreção renal; risco alto de toxicidade. Monitorar nível sérico e sinais de toxicidade (náusea, bradicardia, visão amarelada).` });
    }

    if (tfg < 30 && /lisinopril|enalapril|ramipril|perindopril/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ IECA: TFG ${tfg} < 30 — usar com cautela; risco de hipercalemia e piora da função renal. Monitorar creatinina e K após início/ajuste.` });
    }

    if (tfg < 30 && /ciprofloxacino|levofloxacino/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ Fluorquinolona: TFG ${tfg} < 30 — reduzir dose em 50% e aumentar intervalo. Risco de toxicidade no SNC (confusão, convulsões) em idosos.` });
    }

    if (tfg < 45 && /trimetoprima|sulfametoxazol/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ SMX-TMP: TFG ${tfg} < 45 — bloqueia secreção tubular de creatinina (eleva creatinina sem reduzir TFG real) e causa hipercalemia. Monitorar K+.` });
    }

    if (tfg < 30 && /morfina/i.test(meds)) {
      alertas.push({ tipo: "danger", msg: `⚠ Morfina: TFG ${tfg} < 30 — acúmulo de metabólito ativo (M6G); risco de depressão respiratória prolongada. Preferir hidromorfona ou fentanil.` });
    }

    if (tfg < 30 && /clopidogrel/i.test(meds)) {
      alertas.push({ tipo: "info", msg: `ℹ Clopidogrel: TFG ${tfg} < 30 — usar com cautela; dados limitados em DRC grave. Manter se indicação cardiovascular forte.` });
    }

    if (tfg < 30 && /varfarina|warfarina|acenocumarol/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ Anticoagulante oral: TFG ${tfg} < 30 — risco hemorrágico aumentado; INR mais lábil. Monitorar com maior frequência. Considerar apixabana em dose reduzida.` });
    }

    if (tfg < 25 && /rivaroxabana/i.test(meds)) {
      alertas.push({ tipo: "danger", msg: `⚠ Rivaroxabana: TFG ${tfg} < 25 — contraindicada em DRC grave. Substituir por apixabana 2,5mg 2x/dia.` });
    }

    if (tfg < 15 && /apixabana/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ Apixabana: TFG ${tfg} < 15 — dados limitados; usar 2,5mg 2x/dia se FA com benefício cardiovascular claro.` });
    }

    if (tfg < 30 && /dabigatrana/i.test(meds)) {
      alertas.push({ tipo: "danger", msg: `⚠ Dabigatrana: TFG ${tfg} < 30 — contraindicada. Substituir por apixabana.` });
    }

    if (tfg < 30 && /amoxicilina|amoxicilina.*clavulanato|ampicilina/i.test(meds)) {
      alertas.push({ tipo: "info", msg: `ℹ Amoxicilina: TFG ${tfg} < 30 — aumentar intervalo para 12–24h ou reduzir dose.` });
    }

    if (tfg < 10 && /aciclovir|valaciclovir/i.test(meds)) {
      alertas.push({ tipo: "warning", msg: `⚠ Aciclovir/Valaciclovir: TFG ${tfg} < 10 — reduzir dose significativamente; risco de toxicidade neurológica (confusão, mioclonias).` });
    }

    return alertas;
  })();

  // ============================================================
  // ALERTAS DE LABORATORIAIS ADICIONAIS
  // ============================================================
  const sexoPac = patient?.ident?.sexo || "";
  const alertasLabs = [];

  // Hemoglobina / Anemia
  const mHb = labs.match(/(?:hb|hemoglobina|hgb)(?:\s*(?:de|em|[:=])?\s*)(\d+[,.]\d+|\d+)(?!\s*a1c|\s*glicada)/i);
  if (mHb) {
    const hb = parseFloat(mHb[1].replace(',', '.'));
    const limiteAnemia = sexoPac === "F" ? 12 : 13;
    if (hb < limiteAnemia) {
      const grau = hb < 8 ? "grave" : hb < 10 ? "moderada" : "leve";
      alertasLabs.push({
        tipo: hb < 10 ? "danger" : "warning",
        titulo: `⚠ Anemia ${grau} — Hb ${hb} g/dL (meta ≥ ${limiteAnemia} para ${sexoPac === "F" ? "mulheres" : "homens"})`,
        itens: [
          "Investigação: ferritina, ferro sérico, TIBC, B12, folato, reticulócitos, esfregaço",
          "Se Hb < 10: considerar investigação de sangramento oculto (PSO, EDA, colonoscopia)",
          "Atenção: anemia agrava fragilidade, quedas e insuficiência cardíaca",
        ]
      });
    }
  }

  // Sódio — hiponatremia
  const mNa = labs.match(/\b(?:na\+|na|s[oó]dio)(?:\s*(?:de|em|[:=])?\s*)(\d+)/i);
  if (mNa) {
    const na = parseInt(mNa[1]);
    if (na < 135) {
      const grau = na < 125 ? "grave" : na < 130 ? "moderada" : "leve";
      alertasLabs.push({
        tipo: na < 125 ? "danger" : "warning",
        titulo: `⚠ Hiponatremia ${grau} — Na ${na} mEq/L (normal 135–145)`,
        itens: [
          "Causas comuns no idoso: diuréticos tiazídicos, ISRS, desmopressina, hipotireoidismo",
          "Investigar: osmolalidade sérica e urinária, sódio urinário, TSH",
          na < 125 ? "⚠ Hiponatremia grave — risco de convulsão e herniação cerebral, avaliar internação" : "Corrigir lentamente (máx 8–10 mEq/L em 24h)",
        ]
      });
    }
  }

  // Potássio — hipercalemia e hipocalemia
  const mK = labs.match(/\b(?:k|pot[aá]ssio|k\+)(?:\s*(?:de|em|[:=])?\s*)(\d+[,.]\d+|\d+)/i);
  if (mK) {
    const k = parseFloat(mK[1].replace(',', '.'));
    if (k > 5.5) {
      alertasLabs.push({
        tipo: k > 6.5 ? "danger" : "warning",
        titulo: `⚠ Hipercalemia — K ${k} mEq/L (normal 3,5–5,0)`,
        itens: [
          "Causas: IECA, BRA, espironolactona, AINEs, DRC",
          k > 6.5 ? "⚠ Hipercalemia grave — risco de arritmia, ECG imediato" : "Revisar medicações hipercalemiantes",
          "Tríplice whammy (IECA+AINE+diurético) aumenta risco — revisar prescrição",
        ]
      });
    } else if (k < 3.5) {
      alertasLabs.push({
        tipo: k < 3.0 ? "danger" : "warning",
        titulo: `⚠ Hipocalemia — K ${k} mEq/L (normal 3,5–5,0)`,
        itens: [
          "Causas: furosemida, tiazídicos, diarreia, hiperaldosteronismo",
          "Repor potássio VO ou EV conforme gravidade",
          "Atenção: hipocalemia potencializa toxicidade da digoxina",
        ]
      });
    }
  }

  // Vitamina B12
  const mB12 = labs.match(/(?:b12|vitamina\s*b12|cobalamina)(?:\s*(?:de|em|[:=])?\s*)(\d+)/i);
  if (mB12) {
    const b12 = parseInt(mB12[1]);
    if (b12 < 300) {
      alertasLabs.push({
        tipo: b12 < 150 ? "danger" : "warning",
        titulo: `⚠ Vitamina B12 baixa — ${b12} pg/mL (referência ≥ 300)`,
        itens: [
          "Risco de neuropatia periférica, declínio cognitivo e anemia megaloblástica",
          "Causas: metformina, IBP prolongado, gastrite atrófica, dieta vegetariana",
          "Repor: cianocobalamina 1000 mcg/dia VO por 30 dias, depois manutenção",
          "Solicitar folato sérico e homocisteína se disponível",
        ]
      });
    } else if (b12 >= 300 && b12 < 400) {
      alertasLabs.push({
        tipo: "info",
        titulo: `ℹ B12 limítrofe — ${b12} pg/mL (zona cinza 300–400)`,
        itens: ["Considerar reposição especialmente se uso de metformina ou IBP crônico, ou se sintomas de deficiência"]
      });
    }
  }

  // TSH
  const mTSH = labs.match(/(?:tsh)(?:\s*(?:de|em|[:=])?\s*)(\d+[,.]\d+|\d+)/i);
  if (mTSH) {
    const tsh = parseFloat(mTSH[1].replace(',', '.'));
    if (tsh > 10) {
      alertasLabs.push({
        tipo: "danger",
        titulo: `⚠ Hipotireoidismo primário — TSH ${tsh} mUI/L (normal 0,5–4,5)`,
        itens: [
          "TSH > 10: hipotireoidismo franco — iniciar levotiroxina",
          "Dose inicial em idoso: 25–50 mcg/dia, aumentar 12,5–25 mcg a cada 4–6 semanas",
          "Impacto: piora de dislipidemia, disfunção cognitiva, depressão e insuficiência cardíaca",
          "Dosar T4 livre para confirmar e titular dose",
        ]
      });
    } else if (tsh > 6 && tsh <= 10) {
      alertasLabs.push({
        tipo: "warning",
        titulo: `⚠ Hipotireoidismo subclínico — TSH ${tsh} mUI/L`,
        itens: [
          "Em idoso ≥ 80 anos: TSH até 6–7 pode ser aceitável (alvo mais brando)",
          "Tratar se TSH > 10 ou se sintomas presentes",
          "Verificar anticorpos anti-TPO para avaliar risco de progressão",
        ]
      });
    } else if (tsh < 0.1) {
      alertasLabs.push({
        tipo: "danger",
        titulo: `⚠ Hipertireoidismo — TSH ${tsh} mUI/L (suprimido)`,
        itens: [
          "Risco de FA, osteoporose e piora cognitiva no idoso",
          "Dosar T3 e T4 livre",
          "Encaminhar endocrinologia — considerar cintilografia de tireoide",
        ]
      });
    }
  }

  // Albumina
  const mAlb = labs.match(/(?:albumina)(?:\s*(?:de|em|[:=])?\s*)(\d+[,.]\d+|\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  if (mAlb) {
    const alb = parseFloat(mAlb[1].replace(',', '.'));
    if (alb < 3.5) {
      alertasLabs.push({
        tipo: alb < 3.0 ? "danger" : "warning",
        titulo: `⚠ Hipoalbuminemia — Albumina ${alb} g/dL (normal ≥ 3,5)`,
        itens: [
          "Marcador de desnutrição grave e pior prognóstico em idosos",
          alb < 3.0 ? "⚠ Albumina < 3,0: mortalidade aumentada significativamente" : "Avaliar causa: desnutrição, hepatopatia, síndrome nefrótica, inflamação crônica",
          "Encaminhar nutrição para suporte nutricional intensivo",
          "Atenção: albumina baixa altera farmacocinética de medicações altamente ligadas a proteínas (fenitoína, warfarina)",
        ]
      });
    }
  }

  return (
    <div>
      <SectionCard title="Calculadoras de risco" icon="ti-calculator" defaultOpen={false}>
        <CardiovascularRisk consulta={consulta} patient={patient} />
        <FraxCalc consulta={consulta} patient={patient} />
      </SectionCard>
      <SectionCard title="Laboratoriais" icon="ti-flask">
        {riscoESC && (
          <div style={{ background: `var(--color-background-${riscoESC.cor})`, border: `0.5px solid var(--color-border-${riscoESC.cor})`, borderRadius: "8px", padding: "10px 14px", fontSize: "13px", marginBottom: "10px" }}>
            <div style={{ fontWeight: 700, color: `var(--color-text-${riscoESC.cor})`, marginBottom: "4px" }}>
              🫀 Risco cardiovascular ESC: {riscoESC.nivel}
            </div>
            <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "4px" }}>
              {riscoESC.motivo} · Meta de LDL: &lt; {riscoESC.metaLDL} mg/dL
              {tfg && !mTFG && <span style={{ marginLeft: "8px" }}>· TFG calculada (CKD-EPI): <strong>{tfg} mL/min/1,73m²</strong></span>}
              {tfg && mTFG && <span style={{ marginLeft: "8px" }}>· TFG: <strong>{tfg} mL/min/1,73m²</strong></span>}
            </div>
            {alertaLDL && (
              <div style={{ marginTop: "4px", fontWeight: 600, color: `var(--color-text-${alertaLDL.tipo})` }}>
                {alertaLDL.msg}
              </div>
            )}
            {!ldlValor && (
              <div style={{ fontSize: "12px", color: "var(--color-text-tertiary)", marginTop: "4px" }}>
                Digite o valor do LDL nos labs para verificar a meta
              </div>
            )}
          </div>
        )}
        {temDM2 && (
          <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "8px", padding: "8px 10px", background: "var(--color-background-secondary)", borderRadius: "6px" }}>
            🎯 <strong>Meta de HbA1c — {perfilHbA1c}:</strong> {metaHbA1c}
            {perfilHbA1c !== "Idoso robusto" && (
              <span style={{ marginLeft: "8px", color: "var(--color-text-tertiary)" }}>· Se robusto: &lt; 7–7,5%</span>
            )}
            {perfilHbA1c === "Idoso robusto" && (
              <span style={{ marginLeft: "8px", color: "var(--color-text-tertiary)" }}>· Se frágil/multimórbido: &lt; 8%</span>
            )}
          </div>
        )}
        {alertaHbA1c && (
          <Alert type={alertaHbA1c.startsWith('✓') ? "success" : "warning"}>{alertaHbA1c}</Alert>
        )}
        {metaGlicemica && (
          <div style={{ background: "var(--color-background-info)", border: "0.5px solid var(--color-border-info)", borderRadius: "8px", padding: "10px 14px", fontSize: "13px", marginBottom: "10px" }}>
            <div style={{ fontWeight: 700, color: "var(--color-text-info)", marginBottom: "4px" }}>
              🎯 Metas glicêmicas — {metaGlicemica.perfil}
            </div>
            <div>HbA1c: <strong>{metaGlicemica.hba1c}</strong> · Jejum: <strong>{metaGlicemica.jejum}</strong> · Pós-prandial 2h: <strong>{metaGlicemica.posPrandial}</strong></div>
            {ehFragil && <div style={{ fontSize: "12px", marginTop: "4px", color: "var(--color-text-warning)" }}>⚠ Evitar hipoglicemia em paciente frágil — alvo menos rigoroso é preferível</div>}
          </div>
        )}
        {temDM2 && !calcInsulina && (
          <div style={{ fontSize: "12px", color: "var(--color-text-tertiary)", padding: "8px 10px", background: "var(--color-background-secondary)", borderRadius: "6px", marginBottom: "10px" }}>
            💉 Estimativa de dose de insulina: preencha peso (aba AGA) para calcular.
          </div>
        )}
        {calcInsulina && (
          <div style={{ background: "var(--color-background-secondary)", border: "0.5px solid var(--color-border-tertiary)", borderRadius: "8px", padding: "10px 14px", fontSize: "13px", marginBottom: "10px" }}>
            <div style={{ fontWeight: 700, marginBottom: "4px" }}>
              💉 Estimativa de dose de insulina — {calcInsulina.peso} kg
            </div>
            <div>Dose total diária: <strong>~{calcInsulina.dose_total} U</strong> ({ehFragil ? "0,3" : "0,5"} U/kg · {ehFragil ? "frágil" : "robusto"})</div>
            <div>Basal (NPH ou análogo): <strong>~{calcInsulina.basal} U/noite</strong></div>
            <div>Bolus por refeição: <strong>~{calcInsulina.bolusRefeicao} U</strong> (antes das 3 principais refeições)</div>
            {calcInsulina.ajusteTFG && <div style={{ marginTop: "6px", color: "var(--color-text-warning)", fontSize: "12px" }}>{calcInsulina.ajusteTFG}</div>}
            <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginTop: "4px" }}>Estimativa inicial — ajustar conforme automonitorização glicêmica. Não substitui prescrição individualizada.</div>
          </div>
        )}
        {alertasTFGMeds.length > 0 && alertasTFGMeds.map((a, i) => (
          <Alert key={i} type={a.tipo}>{a.msg}</Alert>
        ))}
        {tfg && !mTFG && (() => {
          const estadio = tfg >= 90 ? null : tfg >= 60 ? "G2 (leve)" : tfg >= 45 ? "G3a (moderada leve)" : tfg >= 30 ? "G3b (moderada grave)" : tfg >= 15 ? "G4 (grave)" : "G5 (falência renal)";
          if (!estadio) return null;
          return (
            <Alert type={tfg < 30 ? "danger" : tfg < 60 ? "warning" : "info"}>
              🧪 TFG calculada por CKD-EPI: <strong>{tfg} mL/min/1,73m²</strong> — DRC {estadio}
              {tfg < 60 && " · Considerar ajuste de doses e monitorar potássio/creatinina"}
            </Alert>
          );
        })()}
        {alertasLabs.length > 0 && alertasLabs.map((a, idx) => (
          <div key={idx} style={{ background: `var(--color-background-${a.tipo})`, border: `0.5px solid var(--color-border-${a.tipo})`, borderRadius: "8px", padding: "10px 14px", fontSize: "13px", marginBottom: "10px" }}>
            <div style={{ fontWeight: 700, color: `var(--color-text-${a.tipo})`, marginBottom: a.itens?.length ? "6px" : 0 }}>{a.titulo}</div>
            {a.itens && a.itens.map((item, i) => (
              <div key={i} style={{ fontSize: "12px", color: "var(--color-text-primary)", padding: "2px 0" }}>• {item}</div>
            ))}
          </div>
        ))}
        <textarea
          rows={10}
          value={consulta.labsTexto || ""}
          onChange={e => updateConsulta(p => ({ ...p, labsTexto: e.target.value }))}
          placeholder={"Registre exames laboratoriais, datas e resultados livremente. Ex:\n12/06/2026 - Hemograma: sem alterações\n12/06/2026 - Creatinina: 1,1 mg/dL"}
        />
      </SectionCard>
      <SectionCard title="Imagem / outros" icon="ti-x-ray">
        <textarea
          rows={8}
          value={consulta.imagemTexto || ""}
          onChange={e => updateConsulta(p => ({ ...p, imagemTexto: e.target.value }))}
          placeholder={"Registre exames de imagem e outros, datas e resultados livremente. Ex:\n10/05/2026 - USG abdome total: esteatose hepática leve"}
        />
        <UploadFotosExame consulta={consulta} updateConsulta={updateConsulta} patient={patient} />
      </SectionCard>

      <div style={{ marginTop: "24px", paddingTop: "16px", borderTop: "2px solid var(--color-border-tertiary)" }}>
        <div style={{ fontSize: "15px", fontWeight: 600, marginBottom: "12px", display: "flex", alignItems: "center", gap: "8px" }}>
          <i className="ti ti-shield-check" aria-hidden="true"></i>Prevenção
        </div>
        <PrevencaoTab patient={patient} consulta={consulta} updateConsulta={updateConsulta} />
      </div>
    </div>
  );
}

// ============================================================
// UPLOAD DE FOTOS DE EXAMES — anexa foto de laudo/ECG/RX à consulta
// ============================================================
function UploadFotosExame({ consulta, updateConsulta, patient }) {
  const [enviando, setEnviando] = useState(false);
  const [progresso, setProgresso] = useState("");
  const fotos = Array.isArray(consulta.fotosExames) ? consulta.fotosExames : [];
  const fileInputRef = useRef(null);

  async function handleArquivos(files) {
    if (!files || files.length === 0) return;
    setEnviando(true);
    const novasFotos = [];
    try {
      for (let i = 0; i < files.length; i++) {
        const file = files[i];
        setProgresso(`Enviando ${i + 1}/${files.length}: ${file.name}`);
        const nomePaciente = patient?.ident?.nome || "SEM_NOME";
        const dataConsulta = (consulta.data || dataLocalISO()).replace(/-/g, "");
        const nomeArquivo = `EXAME_${dataConsulta}_${Date.now()}_${file.name}`;
        const result = await salvarNoDrive(file, nomePaciente, nomeArquivo);
        if (!result || !result.ok) {
          throw new Error(result?.error || "Falha ao enviar para o Drive");
        }
        novasFotos.push({
          id: uid(),
          nome: file.name,
          driveLink: result.link || null,
          uploadedAt: new Date().toISOString(),
        });
      }
      updateConsulta(p => ({ ...p, fotosExames: [...(p.fotosExames || []), ...novasFotos] }));
    } catch (e) {
      alert("Erro ao enviar foto: " + e.message + "\n\nVerifique se popups estão permitidos para autorizar o Google Drive.");
    }
    setEnviando(false);
    setProgresso("");
    if (fileInputRef.current) fileInputRef.current.value = "";
  }

  function removerFoto(id) {
    if (!confirm("Remover esta foto da consulta? (o arquivo permanece no Google Drive)")) return;
    updateConsulta(p => ({ ...p, fotosExames: (p.fotosExames || []).filter(f => f.id !== id) }));
  }

  return (
    <div style={{ marginTop: "14px", borderTop: "0.5px solid var(--color-border-tertiary)", paddingTop: "14px" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "10px" }}>
        <div style={{ fontSize: "13px", fontWeight: 600, display: "flex", alignItems: "center", gap: "6px" }}>
          <i className="ti ti-camera" aria-hidden="true"></i>Fotos de laudos, ECG, RX
        </div>
        <label style={{ fontSize: "12px", display: "flex", alignItems: "center", gap: "4px", cursor: enviando ? "wait" : "pointer", padding: "4px 10px", border: "0.5px solid var(--color-border-tertiary)", borderRadius: "6px" }}>
          <i className={enviando ? "ti ti-loader-2" : "ti ti-upload"} aria-hidden="true"></i>
          {enviando ? "Enviando..." : "Anexar foto"}
          <input
            ref={fileInputRef}
            type="file"
            accept="image/*"
            multiple
            capture="environment"
            disabled={enviando}
            onChange={e => handleArquivos(e.target.files)}
            style={{ display: "none" }}
          />
        </label>
      </div>

      {enviando && progresso && (
        <div style={{ fontSize: "12px", color: "var(--color-text-info)", marginBottom: "8px" }}>{progresso}</div>
      )}

      {fotos.length === 0 && !enviando && (
        <div style={{ fontSize: "12px", color: "var(--color-text-tertiary)" }}>
          Nenhuma foto anexada. Use a câmera do celular ou selecione arquivos para fotografar laudos, ECGs ou exames de imagem — salvos automaticamente no Google Drive do paciente.
        </div>
      )}

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fill, minmax(140px, 1fr))", gap: "8px" }}>
        {fotos.map(f => (
          <div key={f.id} style={{ border: "0.5px solid var(--color-border-tertiary)", borderRadius: "8px", padding: "8px", position: "relative" }}>
            <div style={{ display: "flex", alignItems: "center", gap: "6px", marginBottom: "4px" }}>
              <i className="ti ti-file-photo" style={{ fontSize: "18px", color: "var(--color-text-info)" }} aria-hidden="true"></i>
              <div style={{ fontSize: "11px", overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap", flex: 1 }} title={f.nome}>{f.nome}</div>
            </div>
            <div style={{ fontSize: "10px", color: "var(--color-text-tertiary)", marginBottom: "6px" }}>
              {new Date(f.uploadedAt).toLocaleDateString("pt-BR")}
            </div>
            <div style={{ display: "flex", gap: "6px" }}>
              {f.driveLink && (
                <a href={f.driveLink} target="_blank" rel="noreferrer" style={{ fontSize: "11px", color: "var(--color-text-info)" }}>
                  <i className="ti ti-external-link" aria-hidden="true"></i> Abrir
                </a>
              )}
              <button onClick={() => removerFoto(f.id)} style={{ fontSize: "11px", marginLeft: "auto", padding: "2px 6px" }}>
                <i className="ti ti-trash" aria-hidden="true"></i>
              </button>
            </div>
          </div>
        ))}
      </div>
      <div style={{ fontSize: "10px", color: "var(--color-text-tertiary)", marginTop: "8px" }}>
        <i className="ti ti-cloud" aria-hidden="true"></i> Fotos salvas na pasta do paciente no Google Drive
      </div>
    </div>
  );
}

// ============================================================
// GERAÇÃO AUTOMÁTICA DA IMPRESSÃO GERIÁTRICA — síntese clínica a partir
// dos dados já registrados na consulta, editável pelo médico depois.
// ============================================================
function gerarImpressaoGeriatrica(consulta, patient) {
  const i = patient?.ident || {};
  const idade = calcIdade(i.dn);
  const sexo = i.sexo === "F" ? "sexo feminino" : i.sexo === "M" ? "sexo masculino" : "";
  const aga = consulta.aga || {};
  const ef = consulta.exameFisico || {};
  const prob = consulta.problemas || {};
  const ativos = PROBLEMAS.filter(p => prob[p]);
  const customAtivos = (consulta.problemasCustom || []).filter(c => c.checked).map(c => c.nome);
  const todasComorbidades = [...ativos, ...customAtivos];
  const pl = consulta.plano || {};
  const numMeds = garantirString(consulta.medicacoesTexto).split("\n").filter(l => l.trim()).length;

  const blocos = [];

  // ============================================================
  // 1. RESUMO CLÍNICO — linha de abertura enxuta + tópicos objetivos
  // ============================================================
  const partesAbertura = [];
  if (idade != null) partesAbertura.push(`${idade} anos`);
  if (sexo) partesAbertura.push(sexo);
  let abertura = "Paciente" + (partesAbertura.length > 0 ? `, ${partesAbertura.join(", ")}` : "") + ".";

  const topicosResumo = [];
  if (todasComorbidades.length > 0) topicosResumo.push(`Comorbidades: ${todasComorbidades.join(", ")}.`);
  if (Object.keys(aga.frail || {}).length > 0) {
    const frailScore = Object.values(aga.frail || {}).filter(Boolean).length;
    const classeFragilidade = frailScore === 0 ? "robusto(a)" : frailScore <= 2 ? "pré-frágil" : "frágil";
    topicosResumo.push(`Fragilidade (FRAIL): ${classeFragilidade} (${frailScore}/5).`);
  }
  if (numMeds > 0) topicosResumo.push(`Polifarmácia: ${numMeds} medicação(ões) contínua(s)${numMeds >= 5 ? " — atenção a interações/desprescrição" : ""}.`);

  blocos.push("RESUMO CLÍNICO\n" + abertura + (topicosResumo.length > 0 ? "\n" + topicosResumo.map(t => `• ${t}`).join("\n") : ""));

  // ============================================================
  // 2. IMPRESSÃO DIAGNÓSTICA — apenas diagnósticos já confirmados/conhecidos
  // (comorbidades ativas da Lista de Problemas). Não inclui hipóteses de
  // apoio diagnóstico nem padrões multissistêmicos — esses são apoio à
  // decisão (ficam em "Apoio diagnóstico"/"Raciocínio clínico assistido"),
  // não diagnóstico firmado.
  // ============================================================
  blocos.push(
    "IMPRESSÃO DIAGNÓSTICA\n" +
    (todasComorbidades.length > 0
      ? todasComorbidades.map(c => `• ${c}`).join("\n")
      : "• Sem diagnóstico ativo registrado na Lista de Problemas até o momento.")
  );

  // ============================================================
  // 3. AVALIAÇÃO FUNCIONAL/COGNITIVA — cada achado em tópico próprio
  // ============================================================
  const topicosAvaliacao = [];
  const aivdCount = Object.values(aga.aivd || {}).filter(Boolean).length;
  const abvdCount = Object.values(aga.abvd || {}).filter(Boolean).length;
  if (Object.keys(aga.aivd || {}).length > 0 || Object.keys(aga.abvd || {}).length > 0) {
    topicosAvaliacao.push(`Funcionalidade: independente para ${abvdCount}/6 ABVDs e ${aivdCount}/9 AIVDs.`);
  }
  const cognicaoPartes = [];
  if (aga.meem) cognicaoPartes.push(`MEEM ${aga.meem}`);
  if (aga.moca) cognicaoPartes.push(`MoCA ${aga.moca}`);
  if (aga.cdrGlobal) cognicaoPartes.push(`CDR ${aga.cdrGlobal}`);
  if (cognicaoPartes.length > 0) topicosAvaliacao.push(`Cognição: ${cognicaoPartes.join(", ")}.`);
  if (aga.phq9) topicosAvaliacao.push(`Rastreio de humor (PHQ-9): ${aga.phq9} pontos.`);
  if (aga.quedas === "sim") topicosAvaliacao.push(`Quedas: relatadas no último ano${aga.quedasNum ? ` (${aga.quedasNum})` : ""}${aga.quedasDescricao ? ` — ${aga.quedasDescricao}` : ""}.`);
  if (aga.perdaPeso === "sim") topicosAvaliacao.push(`Peso: perda não intencional${aga.perdaPesoKg ? ` de ${aga.perdaPesoKg}kg` : ""}${aga.perdaPesoTempo ? ` em ${aga.perdaPesoTempo}` : ""}.`);
  if (ef.paSentado) topicosAvaliacao.push(`Sinais vitais: PA ${ef.paSentado} mmHg${ef.fc ? `, FC ${ef.fc} bpm` : ""}${ef.sato2 ? `, SatO2 ${ef.sato2}%` : ""}.`);

  blocos.push(
    "AVALIAÇÃO FUNCIONAL/COGNITIVA\n" +
    (topicosAvaliacao.length > 0
      ? topicosAvaliacao.map(t => `• ${t}`).join("\n")
      : "• Sem dados de avaliação funcional/cognitiva registrados nesta consulta.")
  );

  // ============================================================
  // 4. CONDUTA — todos os campos do Plano, um tópico por item
  // ============================================================
  const topicosConduta = [];
  if (pl.ajuste) topicosConduta.push(`Ajuste medicamentoso: ${pl.ajuste.trim()}`);
  if (pl.solicito) topicosConduta.push(`Solicitado: ${pl.solicito.trim()}`);
  if (pl.orientacoes) topicosConduta.push(`Orientações: ${pl.orientacoes.trim()}`);
  if (pl.encaminhamentos) topicosConduta.push(`Encaminhamentos: ${pl.encaminhamentos.trim()}`);
  const retornosConduta = Array.isArray(pl.retornos) && pl.retornos.length > 0
    ? pl.retornos.filter(r => r.data)
    : (pl.retorno ? [{ data: pl.retorno, medico: "" }] : []);
  if (retornosConduta.length > 0) {
    const retornosTexto = retornosConduta.map(r => {
      const medicoTrim = (r.medico || "").trim();
      const medicoFmt = medicoTrim ? (/^dr/i.test(medicoTrim) ? medicoTrim : `Dr(a). ${medicoTrim}`) : "";
      return `${fmtDate(r.data)}${medicoFmt ? ` (${medicoFmt})` : ""}`;
    }).join(", ");
    topicosConduta.push(`Retorno agendado: ${retornosTexto}`);
  }

  if (topicosConduta.length > 0) {
    blocos.push("CONDUTA\n" + topicosConduta.map(t => `• ${t}`).join("\n"));
  }

  return blocos.join("\n\n");
}

function PlanoTab({ consulta, updateConsulta, patient }) {
  const pl = consulta.plano || {};
  const set = (k, v) => updateConsulta(p => ({ ...p, plano: { ...p.plano, [k]: v } }));
  const [showPrescricao, setShowPrescricao] = useState(false);
  const [medicacoesSelecionadas, setMedicacoesSelecionadas] = useState([]);
  const [medicacoesAdicionais, setMedicacoesAdicionais] = useState("");

  // Meds da consulta para prescrição
  const medsLista = garantirString(consulta.medicacoesTexto).split("\n").filter(l => l.trim());

  function toggleMed(med) {
    setMedicacoesSelecionadas(prev =>
      prev.includes(med) ? prev.filter(m => m !== med) : [...prev, med]
    );
  }

  function gerarPrescricaoWord() {
    const todasMeds = [...medicacoesSelecionadas, ...medicacoesAdicionais.split("\n").filter(l => l.trim())];
    if (todasMeds.length === 0) { alert("Selecione ao menos uma medicação."); return; }
    const hoje = new Date().toLocaleDateString("pt-BR");
    const nomePaciente = patient?.ident?.nome || "paciente";
    const idade = calcIdade(patient?.ident?.dn);
    const nomeArquivo = "RECEITAS - " + nomePaciente.replace(/[^a-zA-ZÀ-ÿ0-9 ]/g, "").trim() + " " + hoje.replace(/\//g, "-") + ".docx";

    preencherReceitasDocx({
      nome: nomePaciente,
      prontuario: patient?.ident?.prontuario || "",
      maeNome: patient?.ident?.maeNome || "",
      idade: idade != null ? idade : "",
      sexo: patient?.ident?.sexo || "",
      medicacoes: transformarPosologiaTexto(todasMeds.join("\n")),
    }).then(blob => {
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url; a.download = nomeArquivo;
      document.body.appendChild(a); a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
      setShowPrescricao(false);
    }).catch(e => alert("Erro ao gerar receita: " + e.message));
  }

  const sexo = patient?.ident?.sexo || "";
  const F = sexo === "F";
  const M = sexo === "M";
  const tabagista = (() => {
    const t = (consulta.antecedentes || {}).tabagismo || "";
    return t && t !== "Nunca fumou";
  })();

  // Opções de Solicito (item 2)
  const SOLICITO_OPTS = [
    { label: "Laboratório", sempre: true },
    { label: "EAS", sempre: true },
    { label: "RAC (Relação albumina/creatinina)", sempre: true },
    { label: "Urocultura", sempre: true },
    { label: "Colonoscopia", sempre: true },
    { label: "Endoscopia", sempre: true },
    { label: "Pesquisa de sangue oculto nas fezes", sempre: true },
    { label: "DMO (Densitometria mineral óssea)", sempre: true },
    { label: "Mamografia", cond: F },
    { label: "Citologia oncótica", cond: F },
    { label: "PSA T e L", cond: M },
    { label: "ECOTT", sempre: true },
    { label: "MAPA 24h", sempre: true },
    { label: "ECG", sempre: true },
    { label: "BNP", sempre: true },
    { label: "Teste ergométrico", sempre: true },
    { label: "Cintilografia miocárdica com estresse farmacológico", sempre: true },
    { label: "Polissonografia", sempre: true },
    { label: "RX tórax", sempre: true },
    { label: "TC tórax", sempre: true },
    { label: "RNM crânio s/c", sempre: true },
    { label: "Espirometria", sempre: true },
  ].filter(o => o.sempre || o.cond);

  // Opções de Orientações (item 6)
  const ORIENT_OPTS = [
    "ATUALIZAÇÃO VACINAL",
    "ATIVIDADE FÍSICA REGULAR",
    "INGESTA PROTEICA ADEQUADA",
    "ALIMENTAÇÃO SAUDÁVEL",
    "HIGIENE DO SONO",
  ];

  // Opções de Encaminhamento (item 7)
  const ENCAM_OPTS = [
    "FISIOTERAPIA MOTORA",
    "FISIOTERAPIA RESPIRATÓRIA",
    "PSICOLOGIA",
    "NUTRIÇÃO",
    "FONOAUDIOLOGIA",
    "TO (Terapia Ocupacional)",
    "ODONTOLOGIA",
    "OFTALMOLOGIA",
    "ORL (Otorrinolaringologia)",
  ];

  // Toggle helper: adiciona/remove item de um campo de texto
  function toggleOpcao(campo, item) {
    const atual = pl[campo] || "";
    const linhas = atual.split("\n").map(l => l.trim()).filter(Boolean);
    const idx = linhas.findIndex(l => l.toLowerCase() === item.toLowerCase());
    if (idx >= 0) {
      linhas.splice(idx, 1);
    } else {
      linhas.push(item);
    }
    set(campo, linhas.join("\n"));
  }

  // Acrescenta vários itens ao campo "Solicito" sem duplicar
  function adicionarItensSolicito(itens) {
    const linhas = (pl.solicito || "").split("\n").map(l => l.trim()).filter(Boolean);
    const existentes = new Set(linhas.map(l => l.toLowerCase()));
    itens.forEach(it => { if (!existentes.has(it.toLowerCase())) { linhas.push(it); existentes.add(it.toLowerCase()); } });
    set("solicito", linhas.join("\n"));
  }

  const [pacotesPersonalizados, setPacotesPersonalizados] = useState(() => {
    try { const v = JSON.parse(storageGet(localStorage, "pacotesExamesPersonalizados", "[]")); return Array.isArray(v) ? v.map(x => ({ ...x, personalizado: true })) : []; }
    catch (e) { return []; }
  });
  function gravarPacotes(lista) {
    setPacotesPersonalizados(lista);
    storageSet(localStorage, "pacotesExamesPersonalizados", JSON.stringify(lista.map(({ nome, itens }) => ({ nome, itens }))));
  }
  function salvarPacoteAtual() {
    const itens = (pl.solicito || "").split("\n").map(l => l.trim()).filter(Boolean);
    if (itens.length === 0) { alert("Escreva ou marque os exames no campo acima antes de salvar como pacote."); return; }
    const nome = (window.prompt("Nome do pacote:") || "").trim();
    if (!nome) return;
    gravarPacotes([...pacotesPersonalizados.filter(p => p.nome.toLowerCase() !== nome.toLowerCase()), { nome, itens, personalizado: true }]);
  }
  function removerPacotePersonalizado(nome) {
    if (!window.confirm('Excluir o pacote "' + nome + '"?')) return;
    gravarPacotes(pacotesPersonalizados.filter(p => p.nome !== nome));
  }

  // Exames sugeridos pelas comorbidades ativas (sem condições entre parênteses; só o que ainda não é uma opção fixa acima)
  const examesSugeridosComorbidade = (() => {
    const prob = consulta.problemas || {};
    const vistos = new Set();
    const out = [];
    Object.keys(PREVENCAO_ESPECIFICA).forEach(k => {
      if (!prob[k]) return;
      PREVENCAO_ESPECIFICA[k].forEach(it => {
        const limpo = it.replace(/\s*\([^)]*\)\s*/g, " ").replace(/\s+/g, " ").trim();
        if (!limpo || /^exame dos p[eé]s$/i.test(limpo) || /^fib-4$/i.test(limpo)) return;
        if (SOLICITO_OPTS.some(o => o.label.toLowerCase() === limpo.toLowerCase())) return; // já existe como opção fixa acima
        const chave = limpo.toLowerCase();
        if (vistos.has(chave)) return;
        vistos.add(chave); out.push(limpo);
      });
    });
    return out;
  })();

  function isChecked(campo, item) {
    const atual = pl[campo] || "";
    return atual.split("\n").map(l => l.trim()).some(l => l.toLowerCase() === item.toLowerCase());
  }

  const pend = consulta.pendencias || [];
  const [text, setText] = useState("");
  const add = () => {
    if (!text.trim()) return;
    updateConsulta(p => ({ ...p, pendencias: [...(p.pendencias || []), { id: uid(), text: text.trim(), done: false, createdAt: new Date().toISOString() }] }));
    setText("");
  };
  const toggle = (id) => updateConsulta(p => ({ ...p, pendencias: (p.pendencias || []).map(x => x.id === id ? { ...x, done: !x.done } : x) }));
  const remove = (id) => updateConsulta(p => ({ ...p, pendencias: (p.pendencias || []).filter(x => x.id !== id) }));

  const pendentes = pend.filter(x => !x.done);
  const feitas = pend.filter(x => x.done);

  const checkStyle = { display: "flex", flexWrap: "wrap", gap: "6px", marginBottom: "8px" };
  const chipStyle = (checked) => ({
    display: "inline-flex", alignItems: "center", gap: "4px",
    padding: "4px 10px", borderRadius: "20px", fontSize: "12px", cursor: "pointer",
    border: `0.5px solid ${checked ? "var(--color-border-info)" : "var(--color-border-tertiary)"}`,
    background: checked ? "var(--color-background-info)" : "var(--color-background-secondary)",
    color: checked ? "var(--color-text-info)" : "var(--color-text-primary)",
    userSelect: "none",
  });

  return (
    <div>
      <SectionCard title="Plano terapêutico" icon="ti-target-arrow">
        <Field label="1. Ajuste medicamentoso"><textarea rows={4} value={pl.ajuste || ""} onChange={e => set("ajuste", e.target.value)} placeholder="Descreva os ajustes de medicações..." /></Field>

        <Field label="2. Solicito">
          <div style={checkStyle}>
            {SOLICITO_OPTS.map(o => (
              <span key={o.label} style={chipStyle(isChecked("solicito", o.label))} onClick={() => toggleOpcao("solicito", o.label)}>
                {isChecked("solicito", o.label) && <i className="ti ti-check" style={{ fontSize: "11px" }} />}{o.label}
              </span>
            ))}
          </div>
          <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", margin: "4px 0 4px" }}>Pacotes (1 clique acrescenta todos os exames):</div>
          <div style={checkStyle}>
            {[...PACOTES_EXAMES_PADRAO, ...pacotesPersonalizados].map(pc => (
              <span key={pc.nome} style={{ ...chipStyle(false), background: "var(--color-background-info)", color: "var(--color-text-info)" }} onClick={() => adicionarItensSolicito(pc.itens)}>
                + {pc.nome}
                {pc.personalizado && <span title="Excluir este pacote" style={{ marginLeft: "4px", opacity: 0.7 }} onClick={e => { e.stopPropagation(); removerPacotePersonalizado(pc.nome); }}>×</span>}
              </span>
            ))}
            <span style={{ ...chipStyle(false), borderStyle: "dashed" }} onClick={salvarPacoteAtual} title="Salva os exames escritos acima como um pacote seu (fica neste navegador)">💾 Salvar o atual como pacote</span>
          </div>
          {examesSugeridosComorbidade.length > 0 && (
            <>
              <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", margin: "4px 0 4px" }}>Sugeridos pelas comorbidades desta consulta:</div>
              <div style={checkStyle}>
                {examesSugeridosComorbidade.map(ex => (
                  <span key={ex} style={chipStyle(isChecked("solicito", ex))} onClick={() => toggleOpcao("solicito", ex)}>
                    {isChecked("solicito", ex) && <i className="ti ti-check" style={{ fontSize: "11px" }} />}{ex}
                  </span>
                ))}
              </div>
            </>
          )}
          <textarea rows={3} value={pl.solicito || ""} onChange={e => set("solicito", e.target.value)} placeholder="Detalhe os exames solicitados..." />
        </Field>

        <Field label="3. Orientações">
          <div style={checkStyle}>
            {ORIENT_OPTS.map(o => (
              <span key={o} style={chipStyle(isChecked("orientacoes", o))} onClick={() => toggleOpcao("orientacoes", o)}>
                {isChecked("orientacoes", o) && <i className="ti ti-check" style={{ fontSize: "11px" }} />}{o}
              </span>
            ))}
          </div>
          {(() => {
            const problemasAtivos = PROBLEMAS.filter(p => (consulta.problemas || {})[p] && ORIENTACOES_POR_COMORBIDADE[p]);
            if (problemasAtivos.length === 0) return null;
            return (
              <div style={{ marginTop: "8px", marginBottom: "8px", padding: "10px 12px", background: "var(--color-background-secondary)", borderRadius: "8px" }}>
                <div style={{ fontSize: "12px", fontWeight: 600, marginBottom: "6px", color: "var(--color-text-secondary)" }}>
                  <i className="ti ti-list-details" aria-hidden="true"></i> Orientações sugeridas por comorbidade ativa (clique para inserir):
                </div>
                <div style={{ display: "flex", flexDirection: "column", gap: "4px" }}>
                  {problemasAtivos.map(p => (
                    <button
                      key={p}
                      onClick={() => {
                        const atual = pl.orientacoes || "";
                        const textoOrientacao = ORIENTACOES_POR_COMORBIDADE[p];
                        if (atual.includes(textoOrientacao)) return;
                        const separador = atual.trim() ? "\n" : "";
                        set("orientacoes", atual + separador + `${p}: ${textoOrientacao}`);
                      }}
                      style={{ textAlign: "left", fontSize: "11px", padding: "5px 9px", background: "var(--color-background-primary)", border: "0.5px solid var(--color-border-tertiary)", borderRadius: "6px" }}
                      title={ORIENTACOES_POR_COMORBIDADE[p]}
                    >
                      <strong>+ {p}</strong> — {ORIENTACOES_POR_COMORBIDADE[p].slice(0, 70)}...
                    </button>
                  ))}
                </div>
              </div>
            );
          })()}
          <textarea rows={3} value={pl.orientacoes || ""} onChange={e => set("orientacoes", e.target.value)} placeholder="Orientações adicionais..." />
        </Field>

        <Field label="4. Encaminho para">
          <div style={checkStyle}>
            {ENCAM_OPTS.map(o => (
              <span key={o} style={chipStyle(isChecked("encaminhamentos", o))} onClick={() => toggleOpcao("encaminhamentos", o)}>
                {isChecked("encaminhamentos", o) && <i className="ti ti-check" style={{ fontSize: "11px" }} />}{o}
              </span>
            ))}
          </div>
          <textarea rows={2} value={pl.encaminhamentos || ""} onChange={e => set("encaminhamentos", e.target.value)} placeholder="Encaminhamentos adicionais..." />
        </Field>

        <Field compact label="5. Retorno(s) agendado(s)">
          {(() => {
            const retornos = Array.isArray(pl.retornos) && pl.retornos.length > 0
              ? pl.retornos
              : (pl.retorno ? [{ id: "legado", data: pl.retorno, medico: "" }] : []);

            function atualizarRetornos(novaLista) {
              // Recalcula pl.retorno (data mais próxima) para manter compatibilidade com
              // Dashboard, exportação CSV e impressão, que usam o campo único.
              const datasValidas = novaLista.map(r => r.data).filter(Boolean).sort();
              updateConsulta(p => ({
                ...p,
                plano: { ...p.plano, retornos: novaLista, retorno: datasValidas[0] || "" },
              }));
            }

            function addRetorno() {
              atualizarRetornos([...retornos, { id: uid(), data: "", medico: "" }]);
            }
            function removeRetorno(id) {
              atualizarRetornos(retornos.filter(r => r.id !== id));
            }
            function setRetornoCampo(id, campo, valor) {
              atualizarRetornos(retornos.map(r => r.id === id ? { ...r, [campo]: valor } : r));
            }

            return (
              <div>
                {retornos.map((r) => (
                  <div key={r.id} style={{ display: "flex", gap: "6px", alignItems: "center", marginBottom: "6px" }}>
                    <input type="date" value={r.data || ""} onChange={e => setRetornoCampo(r.id, "data", e.target.value)} style={{ flex: "0 0 150px" }} />
                    <input value={r.medico || ""} onChange={e => setRetornoCampo(r.id, "medico", e.target.value)} placeholder="Nome do médico (opcional)" style={{ flex: 1 }} />
                    <button onClick={() => removeRetorno(r.id)} title="Remover esta data" style={{ padding: "4px 8px", flexShrink: 0 }}>
                      <i className="ti ti-x" aria-hidden="true"></i>
                    </button>
                  </div>
                ))}
                <button onClick={addRetorno} style={{ fontSize: "12px", display: "flex", alignItems: "center", gap: "4px" }}>
                  <i className="ti ti-plus" aria-hidden="true"></i>Adicionar outra data de retorno
                </button>
              </div>
            );
          })()}
          {(() => {
            const sugestao = sugerirRetorno(consulta, patient);
            if (!sugestao) return null;
            return (
              <div style={{ marginTop: "8px", display: "flex", alignItems: "center", gap: "8px", flexWrap: "wrap" }}>
                <span style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>
                  💡 Sugestão: <strong>{sugestao.dias} dias</strong> ({sugestao.motivo})
                </span>
                <button onClick={() => {
                  const novaData = addDays(consulta.data, sugestao.dias);
                  const retornosAtuais = Array.isArray(pl.retornos) && pl.retornos.length > 0
                    ? pl.retornos
                    : (pl.retorno ? [{ id: "legado", data: pl.retorno, medico: "" }] : []);
                  const novaLista = [...retornosAtuais, { id: uid(), data: novaData, medico: "" }];
                  const datasValidas = novaLista.map(r => r.data).filter(Boolean).sort();
                  updateConsulta(p => ({ ...p, plano: { ...p.plano, retornos: novaLista, retorno: datasValidas[0] || "" } }));
                }} style={{ fontSize: "11px", padding: "3px 10px" }}>
                  Usar {fmtDate(addDays(consulta.data, sugestao.dias))}
                </button>
              </div>
            );
          })()}
        </Field>
      </SectionCard>

      <SectionCard title="Pendências para próxima consulta" icon="ti-checklist">
        <div style={{ display: "flex", gap: "8px", marginBottom: "14px" }}>
          <input value={text} onChange={e => setText(e.target.value)} onKeyDown={e => e.key === "Enter" && add()} placeholder="Nova pendência..." style={{ flex: 1 }} />
          <button onClick={add}><i className="ti ti-plus" aria-hidden="true"></i></button>
        </div>
        {pendentes.length === 0 && feitas.length === 0 && <p style={{ fontSize: "13px", color: "var(--color-text-secondary)" }}>Nenhuma pendência registrada.</p>}
        {pendentes.map(item => (
          <div key={item.id} style={{ display: "flex", alignItems: "center", gap: "8px", padding: "6px 0", borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
            <input type="checkbox" checked={item.done} onChange={() => toggle(item.id)} />
            <span style={{ flex: 1, fontSize: "14px" }}>{item.text}</span>
            <button onClick={() => remove(item.id)} aria-label="Remover"><i className="ti ti-trash" aria-hidden="true"></i></button>
          </div>
        ))}
        {feitas.length > 0 && (
          <div style={{ marginTop: "10px" }}>
            <div style={{ fontSize: "12px", color: "var(--color-text-tertiary)", marginBottom: "4px" }}>Concluídas</div>
            {feitas.map(item => (
              <div key={item.id} style={{ display: "flex", alignItems: "center", gap: "8px", padding: "6px 0" }}>
                <input type="checkbox" checked={item.done} onChange={() => toggle(item.id)} />
                <span style={{ flex: 1, fontSize: "14px", textDecoration: "line-through", color: "var(--color-text-tertiary)" }}>{item.text}</span>
                <button onClick={() => remove(item.id)} aria-label="Remover"><i className="ti ti-trash" aria-hidden="true"></i></button>
              </div>
            ))}
          </div>
        )}
      </SectionCard>

      <SectionCard title="🩺 Impressão Geriátrica" icon="ti-notes" defaultOpen={true}>
        <p style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginTop: 0, marginBottom: "10px" }}>
          Síntese clínica da consulta — gere automaticamente a partir dos dados registrados e edite livremente conforme necessário.
        </p>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "8px", flexWrap: "wrap", gap: "8px" }}>
          <button
            onClick={() => set("omitirImpressaoGeriatricaNaImpressao", !pl.omitirImpressaoGeriatricaNaImpressao)}
            title={pl.omitirImpressaoGeriatricaNaImpressao ? "Esta seção não será incluída ao imprimir a consulta — clique para voltar a incluir" : "Clique para omitir esta seção ao imprimir a consulta (o texto continua salvo)"}
            style={{
              fontSize: "12px", display: "flex", alignItems: "center", gap: "6px",
              background: pl.omitirImpressaoGeriatricaNaImpressao ? "var(--color-background-warning)" : "transparent",
              color: pl.omitirImpressaoGeriatricaNaImpressao ? "var(--color-text-warning)" : undefined,
            }}
          >
            <i className={pl.omitirImpressaoGeriatricaNaImpressao ? "ti ti-eye-off" : "ti ti-eye"} aria-hidden="true"></i>
            {pl.omitirImpressaoGeriatricaNaImpressao ? "Omitida da impressão — clique para incluir" : "Omitir da impressão"}
          </button>
          <button onClick={() => set("impressaoGeriatrica", gerarImpressaoGeriatrica(consulta, patient))} style={{ fontSize: "12px", display: "flex", alignItems: "center", gap: "6px" }}>
            <i className="ti ti-wand" aria-hidden="true"></i>Gerar automaticamente
          </button>
        </div>
        <textarea
          rows={8}
          value={pl.impressaoGeriatrica || ""}
          onChange={e => set("impressaoGeriatrica", e.target.value)}
          placeholder='Clique em "Gerar automaticamente" para uma síntese inicial a partir dos dados da consulta, ou escreva livremente...'
        />
      </SectionCard>
    </div>
  );
}


// ============================================================
// CALCULADORA DE RISCO CARDIOVASCULAR — FRAMINGHAM + PREVENT
// ============================================================
function CardiovascularRisk({ consulta, patient }) {
  const labs = consulta.labsTexto || "";
  const ef = consulta.exameFisico || {};
  const idade = calcIdade(patient?.ident?.dn);
  const sexo = patient?.ident?.sexo || "";
  const temHAS = consulta.problemas?.["HAS"];
  const temDM2 = consulta.problemas?.["DM2"];
  const tabagismo = (consulta.antecedentes || {}).tabagismo || "";
  const tabagista = tabagismo === "Tabagista atual";

  // Extrai CT e HDL dos labs
  const matchCT = labs.match(/\b(?:ct|col(?:esterol)?\s*total)\b[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const matchHDL = labs.match(/(?:hdl)[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const matchPA = (ef.paSentado || "").match(/(\d+)/);

  const CT = matchCT ? parseInt(matchCT[1]) : null;
  const HDL = matchHDL ? parseInt(matchHDL[1]) : null;
  const PAS = matchPA ? parseInt(matchPA[1]) : null;

  const faltandoCV = [];
  if (!idade) faltandoCV.push("data de nascimento do paciente");
  if (!sexo) faltandoCV.push("sexo do paciente");
  if (!CT) faltandoCV.push("colesterol total (nos Exames)");
  if (!HDL) faltandoCV.push("HDL (nos Exames)");
  if (!PAS) faltandoCV.push("PA sentado (no Exame Físico)");

  if (faltandoCV.length > 0) {
    return (
      <div style={{ marginBottom: "10px", fontSize: "12px", color: "var(--color-text-tertiary)", padding: "8px 10px", background: "var(--color-background-secondary)", borderRadius: "6px" }}>
        ❤ Estratificação de risco cardiovascular: preencha {faltandoCV.join(", ")} para calcular.
      </div>
    );
  }

  // Framingham simplificado (pontos ATP III)
  function framingham() {
    let pts = 0;
    const F = sexo === "F";

    // Idade
    if (F) {
      if (idade < 40) pts -= 7;
      else if (idade <= 44) pts -= 3;
      else if (idade <= 49) pts += 3;
      else if (idade <= 54) pts += 6;
      else if (idade <= 59) pts += 8;
      else if (idade <= 64) pts += 10;
      else if (idade <= 69) pts += 12;
      else if (idade <= 74) pts += 14;
      else pts += 16;
    } else {
      if (idade < 35) pts -= 1;
      else if (idade <= 39) pts += 0;
      else if (idade <= 44) pts += 1;
      else if (idade <= 49) pts += 2;
      else if (idade <= 54) pts += 3;
      else if (idade <= 59) pts += 4;
      else if (idade <= 64) pts += 5;
      else if (idade <= 69) pts += 6;
      else pts += 7;
    }

    // CT (mg/dL)
    if (F) {
      if (CT < 160) pts += 0;
      else if (CT <= 199) pts += 4;
      else if (CT <= 239) pts += 8;
      else if (CT <= 279) pts += 11;
      else pts += 13;
    } else {
      if (CT < 160) pts -= 3;
      else if (CT <= 199) pts += 0;
      else if (CT <= 239) pts += 1;
      else if (CT <= 279) pts += 2;
      else pts += 3;
    }

    // HDL
    if (HDL < 40) pts += 2;
    else if (HDL <= 49) pts += 1;
    else if (HDL <= 59) pts += 0;
    else pts -= 1;

    // PA sistólica
    if (PAS < 120) pts += 0;
    else if (PAS <= 129) pts += F ? 1 : 0;
    else if (PAS <= 139) pts += F ? 2 : 1;
    else if (PAS <= 159) pts += F ? 3 : 2;
    else pts += F ? 4 : 3;

    // Tabagismo
    if (tabagista) pts += F ? 3 : 4;

    // Converter pontos em %
    const tabelaM = { "-1": 2, "0": 3, "1": 3, "2": 4, "3": 5, "4": 7, "5": 8, "6": 10, "7": 13, "8": 16, "9": 20, "10": 25, "11": 31, "12": 37, "13": 45, "14": 53, "15": 61, "16": 68, "17": 75 };
    const tabelaF = { "-2": 1, "-1": 1, "0": 1, "1": 2, "2": 2, "3": 3, "4": 4, "5": 5, "6": 6, "7": 7, "8": 8, "9": 9, "10": 10, "11": 11, "12": 13, "13": 15, "14": 18, "15": 20, "16": 24, "17": 27, "18": 32, "19": 37, "20": 43, "21": 50, "22": 56, "23": 62, "24": 68, "25": 74 };
    const tabela = F ? tabelaF : tabelaM;
    const key = String(Math.min(Math.max(pts, F ? -2 : -1), F ? 25 : 17));
    return { pts, risco: tabela[key] || (pts > 17 ? 75 : 1) };
  }

  const { pts, risco } = framingham();
  const nivel = risco < 10 ? "Baixo" : risco < 20 ? "Intermediário" : "Alto";
  const cor = risco < 10 ? "success" : risco < 20 ? "warning" : "danger";

  return (
    <div style={{ background: `var(--color-background-${cor})`, border: `0.5px solid var(--color-border-${cor})`, borderRadius: "8px", padding: "12px 14px", fontSize: "13px", marginBottom: "10px" }}>
      <div style={{ fontWeight: 700, color: `var(--color-text-${cor})`, marginBottom: "6px" }}>
        🫀 Risco Cardiovascular em 10 anos (Framingham): <strong>{risco}% — {nivel}</strong>
      </div>
      <div style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>
        Baseado em: CT {CT} · HDL {HDL} · PAS {PAS} · Sexo {sexo} · Idade {idade} · {tabagista ? "Tabagista" : "Não tabagista"}
        {temHAS ? " · HAS" : ""}{temDM2 ? " · DM2" : ""}
      </div>
      <div style={{ fontSize: "11px", marginTop: "4px", color: "var(--color-text-tertiary)" }}>
        ⚠ Valores extraídos automaticamente dos labs. Confira os dados antes de usar clinicamente.
      </div>
    </div>
  );
}

// ============================================================
// CALCULADORA FRAX
// ============================================================
function FraxCalc({ consulta, patient }) {
  const [show, setShow] = useState(false);
  const [campos, setCampos] = useState({
    fraturaPrev: false, parenteFratura: false, tabagismo: false,
    corticoide: false, artrite: false, dm2sec: false, alcool: false,
    dmo: "", tScore: "",
  });

  const idade = calcIdade(patient?.ident?.dn);
  const sexo = patient?.ident?.sexo || "";
  const aga = consulta.aga || {};
  const peso = parseFloat(aga.peso) || 0;
  const altura = parseFloat(aga.altura) * 100 || 0; // em cm

  const faltando = [];
  if (!idade) faltando.push("data de nascimento do paciente");
  if (!sexo) faltando.push("sexo do paciente");
  if (!peso) faltando.push("peso (aba AGA)");
  if (!altura) faltando.push("altura (aba AGA)");

  if (faltando.length > 0) {
    return (
      <div style={{ marginBottom: "10px", fontSize: "12px", color: "var(--color-text-tertiary)", padding: "8px 10px", background: "var(--color-background-secondary)", borderRadius: "6px" }}>
        🦴 FRAX (risco de fratura): preencha {faltando.join(", ")} para calcular.
      </div>
    );
  }

  // FRAX simplificado sem DXA (estimativa clínica)
  // Baseado nos coeficientes da versão Brasil
  function calcFrax() {
    const F = sexo === "F";
    let risco10 = F ? 3.5 : 2.0; // base

    // Fatores de risco independentes
    if (idade >= 65) risco10 += F ? 3 : 2;
    if (idade >= 75) risco10 += F ? 3 : 2;
    if (campos.fraturaPrev) risco10 += F ? 4 : 3;
    if (campos.parenteFratura) risco10 += 1.5;
    if (campos.tabagismo) risco10 += 1;
    if (campos.corticoide) risco10 += 2;
    if (campos.artrite) risco10 += 1;
    if (campos.alcool) risco10 += 1;

    // IMC baixo
    const imc = peso / ((altura/100) ** 2);
    if (imc < 20) risco10 += 1.5;

    // T-score se disponível
    const ts = parseFloat(campos.tScore);
    if (!isNaN(ts)) {
      if (ts <= -2.5) risco10 += 4;
      else if (ts <= -2.0) risco10 += 2;
      else if (ts <= -1.5) risco10 += 1;
    }

    return Math.min(risco10, 40).toFixed(1);
  }

  const risco = parseFloat(calcFrax());
  const nivel = risco < 10 ? "Baixo" : risco < 20 ? "Intermediário" : "Alto";
  const cor = risco < 10 ? "success" : risco < 20 ? "warning" : "danger";
  const indicaTto = risco >= 20 || (risco >= 10 && parseFloat(campos.tScore) <= -1.5);

  const set = (k, v) => setCampos(p => ({ ...p, [k]: v }));

  return (
    <div style={{ marginBottom: "10px" }}>
      <button onClick={() => setShow(!show)} style={{ fontSize: "13px", display: "flex", alignItems: "center", gap: "6px" }}>
        🦴 {show ? "Fechar" : "Calcular"} FRAX (risco de fratura)
      </button>
      {show && (
        <div style={{ marginTop: "10px", border: "0.5px solid var(--color-border-tertiary)", borderRadius: "8px", padding: "14px" }}>
          <div style={{ fontSize: "13px", fontWeight: 600, marginBottom: "10px" }}>Fatores de risco FRAX</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(200px, 1fr))", gap: "8px", marginBottom: "10px" }}>
            {[
              ["fraturaPrev", "Fratura prévia por fragilidade"],
              ["parenteFratura", "Pai ou mãe com fratura de quadril"],
              ["tabagismo", "Tabagismo atual"],
              ["corticoide", "Corticoide oral (≥ 3 meses)"],
              ["artrite", "Artrite reumatoide"],
              ["alcool", "Etilismo (≥ 3 doses/dia)"],
            ].map(([k, label]) => (
              <label key={k} style={{ display: "flex", alignItems: "center", gap: "6px", fontSize: "13px" }}>
                <input type="checkbox" checked={campos[k]} onChange={e => set(k, e.target.checked)} />{label}
              </label>
            ))}
          </div>
          <div style={{ display: "flex", gap: "12px", flexWrap: "wrap" }}>
            <Field label="T-score (colo do fêmur, se disponível)">
              <input value={campos.tScore} onChange={e => set("tScore", e.target.value)} placeholder="ex: -2.5" style={{ maxWidth: "120px" }} />
            </Field>
          </div>
          <div style={{ marginTop: "12px", background: `var(--color-background-${cor})`, border: `0.5px solid var(--color-border-${cor})`, borderRadius: "8px", padding: "10px 14px" }}>
            <div style={{ fontWeight: 700, color: `var(--color-text-${cor})` }}>
              Risco estimado de fratura maior em 10 anos: {risco}% — {nivel}
            </div>
            {indicaTto && (
              <div style={{ fontSize: "12px", marginTop: "4px" }}>
                ✅ Limiar de tratamento atingido — considerar terapia antirreabsortiva.
              </div>
            )}
            <div style={{ fontSize: "11px", marginTop: "4px", color: "var(--color-text-tertiary)" }}>
              Estimativa clínica simplificada. Para cálculo oficial acesse: <a href="https://www.sheffield.ac.uk/FRAX/tool.aspx?country=55" target="_blank" rel="noreferrer">FRAX Brasil (Sheffield)</a>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

// ============================================================
// DASHBOARD ESTATÍSTICO MELHORADO
// ============================================================
// ============================================================
// RELATÓRIO PDF DO DASHBOARD — resumo executivo das estatísticas
// da população de pacientes, para compartilhar com a coordenação
// da residência/preceptoria. Reaproveita o PrintShell (exportação
// PDF via html2canvas + jsPDF já implementada para os prontuários).
// ============================================================
function RelatorioDashboardPrint({ stats, onClose }) {
  const hoje = new Date().toLocaleDateString("pt-BR");
  const sectionTitle = { fontWeight: 700, fontSize: "13px", marginTop: "16px", marginBottom: "6px", borderBottom: "1px solid #ccc", paddingBottom: "3px" };
  const row = { display: "flex", justifyContent: "space-between", fontSize: "12px", padding: "3px 0" };

  return (
    <PrintShell title="Relatório do Dashboard" onClose={onClose} fileName={`Relatorio_Dashboard_${hoje.replace(/\//g, "-")}`}>
      <div id="print-content">
        <div style={{ textAlign: "center", marginBottom: "16px" }}>
          <div style={{ fontWeight: 700, fontSize: "16px" }}>Relatório Executivo — Ambulatório de Geriatria</div>
          <div style={{ fontSize: "12px", color: "#555" }}>Gerado em {hoje}</div>
        </div>

        <div style={sectionTitle}>RESUMO GERAL</div>
        <div style={row}><span>Total de pacientes ativos</span><strong>{stats.total}</strong></div>
        <div style={row}><span>Média de medicamentos por paciente</span><strong>{stats.mediaMeds}</strong></div>
        <div style={row}><span>Média de comorbidades por paciente</span><strong>{stats.mediaComorbidades}</strong></div>
        <div style={row}><span>Polifarmácia (≥5 medicações)</span><strong>{stats.polifarmacia} ({stats.pct(stats.polifarmacia)}%)</strong></div>
        <div style={row}><span>Pacientes frágeis (FRAIL)</span><strong>{stats.fragil} ({stats.pct(stats.fragil)}%)</strong></div>
        <div style={row}><span>Pacientes complexos</span><strong>{stats.complexos} ({stats.pct(stats.complexos)}%)</strong></div>
        <div style={row}><span>Retornos vencidos</span><strong>{stats.retornoVencido}</strong></div>
        <div style={row}><span>Sarcopenia provável</span><strong>{stats.comSarcopenia} ({stats.pct(stats.comSarcopenia)}%)</strong></div>

        <div style={sectionTitle}>PERFIL DE FRAGILIDADE (FRAIL)</div>
        <div style={row}><span>Robusto</span><strong>{stats.robusto} ({stats.pct(stats.robusto)}%)</strong></div>
        <div style={row}><span>Pré-frágil</span><strong>{stats.prefragil} ({stats.pct(stats.prefragil)}%)</strong></div>
        <div style={row}><span>Frágil</span><strong>{stats.fragil} ({stats.pct(stats.fragil)}%)</strong></div>

        <div style={sectionTitle}>DISTRIBUIÇÃO POR FAIXA ETÁRIA</div>
        {Object.entries(stats.fx).map(([faixa, n]) => (
          <div key={faixa} style={row}><span>{faixa} anos</span><strong>{n} ({stats.pct(n)}%)</strong></div>
        ))}

        <div style={sectionTitle}>SEXO</div>
        <div style={row}><span>Feminino</span><strong>{stats.nF} ({stats.pct(stats.nF)}%)</strong></div>
        <div style={row}><span>Masculino</span><strong>{stats.nM} ({stats.pct(stats.nM)}%)</strong></div>

        <div style={sectionTitle}>COMORBIDADES MAIS PREVALENTES</div>
        {stats.topComorbidades.map(([nome, n]) => (
          <div key={nome} style={row}><span>{nome}</span><strong>{n} ({stats.pct(n)}%)</strong></div>
        ))}

        <div style={sectionTitle}>MÉDIAS CLÍNICAS POR SUBGRUPO</div>
        <div style={row}><span>HbA1c média (DM2)</span><strong>{stats.mediaHbA1c ? `${stats.mediaHbA1c}%` : "—"}</strong></div>
        <div style={row}><span>PA média (HAS)</span><strong>{stats.mediaPA && stats.mediaPAD ? `${stats.mediaPA}/${stats.mediaPAD} mmHg` : "—"}</strong></div>
        <div style={row}><span>TFG média (DRC)</span><strong>{stats.mediaTFG ? `${stats.mediaTFG} mL/min` : "—"}</strong></div>

        <div style={{ fontSize: "10px", color: "#888", marginTop: "20px", borderTop: "1px solid #ddd", paddingTop: "8px" }}>
          Relatório gerado automaticamente a partir dos dados registrados no prontuário eletrônico. Estatísticas descritivas — não substituem revisão clínica individualizada.
        </div>
      </div>
    </PrintShell>
  );
}

function Dashboard({ patients }) {
  const [showRelatorioPDF, setShowRelatorioPDF] = useState(false);

  function exportarExcel() {
    const ativos = patients.filter(p => !p.deletedAt);
    const headers = [
      // Identificação
      "Nome", "Prontuário", "CPF", "DN", "Idade", "Sexo", "Naturalidade", "Procedência",
      "Profissão", "Escolaridade", "Estado civil", "Mora com", "Telefone", "Acompanhante", "Cuidador",
      // Última consulta
      "Data última consulta", "Nº consultas", "Queixas",
      // Sinais vitais
      "PA sentado", "PA em pé", "FC", "FR", "SatO2", "Temp", "Peso", "HGT", "EVA (dor)",
      // AGA — funcionalidade
      "AIVD (Lawton)", "AIVD Justificativa", "ABVD (Katz)", "ABVD Justificativa",
      // AGA — fragilidade
      "FRAIL score", "Perfil fragilidade",
      // AGA — cognição
      "MEEM", "MoCA", "Relógio", "PHQ-9",
      // AGA — nutrição
      "IMC", "Classificação IMC", "Circunf. panturrilha", "Força preensão (kgf)",
      // AGA — quedas
      "Quedas no último ano", "Nº quedas",
      // Antecedentes
      "Tabagismo", "Etilismo", "Cirurgias prévias", "Internamentos", "Alergias", "Histórico familiar",
      // Medicações
      "Nº medicamentos", "Medicações em uso", "Polifarmácia",
      // Alertas
      "Beers detectados", "Interações detectadas",
      // Labs
      "Exames laboratoriais", "Exames de imagem",
      // Comorbidades
      "Comorbidades (lista)", "Nº comorbidades", "HAS", "DM2", "DAC", "AVC", "DRC", "Dislipidemia",
      "Hipotireoidismo", "Osteoporose", "Insuficiência cardíaca", "FA", "DPOC", "Demência",
      // Plano
      "Solicitado", "Orientações", "Encaminhamentos", "Retorno programado",
      // Rastreio
      "Vacina influenza", "Vacina pneumo", "Vacina COVID",
    ];

    const rows = [headers];

    ativos.forEach(p => {
      const i = p.ident || {};
      const consultas = (p.consultas || []).filter(c => !c.deletedAt).sort((a, b) => new Date(b.data) - new Date(a.data));
      const ult = consultas[0] || {};
      const aga = ult.aga || {};
      const ef = ult.exameFisico || {};
      const ant = ult.antecedentes || {};
      const pl = ult.plano || {};
      const prob = ult.problemas || {};
      const custom = (ult.problemasCustom || []).filter(c => c.checked).map(c => c.nome);
      const vac = ult.vacinas || {};

      // Fragilidade
      const frailScore = Object.values(aga.frail || {}).filter(Boolean).length;
      const frailClass = frailScore === 0 ? "Robusto" : frailScore <= 2 ? "Pré-frágil" : "Frágil";

      // AIVD/ABVD
      const aivdCount = Object.values(aga.aivd || {}).filter(Boolean).length;
      const abvdCount = Object.values(aga.abvd || {}).filter(Boolean).length;

      // Medicações
      const medsLista = (ult.medicacoesTexto || "").split("\n").filter(l => l.trim());
      const numMeds = medsLista.length;
      const beers = medsLista.filter(l => checkBeers(l)).join("; ");
      const interacoes = checkInteracoes(ult.medicacoesTexto || "").join("; ");

      // Comorbidades
      const ativosProb = PROBLEMAS.filter(pr => prob[pr]);
      const todasComorbidades = [...ativosProb, ...custom];
      const idade = calcIdade(i.dn);

      // IMC
      const imc = calcIMC(aga.peso, aga.altura);
      const imcLabel = imc ? (parseFloat(imc) <= 22 ? "Baixo peso" : parseFloat(imc) < 27 ? "Eutrofia" : "Sobrepeso") : "";

      // Vacinas
      const vacInfluenza = vac.influenza?.dose ? "Sim" : "Não registrada";
      const vacPneumo = (vac.pneumo?.vpc20 || vac.pneumo?.vpc13) ? "Sim" : "Não registrada";
      const vacCovid = vac.covid?.dose ? "Sim" : "Não registrada";

      rows.push([
        // Identificação
        i.nome || "", i.prontuario || "", i.cpf || "", i.dn || "", idade != null ? idade : "",
        i.sexo || "", i.natural || "", i.procedente || "",
        i.profissao || "", i.escolaridade || "", i.estadoCivil || "", i.moraCom || "",
        i.telefone || "", i.acompanhante || "", i.cuidador || "",
        // Última consulta
        ult.data ? fmtDate(ult.data) : "", consultas.length, ult.queixas || "",
        // Sinais vitais
        ef.paSentado || "", ef.paEmPe || "", ef.fc || "", ef.fr || "",
        ef.sato2 || "", ef.temp || "", ef.peso || aga.peso || "", ef.hgt || "", ef.eva || "",
        // Funcionalidade
        `${aivdCount}/9`, aga.aivdJustificativa || "",
        `${abvdCount}/6`, aga.abvdJustificativa || "",
        // Fragilidade
        `${frailScore}/5`, frailClass,
        // Cognição
        aga.meem || "", aga.moca || "", aga.minicogRelogio === "1" ? "Normal" : aga.minicogRelogio === "0" ? "Anormal" : "", aga.phq9 || "",
        // Nutrição
        imc || "", imcLabel, aga.circPanturrilha || "", aga.testeForca || "",
        // Quedas
        aga.quedas || "", aga.quedasNum || "",
        // Antecedentes
        ant.tabagismo || "", ant.etilismo || "", ant.cirurgias || "",
        ant.internamentos || "", ant.alergias || "", ant.historicoFamiliar || "",
        // Medicações
        numMeds, medsLista.join("; "), numMeds >= 5 ? "Sim" : "Não",
        // Alertas
        beers, interacoes,
        // Labs
        ult.labsTexto || "", ult.imagemTexto || "",
        // Comorbidades
        todasComorbidades.join("; "), todasComorbidades.length,
        prob["HAS"] ? "Sim" : "Não", prob["DM2"] ? "Sim" : "Não",
        prob["DAC"] ? "Sim" : "Não", prob["AVC"] ? "Sim" : "Não",
        prob["DRC"] ? "Sim" : "Não", prob["Dislipidemia"] ? "Sim" : "Não",
        prob["Hipotireoidismo"] ? "Sim" : "Não", prob["Osteoporose"] ? "Sim" : "Não",
        prob["IC"] ? "Sim" : "Não", prob["FA"] ? "Sim" : "Não",
        prob["DPOC"] ? "Sim" : "Não",
        temDiagnosticoDemencia(ult) ? "Sim" : "Não",
        // Plano
        pl.solicito || "", pl.orientacoes || "", pl.encaminhamentos || "", pl.retorno || "",
        // Vacinas
        vacInfluenza, vacPneumo, vacCovid,
      ]);
    });

    const csv = rows.map(r => r.map(c => `"${String(c).replace(/"/g, '""')}"`).join(",")).join("\n");
    const bom = "\uFEFF";
    const blob = new Blob([bom + csv], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `pacientes_completo_${new Date().toLocaleDateString("pt-BR").replace(/\//g, "-")}.csv`;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }

  function backupJSON() {
    const dados = { exportadoEm: new Date().toISOString(), totalPacientes: patients.length, pacientes: patients };
    const blob = new Blob([JSON.stringify(dados, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `backup_prontuario_${new Date().toLocaleDateString("pt-BR").replace(/\//g, "-")}.json`;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }
  const ativos = patients.filter(p => !p.deletedAt);
  const total = ativos.length;
  if (total === 0) return <div style={{ textAlign: "center", padding: "2rem", color: "var(--color-text-secondary)" }}>Nenhum paciente cadastrado.</div>;

  // Coleta dados da última consulta de cada paciente
  const dados = ativos.map(p => {
    const consultas = (p.consultas || []).filter(c => !c.deletedAt).sort((a, b) => new Date(b.data) - new Date(a.data));
    const ult = consultas[0] || {};
    const problemas = ult.problemas || {};
    const custom = (ult.problemasCustom || []).filter(c => c.checked);
    const meds = (ult.medicacoesTexto || "").split("\n").filter(l => l.trim()).length;
    const frail = Object.values((ult.aga || {}).frail || {}).filter(Boolean).length;
    const idade = calcIdade(p.ident.dn);
    const sexo = p.ident.sexo || "";
    const imc = calcIMC((ult.aga || {}).peso, (ult.aga || {}).altura);
    const forcaNum = parseFloat((ult.aga || {}).testeForca);
    const circNum = parseFloat((ult.aga || {}).circPanturrilha);
    const sarcopenia = (!isNaN(forcaNum) && (sexo === "M" ? forcaNum < 27 : forcaNum < 16)) || (!isNaN(circNum) && circNum < 31);
    const sarcopeniaForca = !isNaN(forcaNum) && (sexo === "M" ? forcaNum < 27 : forcaNum < 16);
    const sarcopeniaCirc = !isNaN(circNum) && circNum < 31;
    const numComorbidades = Object.values(problemas).filter(Boolean).length + custom.length;
    const dataUltConsulta = ult.data || null;
    const retorno = (ult.plano || {}).retorno || null;
    const retornoVencido = retorno && new Date(retorno) < new Date();
    const labs = (ult.labsTexto || "").toLowerCase();
    // Extrai HbA1c
    const mHbA1c = labs.match(/(?:hba1c|glicada|hemoglobina glicada)[^\d]*(\d+[,.]\d+|\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
    const hba1c = mHbA1c ? parseFloat(mHbA1c[1].replace(",", ".")) : null;
    // Extrai PA sistólica
    const ef = ult.exameFisico || {};
    const mPA = (ef.paSentado || "").match(/(\d+)\s*[xX\/]\s*(\d+)/);
    const pas = mPA ? parseInt(mPA[1]) : null;
    const pad = mPA ? parseInt(mPA[2]) : null;
    // Extrai TFG (calculada ou nos labs)
    const mTFG = labs.match(/(?:tfg|tgf|egfr|taxa de filtra)[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
    let tfgVal = mTFG ? parseInt(mTFG[1]) : null;
    if (!tfgVal && idade) {
      const mCr = labs.match(/\b(?:cr(?:eatinina)?)\b[^\d]*(\d+[,.]\d+|\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
      if (mCr) {
        const cr = parseFloat(mCr[1].replace(",", "."));
        if (cr > 0 && cr < 20) {
          const kappa = sexo === "F" ? 0.7 : 0.9;
          const alpha = sexo === "F" ? -0.241 : -0.302;
          const crK = cr / kappa;
          tfgVal = Math.round(142 * Math.pow(Math.min(crK,1), alpha) * Math.pow(Math.max(crK,1), -1.2) * Math.pow(0.9938, idade) * (sexo === "F" ? 1.012 : 1));
        }
      }
    }
    // Data de criação do paciente para curva de crescimento
    const dataCriacao = p.createdAt ? new Date(p.createdAt) : null;
    return {
      problemas, custom, meds, frail, idade, sexo, imc, sarcopenia, sarcopeniaForca, sarcopeniaCirc,
      numComorbidades, dataUltConsulta, retornoVencido, nome: p.ident.nome, id: p.id,
      hba1c, pas, pad, tfgVal, dataCriacao,
      temDadosForca: !isNaN(forcaNum), temDadosCirc: !isNaN(circNum),
    };
  });

  // Fragilidade
  const robusto   = dados.filter(d => d.frail === 0).length;
  const prefragil = dados.filter(d => d.frail >= 1 && d.frail <= 2).length;
  const fragil    = dados.filter(d => d.frail >= 3).length;
  const semDadosFrail = total - robusto - prefragil - fragil;

  // Médias clínicas por subgrupo
  const dm2 = dados.filter(d => d.problemas["DM2"]);
  const hba1cs = dm2.filter(d => d.hba1c !== null && d.hba1c > 3 && d.hba1c < 15).map(d => d.hba1c);
  const mediaHbA1c = hba1cs.length > 0 ? (hba1cs.reduce((a,b) => a+b, 0) / hba1cs.length).toFixed(1) : null;

  const has = dados.filter(d => d.problemas["HAS"]);
  const pasValores = has.filter(d => d.pas !== null).map(d => d.pas);
  const mediaPA = pasValores.length > 0 ? Math.round(pasValores.reduce((a,b) => a+b, 0) / pasValores.length) : null;
  const padValores = has.filter(d => d.pad !== null).map(d => d.pad);
  const mediaPAD = padValores.length > 0 ? Math.round(padValores.reduce((a,b) => a+b, 0) / padValores.length) : null;

  const drc = dados.filter(d => d.problemas["DRC"]);
  const tfgs = drc.filter(d => d.tfgVal !== null && d.tfgVal > 0).map(d => d.tfgVal);
  const mediaTFG = tfgs.length > 0 ? Math.round(tfgs.reduce((a,b) => a+b, 0) / tfgs.length) : null;

  // Sarcopenia
  const comSarcopenia = dados.filter(d => d.sarcopenia).length;
  const comSarcopeniaForca = dados.filter(d => d.sarcopeniaForca).length;
  const comSarcopeniaCirc = dados.filter(d => d.sarcopeniaCirc).length;
  const semDadosSarcopenia = dados.filter(d => !d.temDadosForca && !d.temDadosCirc).length;

  // Crescimento mensal — últimos 12 meses
  const agora = new Date();
  const mesesLabels = [];
  const mesesCounts = [];
  for (let i = 11; i >= 0; i--) {
    const d = new Date(agora.getFullYear(), agora.getMonth() - i, 1);
    const label = d.toLocaleDateString("pt-BR", { month: "short", year: "2-digit" });
    mesesLabels.push(label);
    const count = dados.filter(p => {
      if (!p.dataCriacao) return false;
      return p.dataCriacao.getFullYear() === d.getFullYear() && p.dataCriacao.getMonth() === d.getMonth();
    }).length;
    mesesCounts.push(count);
  }

  // Medicamentos
  const totalMeds = dados.reduce((a, d) => a + d.meds, 0);
  const mediaMeds = total > 0 ? (totalMeds / total).toFixed(1) : 0;
  const polifarmacia  = dados.filter(d => d.meds >= 5).length;
  const polimedicacao = dados.filter(d => d.meds >= 10).length;

  // Faixa etária
  const fx = { "<65": 0, "65-74": 0, "75-84": 0, "≥85": 0, "NI": 0 };
  dados.forEach(d => {
    if (d.idade == null) fx["NI"]++;
    else if (d.idade < 65) fx["<65"]++;
    else if (d.idade <= 74) fx["65-74"]++;
    else if (d.idade <= 84) fx["75-84"]++;
    else fx["≥85"]++;
  });

  // Sexo
  const nF = dados.filter(d => d.sexo === "F").length;
  const nM = dados.filter(d => d.sexo === "M").length;

  // Comorbidades
  const prevComorbidades = {};
  PROBLEMAS.forEach(pr => {
    const n = dados.filter(d => d.problemas[pr]).length;
    if (n > 0) prevComorbidades[pr] = n;
  });
  const topComorbidades = Object.entries(prevComorbidades).sort((a, b) => b[1] - a[1]).slice(0, 10);

  // IMC
  const imcBaixo   = dados.filter(d => d.imc && parseFloat(d.imc) <= 22).length;
  const imcNormal  = dados.filter(d => d.imc && parseFloat(d.imc) > 22 && parseFloat(d.imc) < 27).length;
  const imcSobrepeso = dados.filter(d => d.imc && parseFloat(d.imc) >= 27).length;
  const semIMC     = total - imcBaixo - imcNormal - imcSobrepeso;

  // Retorno vencido
  const retornoVencido = dados.filter(d => d.retornoVencido);

  // Complexidade
  const complexos  = dados.filter(d => d.numComorbidades >= 5 || d.meds >= 10 || d.frail >= 3).length;
  const moderados  = dados.filter(d => !( d.numComorbidades >= 5 || d.meds >= 10 || d.frail >= 3) && (d.numComorbidades >= 3 || d.meds >= 5 || d.frail >= 1)).length;
  const simples    = total - complexos - moderados;

  // Média de comorbidades
  const mediaComorbidades = total > 0 ? (dados.reduce((a, d) => a + d.numComorbidades, 0) / total).toFixed(1) : 0;

  // Helpers visuais
  const pct = (n) => total > 0 ? Math.round(n / total * 100) : 0;
  const Bar = ({ valor, max, cor }) => (
    <div style={{ height: "8px", background: "var(--color-background-secondary)", borderRadius: "4px", overflow: "hidden", marginTop: "3px" }}>
      <div style={{ height: "100%", width: `${max > 0 ? Math.round(valor/max*100) : 0}%`, background: cor || "var(--color-border-info)", borderRadius: "4px", transition: "width 0.5s" }} />
    </div>
  );
  const StatRow = ({ label, n, cor }) => (
    <div style={{ marginBottom: "10px" }}>
      <div style={{ display: "flex", justifyContent: "space-between", fontSize: "13px", marginBottom: "2px" }}>
        <span>{label}</span>
        <span style={{ fontWeight: 600, color: cor }}>{n} ({pct(n)}%)</span>
      </div>
      <Bar valor={n} max={total} cor={cor} />
    </div>
  );

  return (
    <div>
      {/* Cards de resumo */}
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(140px, 1fr))", gap: "10px", marginBottom: "16px" }}>
        {[
          { label: "Pacientes", valor: total, icon: "ti-users", cor: "var(--color-text-info)" },
          { label: "Média de medicamentos", valor: mediaMeds, icon: "ti-pill", cor: "var(--color-text-secondary)" },
          { label: "Média de comorbidades", valor: mediaComorbidades, icon: "ti-list-check", cor: "var(--color-text-secondary)" },
          { label: "Polifarmácia ≥5", valor: `${polifarmacia} (${pct(polifarmacia)}%)`, icon: "ti-alert-circle", cor: "var(--color-text-warning)" },
          { label: "Frágeis", valor: `${fragil} (${pct(fragil)}%)`, icon: "ti-wheelchair", cor: "var(--color-text-danger)" },
          { label: "Complexos", valor: `${complexos} (${pct(complexos)}%)`, icon: "ti-alert-triangle", cor: "var(--color-text-danger)" },
          { label: "Retorno vencido", valor: retornoVencido.length, icon: "ti-calendar-off", cor: retornoVencido.length > 0 ? "var(--color-text-warning)" : "var(--color-text-secondary)" },
          { label: "Sarcopenia provável", valor: `${comSarcopenia} (${pct(comSarcopenia)}%)`, icon: "ti-run", cor: "var(--color-text-warning)" },
        ].map(({ label, valor, icon, cor }) => (
          <div key={label} style={{ border: "0.5px solid var(--color-border-tertiary)", borderRadius: "10px", padding: "12px", background: "var(--color-background-primary)", textAlign: "center" }}>
            <i className={`ti ${icon}`} style={{ fontSize: "20px", color: cor }} />
            <div style={{ fontSize: "20px", fontWeight: 700, margin: "4px 0", color: cor }}>{valor}</div>
            <div style={{ fontSize: "11px", color: "var(--color-text-secondary)", lineHeight: 1.3 }}>{label}</div>
          </div>
        ))}
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "12px", marginBottom: "12px" }}>
        {/* Fragilidade */}
        <SectionCard title="Perfil de fragilidade (FRAIL)" icon="ti-heart-rate-monitor">
          <StatRow label="Robusto" n={robusto} cor="var(--color-border-success)" />
          <StatRow label="Pré-frágil" n={prefragil} cor="var(--color-border-warning)" />
          <StatRow label="Frágil" n={fragil} cor="var(--color-border-danger)" />
          {semDadosFrail > 0 && <StatRow label="Sem dados" n={semDadosFrail} cor="var(--color-border-tertiary)" />}
        </SectionCard>

        {/* Complexidade */}
        <SectionCard title="Complexidade clínica" icon="ti-adjustments">
          <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginBottom: "8px" }}>
            Complexo = ≥5 comorbidades ou ≥10 meds ou frágil
          </div>
          <StatRow label="Simples" n={simples} cor="var(--color-border-success)" />
          <StatRow label="Moderado" n={moderados} cor="var(--color-border-warning)" />
          <StatRow label="Complexo" n={complexos} cor="var(--color-border-danger)" />
        </SectionCard>

        {/* Faixa etária */}
        <SectionCard title="Faixa etária" icon="ti-calendar">
          {Object.entries(fx).filter(([k, v]) => k !== "NI" || v > 0).map(([label, n]) => (
            <StatRow key={label} label={label === "NI" ? "Não informado" : `${label} anos`} n={n} cor="var(--color-border-info)" />
          ))}
          <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginTop: "6px", display: "flex", gap: "12px" }}>
            <span>♀ {nF} ({pct(nF)}%)</span>
            <span>♂ {nM} ({pct(nM)}%)</span>
          </div>
        </SectionCard>

        {/* IMC */}
        <SectionCard title="Estado nutricional (IMC idoso)" icon="ti-scale">
          <StatRow label="Baixo peso (≤22)" n={imcBaixo} cor="var(--color-border-danger)" />
          <StatRow label="Eutrofia (>22 e <27)" n={imcNormal} cor="var(--color-border-success)" />
          <StatRow label="Sobrepeso (≥27)" n={imcSobrepeso} cor="var(--color-border-warning)" />
          {semIMC > 0 && <StatRow label="Sem dados" n={semIMC} cor="var(--color-border-tertiary)" />}
        </SectionCard>
      </div>

      {/* Top comorbidades */}
      <SectionCard title="Prevalência de comorbidades" icon="ti-chart-bar">
        {topComorbidades.length === 0 && <p style={{ fontSize: "13px", color: "var(--color-text-secondary)" }}>Nenhuma comorbidade registrada.</p>}
        {topComorbidades.map(([nome, n]) => (
          <div key={nome} style={{ marginBottom: "8px" }}>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: "13px", marginBottom: "2px" }}>
              <span>{nome}</span>
              <span style={{ fontWeight: 600 }}>{n}/{total} ({pct(n)}%)</span>
            </div>
            <Bar valor={n} max={total} cor={pct(n) >= 60 ? "var(--color-border-danger)" : pct(n) >= 30 ? "var(--color-border-warning)" : "var(--color-border-info)"} />
          </div>
        ))}
      </SectionCard>

      {/* Retorno vencido */}
      {retornoVencido.length > 0 && (
        <SectionCard title="⚠ Retornos vencidos" icon="ti-calendar-off">
          <div style={{ display: "grid", gap: "6px" }}>
            {retornoVencido.map(d => (
              <div key={d.id} style={{ fontSize: "13px", display: "flex", justifyContent: "space-between", padding: "6px 10px", background: "var(--color-background-warning)", borderRadius: "6px" }}>
                <span>{d.nome || "Paciente sem nome"}</span>
              </div>
            ))}
          </div>
        </SectionCard>
      )}

      {/* Medicamentos - distribuição */}
      <SectionCard title="Distribuição de medicamentos" icon="ti-pill" defaultOpen={false}>
        {[
          ["Sem medicamentos", dados.filter(d => d.meds === 0).length, "var(--color-border-tertiary)"],
          ["1–4 medicamentos", dados.filter(d => d.meds >= 1 && d.meds <= 4).length, "var(--color-border-success)"],
          ["5–9 (polifarmácia)", dados.filter(d => d.meds >= 5 && d.meds <= 9).length, "var(--color-border-warning)"],
          ["≥10 (polimedicação)", polimedicacao, "var(--color-border-danger)"],
        ].map(([label, n, cor]) => (
          <div key={label} style={{ marginBottom: "8px" }}>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: "13px", marginBottom: "2px" }}>
              <span>{label}</span><span style={{ fontWeight: 600 }}>{n} ({pct(n)}%)</span>
            </div>
            <Bar valor={n} max={total} cor={cor} />
          </div>
        ))}
      </SectionCard>

      {/* Médias clínicas por subgrupo */}
      <SectionCard title="Médias clínicas por subgrupo" icon="ti-chart-line" defaultOpen={true}>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: "12px" }}>
          {[
            {
              label: "HbA1c média — DM2",
              valor: mediaHbA1c ? `${mediaHbA1c}%` : "—",
              sub: `${hba1cs.length}/${dm2.length} com dados`,
              cor: mediaHbA1c && parseFloat(mediaHbA1c) > 8 ? "danger" : mediaHbA1c && parseFloat(mediaHbA1c) > 7.5 ? "warning" : "success",
              meta: "Meta: < 7,5% (robusto) · < 8% (frágil)",
            },
            {
              label: "PA sistólica média — HAS",
              valor: mediaPA && mediaPAD ? `${mediaPA}/${mediaPAD} mmHg` : "—",
              sub: `${pasValores.length}/${has.length} com dados`,
              cor: mediaPA && mediaPA >= 140 ? "warning" : "success",
              meta: "Meta: < 130–140 mmHg",
            },
            {
              label: "TFG média — DRC",
              valor: mediaTFG ? `${mediaTFG} mL/min` : "—",
              sub: `${tfgs.length}/${drc.length} com dados`,
              cor: mediaTFG && mediaTFG < 30 ? "danger" : mediaTFG && mediaTFG < 60 ? "warning" : "success",
              meta: "Estadio: G3 < 60 · G4 < 30",
            },
          ].map(({ label, valor, sub, cor, meta }) => (
            <div key={label} style={{ border: "0.5px solid var(--color-border-tertiary)", borderRadius: "10px", padding: "14px", background: "var(--color-background-primary)" }}>
              <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "4px" }}>{label}</div>
              <div style={{ fontSize: "22px", fontWeight: 700, color: `var(--color-text-${cor})` }}>{valor}</div>
              <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginTop: "4px" }}>{sub}</div>
              <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)" }}>{meta}</div>
            </div>
          ))}
        </div>
      </SectionCard>

      {/* Sarcopenia detalhada */}
      <SectionCard title="Sarcopenia provável" icon="ti-run" defaultOpen={false}>
        <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "8px" }}>
          Critérios: força de preensão {'<'} 27 kgf (H) / {'<'} 16 kgf (M) ou circunferência de panturrilha {'<'} 31 cm
        </div>
        <StatRow label="Sarcopenia provável (qualquer critério)" n={comSarcopenia} cor="var(--color-border-warning)" />
        <StatRow label="↳ Por força de preensão reduzida" n={comSarcopeniaForca} cor="var(--color-border-warning)" />
        <StatRow label="↳ Por panturrilha < 31 cm" n={comSarcopeniaCirc} cor="var(--color-border-info)" />
        {semDadosSarcopenia > 0 && (
          <div style={{ fontSize: "12px", color: "var(--color-text-tertiary)", marginTop: "6px" }}>
            {semDadosSarcopenia} paciente(s) sem dados de força ou panturrilha registrados
          </div>
        )}
      </SectionCard>

      {/* Crescimento mensal */}
      <SectionCard title="Novos pacientes por mês (últimos 12 meses)" icon="ti-chart-bar" defaultOpen={false}>
        {mesesCounts.every(c => c === 0) ? (
          <div style={{ fontSize: "13px", color: "var(--color-text-secondary)" }}>Sem dados de cadastro disponíveis.</div>
        ) : (
          <div style={{ display: "flex", alignItems: "flex-end", gap: "6px", height: "80px", paddingTop: "8px" }}>
            {mesesLabels.map((label, i) => {
              const maxCount = Math.max(...mesesCounts, 1);
              const h = mesesCounts[i] > 0 ? Math.max(8, Math.round((mesesCounts[i] / maxCount) * 70)) : 0;
              return (
                <div key={label} style={{ flex: 1, display: "flex", flexDirection: "column", alignItems: "center", gap: "4px" }}>
                  {mesesCounts[i] > 0 && <div style={{ fontSize: "10px", fontWeight: 600 }}>{mesesCounts[i]}</div>}
                  <div style={{ width: "100%", height: `${h}px`, background: mesesCounts[i] > 0 ? "var(--color-border-info)" : "var(--color-background-secondary)", borderRadius: "3px 3px 0 0" }} />
                  <div style={{ fontSize: "9px", color: "var(--color-text-tertiary)", textAlign: "center", lineHeight: 1.2 }}>{label}</div>
                </div>
              );
            })}
          </div>
        )}
        <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginTop: "8px" }}>
          Total no período: {mesesCounts.reduce((a, b) => a + b, 0)} novos pacientes
        </div>
      </SectionCard>

      <div style={{ display: "flex", gap: "10px", marginTop: "8px", flexWrap: "wrap" }}>
        <button onClick={exportarExcel} style={{ display: "flex", alignItems: "center", gap: "6px", fontSize: "13px" }}>
          <i className="ti ti-file-spreadsheet" aria-hidden="true"></i>Exportar lista (CSV/Excel)
        </button>
        <button onClick={backupJSON} style={{ display: "flex", alignItems: "center", gap: "6px", fontSize: "13px" }}>
          <i className="ti ti-database-export" aria-hidden="true"></i>Backup completo (JSON)
        </button>
        <button onClick={() => setShowRelatorioPDF(true)} style={{ display: "flex", alignItems: "center", gap: "6px", fontSize: "13px" }}>
          <i className="ti ti-file-report" aria-hidden="true"></i>Exportar relatório (PDF)
        </button>
      </div>
      {showRelatorioPDF && (
        <RelatorioDashboardPrint
          stats={{
            total, mediaMeds, mediaComorbidades, polifarmacia, fragil, complexos,
            retornoVencido: retornoVencido.length, comSarcopenia, robusto, prefragil, fx, nF, nM,
            topComorbidades, mediaHbA1c, mediaPA, mediaPAD, mediaTFG, pct,
          }}
          onClose={() => setShowRelatorioPDF(false)}
        />
      )}
    </div>
  );
}
// ============================================================
function GraficoEvolucao({ patient }) {
  const consultas = [...(patient.consultas || [])]
    .filter(c => !c.deletedAt)
    .sort((a, b) => new Date(a.data) - new Date(b.data));

  const dadosPeso = consultas
    .map(c => ({ data: c.data, valor: parseFloat((c.aga || {}).peso || (c.exameFisico || {}).peso) }))
    .filter(d => !isNaN(d.valor) && d.valor > 0);

  // Dados de IMC (requer peso e altura)
  const dadosIMC = consultas
    .map(c => {
      const peso = parseFloat((c.aga || {}).peso || (c.exameFisico || {}).peso);
      const altura = parseFloat((c.aga || {}).altura);
      if (!peso || !altura || isNaN(peso) || isNaN(altura)) return null;
      return { data: c.data, valor: parseFloat((peso / (altura * altura)).toFixed(1)) };
    })
    .filter(Boolean);

  const dadosPA = consultas
    .map(c => {
      const pa = ((c.exameFisico || {}).paSentado || "");
      const m = pa.match(/(\d+)\s*[xX\/]\s*(\d+)/);
      return m ? { data: c.data, sis: parseInt(m[1]), dia: parseInt(m[2]) } : null;
    })
    .filter(Boolean);

  // Dados cognitivos
  const dadosMEEM = consultas
    .map(c => ({ data: c.data, valor: parseInt((c.aga || {}).meem) }))
    .filter(d => !isNaN(d.valor) && d.valor > 0);

  const dadosMoCA = consultas
    .map(c => ({ data: c.data, valor: parseInt((c.aga || {}).moca) }))
    .filter(d => !isNaN(d.valor) && d.valor > 0);

  if (dadosPeso.length < 2 && dadosPA.length < 2 && dadosMEEM.length < 2 && dadosMoCA.length < 2) return null;

  const SVGLine = ({ dados, cor, minVal, maxVal, width = 400, height = 100 }) => {
    if (dados.length < 2) return null;
    const pad = 8;
    const w = width - pad * 2;
    const h = height - pad * 2;
    const range = maxVal - minVal || 1;
    const pts = dados.map((d, i) => {
      const px = pad + (i / (dados.length - 1)) * w;
      const py = pad + h - ((d - minVal) / range) * h;
      return `${px},${py}`;
    });
    return (
      <svg width={width} height={height} style={{ width: "100%", height: "auto" }}>
        <polyline points={pts.join(" ")} fill="none" stroke={cor} strokeWidth="2" />
        {dados.map((d, i) => {
          const px = pad + (i / (dados.length - 1)) * w;
          const py = pad + h - ((d - minVal) / range) * h;
          return <circle key={i} cx={px} cy={py} r="4" fill={cor} />;
        })}
      </svg>
    );
  };

  return (
    <div style={{ marginTop: "16px" }}>
      {dadosPeso.length >= 2 && (
        <SectionCard title="Evolução do peso (kg)" icon="ti-scale" defaultOpen={true}>
          <div style={{ display: "flex", justifyContent: "space-between", fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "4px" }}>
            <span>{fmtDate(dadosPeso[0].data)}</span>
            <span>{fmtDate(dadosPeso[dadosPeso.length-1].data)}</span>
          </div>
          <SVGLine
            dados={dadosPeso.map(d => d.valor)}
            cor="var(--color-border-info)"
            minVal={Math.min(...dadosPeso.map(d => d.valor)) - 2}
            maxVal={Math.max(...dadosPeso.map(d => d.valor)) + 2}
          />
          <div style={{ display: "flex", gap: "12px", flexWrap: "wrap", marginTop: "8px" }}>
            {dadosPeso.map((d, i) => (
              <span key={i} style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>
                {fmtDate(d.data)}: <strong>{d.valor} kg</strong>
              </span>
            ))}
          </div>
          {dadosPeso.length >= 2 && (() => {
            const diff = dadosPeso[dadosPeso.length-1].valor - dadosPeso[0].valor;
            const cor = diff < -3 ? "danger" : diff > 3 ? "warning" : "success";
            return <div style={{ fontSize: "13px", marginTop: "6px", color: `var(--color-text-${cor})` }}>
              {diff > 0 ? "+" : ""}{diff.toFixed(1)} kg desde a primeira consulta
            </div>;
          })()}
        </SectionCard>
      )}
      {dadosIMC.length >= 2 && (
        <SectionCard title="Evolução do IMC (kg/m²)" icon="ti-chart-line" defaultOpen={true}>
          <div style={{ display: "flex", justifyContent: "space-between", fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "4px" }}>
            <span>{fmtDate(dadosIMC[0].data)}</span>
            <span>{fmtDate(dadosIMC[dadosIMC.length-1].data)}</span>
          </div>
          <SVGLine
            dados={dadosIMC.map(d => d.valor)}
            cor="var(--color-border-warning)"
            minVal={Math.max(0, Math.min(...dadosIMC.map(d => d.valor)) - 2)}
            maxVal={Math.max(...dadosIMC.map(d => d.valor)) + 2}
          />
          {/* Linhas de referência para idoso */}
          <div style={{ display: "flex", gap: "12px", flexWrap: "wrap", marginTop: "8px" }}>
            {dadosIMC.map((d, i) => {
              const classif = d.valor <= 22 ? "Baixo peso" : d.valor < 27 ? "Eutrofia" : "Sobrepeso";
              const cor = d.valor <= 22 ? "danger" : d.valor < 27 ? "success" : "warning";
              return (
                <span key={i} style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>
                  {fmtDate(d.data)}: <strong style={{ color: `var(--color-text-${cor})` }}>{d.valor} ({classif})</strong>
                </span>
              );
            })}
          </div>
          <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginTop: "4px" }}>
            Referência para idosos: ≤ 22 baixo peso · 22–27 eutrofia · ≥ 27 sobrepeso
          </div>
        </SectionCard>
      )}
      {dadosPA.length >= 2 && (
        <SectionCard title="Evolução da PA (mmHg)" icon="ti-heartbeat" defaultOpen={true}>
          <div style={{ display: "flex", justifyContent: "space-between", fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "4px" }}>
            <span>{fmtDate(dadosPA[0].data)}</span>
            <span>{fmtDate(dadosPA[dadosPA.length-1].data)}</span>
          </div>
          <SVGLine
            dados={dadosPA.map(d => d.sis)}
            cor="var(--color-border-danger)"
            minVal={Math.min(...dadosPA.map(d => d.dia)) - 10}
            maxVal={Math.max(...dadosPA.map(d => d.sis)) + 10}
          />
          <SVGLine
            dados={dadosPA.map(d => d.dia)}
            cor="var(--color-border-warning)"
            minVal={Math.min(...dadosPA.map(d => d.dia)) - 10}
            maxVal={Math.max(...dadosPA.map(d => d.sis)) + 10}
          />
          <div style={{ display: "flex", gap: "6px", fontSize: "11px", marginTop: "4px" }}>
            <span style={{ color: "var(--color-text-danger)" }}>— Sistólica</span>
            <span style={{ color: "var(--color-text-warning)" }}>— Diastólica</span>
          </div>
          <div style={{ display: "flex", gap: "12px", flexWrap: "wrap", marginTop: "8px" }}>
            {dadosPA.map((d, i) => (
              <span key={i} style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>
                {fmtDate(d.data)}: <strong>{d.sis}/{d.dia}</strong>
              </span>
            ))}
          </div>
        </SectionCard>
      )}
      {(dadosMEEM.length >= 2 || dadosMoCA.length >= 2) && (
        <SectionCard title="Progressão cognitiva" icon="ti-brain" defaultOpen={true}>
          {dadosMEEM.length >= 2 && (
            <>
              <div style={{ fontSize: "13px", fontWeight: 600, marginBottom: "4px" }}>MEEM (pontuação)</div>
              <SVGLine dados={dadosMEEM.map(d => d.valor)} cor="var(--color-border-info)" minVal={Math.min(...dadosMEEM.map(d => d.valor)) - 2} maxVal={30} />
              <div style={{ display: "flex", gap: "12px", flexWrap: "wrap", marginTop: "4px" }}>
                {dadosMEEM.map((d, i) => (
                  <span key={i} style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>
                    {fmtDate(d.data)}: <strong>{d.valor}/30</strong>
                  </span>
                ))}
              </div>
              {dadosMEEM.length >= 2 && (() => {
                const diff = dadosMEEM[dadosMEEM.length-1].valor - dadosMEEM[0].valor;
                return diff < -2 && <div style={{ fontSize: "13px", color: "var(--color-text-danger)", marginTop: "4px" }}>⚠ Declínio de {Math.abs(diff)} pontos no MEEM desde a primeira consulta</div>;
              })()}
            </>
          )}
          {dadosMoCA.length >= 2 && (
            <>
              <div style={{ fontSize: "13px", fontWeight: 600, margin: "10px 0 4px" }}>MoCA (pontuação)</div>
              <SVGLine dados={dadosMoCA.map(d => d.valor)} cor="var(--color-border-warning)" minVal={Math.min(...dadosMoCA.map(d => d.valor)) - 2} maxVal={30} />
              <div style={{ display: "flex", gap: "12px", flexWrap: "wrap", marginTop: "4px" }}>
                {dadosMoCA.map((d, i) => (
                  <span key={i} style={{ fontSize: "12px", color: "var(--color-text-secondary)" }}>
                    {fmtDate(d.data)}: <strong>{d.valor}/30</strong>
                  </span>
                ))}
              </div>
              {dadosMoCA.length >= 2 && (() => {
                const diff = dadosMoCA[dadosMoCA.length-1].valor - dadosMoCA[0].valor;
                return diff < -2 && <div style={{ fontSize: "13px", color: "var(--color-text-danger)", marginTop: "4px" }}>⚠ Declínio de {Math.abs(diff)} pontos no MoCA desde a primeira consulta</div>;
              })()}
            </>
          )}
        </SectionCard>
      )}
    </div>
  );
}

// ============================================================
// CARTA DE REFERÊNCIA COM IA
// ============================================================
// ============================================================
// SUGESTÕES DE CONDUTA — baseadas nos dados da consulta
// ============================================================
function SugestoesCondutaIA({ patient, consulta, onClose }) {
  const [expandidoPorque, setExpandidoPorque] = useState({});
  const i = patient.ident;
  const idade = calcIdade(i.dn);
  const ativos = PROBLEMAS.filter(p => consulta.problemas && consulta.problemas[p]);
  const customAtivos = (consulta.problemasCustom || []).filter(c => c.checked);
  const meds = garantirString(consulta.medicacoesTexto).split("\n").filter(l => l.trim());
  const aga = consulta.aga || {};
  const frailScore = Object.values(aga.frail || {}).filter(Boolean).length;
  const frailClass = frailScore === 0 ? "Robusto" : frailScore <= 2 ? "Pré-frágil" : "Frágil";
  const ef = consulta.exameFisico || {};
  const labs = consulta.labsTexto || "";
  const imc = parseFloat(calcIMC(aga.peso, aga.altura));
  const numMeds = meds.length;
  const aivd = Object.values(aga.aivd || {}).filter(Boolean).length;
  const abvd = Object.values(aga.abvd || {}).filter(Boolean).length;
  const forcaNum = parseFloat(aga.testeForca);
  const circNum = parseFloat(aga.circPanturrilha);
  const temHAS = ativos.includes("HAS");
  const temDM2 = ativos.includes("DM2");
  const temOsteoporose = ativos.includes("Osteoporose");
  const temDislipidemia = ativos.includes("Dislipidemia");
  const temDRC = ativos.includes("DRC");

  // PA
  const mPA = (ef.paSentado || "").match(/(\d+)\s*[xX\/]\s*(\d+)/);
  const PAS = mPA ? parseInt(mPA[1]) : null;
  const PAD = mPA ? parseInt(mPA[2]) : null;
  const metaPA = frailScore >= 3 ? 150 : idade >= 80 ? 140 : 130;
  const paAcimaMeta = PAS && PAS >= metaPA;

  // HbA1c
  const mHb = labs.match(/(?:hba1c|glicada|hemoglobina glicada)[^\d]*(\d+[,.]?\d*)\s*%?/i);
  const hba1c = mHb ? parseFloat(mHb[1].replace(',', '.')) : null;
  const metaHbA1c = frailScore >= 3 ? 8 : 7.5;
  const hba1cAcimaMeta = hba1c && hba1c > metaHbA1c;

  // Vit D
  const mVitD = labs.match(/(?:vit(?:amina)?\s*d)[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const vitD = mVitD ? parseInt(mVitD[1]) : null;

  // Constrói sugestões automaticamente
  const sugestoes = [];

  // Fragilidade
  if (frailScore >= 3) sugestoes.push({ cat: "⚠ Fragilidade", items: ["Priorizar abordagem multidisciplinar", "Evitar prescrições novas sem revisão cuidadosa", "Atenção redobrada a quedas, desnutrição e delirium"] });
  else if (frailScore >= 1) sugestoes.push({ cat: "⚠ Pré-fragilidade", items: ["Estimular atividade física resistida", "Garantir ingesta proteica ≥ 1,2g/kg/dia", "Monitorar evolução dos critérios FRAIL"] });

  // Funcionalidade
  if (aivd < 7) sugestoes.push({ cat: "Funcionalidade", items: [`AIVD comprometida (${aivd}/9) — avaliar necessidade de TO, fisioterapia ou suporte social`] });
  if (abvd < 5) sugestoes.push({ cat: "Funcionalidade", items: [`ABVD comprometida (${abvd}/6) — avaliar suporte de cuidador e adaptações domiciliares`] });

  // PA
  if (paAcimaMeta && temHAS) sugestoes.push({ cat: "Hipertensão", items: [`PA ${ef.paSentado} acima da meta (< ${metaPA}/90 para ${frailClass.toLowerCase()})`, "Revisar adesão e dose das medicações anti-hipertensivas", "Considerar rastreio de HAS secundária se refratária"] });

  // DM2
  if (temDM2 && hba1cAcimaMeta) sugestoes.push({ cat: "Diabetes", items: [`HbA1c ${hba1c}% acima da meta (< ${metaHbA1c}% para ${frailClass.toLowerCase()})`, frailScore >= 3 ? "Evitar hipoglicemiantes com risco de hipoglicemia (sulfonilureias)" : "Considerar ajuste de hipoglicemiante"] });
  if (temDM2 && !labs.toLowerCase().includes("hba1c") && !labs.toLowerCase().includes("glicada")) sugestoes.push({ cat: "Diabetes", items: ["HbA1c não registrada nos labs — solicitar"] });

  // Osteoporose
  if (temOsteoporose) sugestoes.push({ cat: "Osteoporose", items: ["Confirmar uso de bisfosfonato + vitamina D + cálcio", "Verificar risco de queda e adaptar ambiente domiciliar", "FRAX disponível na aba Prevenção"] });

  // Vit D
  if (vitD !== null && vitD < 30) sugestoes.push({ cat: "Vitamina D", items: [`Vitamina D ${vitD} ng/mL — deficiente`, "Suplementar colecalciferol 50.000 UI/semana por 8 semanas, depois manutenção 10.000 UI/semana"] });

  // Nutrição
  if (imc && imc <= 22) sugestoes.push({ cat: "Nutrição", items: [`IMC ${imc} — baixo peso para idoso`, "Encaminhar para nutrição", "Suplemento hiperproteico oral", "Investigar causas (disfagia, depressão, neoplasia)"] });
  const sarcopenia = (!isNaN(forcaNum) && (i.sexo === "M" ? forcaNum < 27 : forcaNum < 16)) || (!isNaN(circNum) && circNum < 31);
  if (sarcopenia) sugestoes.push({ cat: "Sarcopenia", items: ["Atividade física resistida ≥ 2x/semana", "Ingesta proteica ≥ 1,2g/kg/dia", "Encaminhar fisioterapia motora", "Considerar SPPB para estadiamento"] });

  // Polifarmácia
  if (numMeds >= 10) sugestoes.push({ cat: "Polimedicação", items: [`${numMeds} medicamentos — alto risco`, "Revisão sistemática da lista (critérios STOPP/START)", "Desprescrever conforme Beers 2023"] });
  else if (numMeds >= 5) sugestoes.push({ cat: "Polifarmácia", items: [`${numMeds} medicamentos — revisar indicações`, "Atenção a Beers 2023 e interações sinalizadas"] });

  // Quedas
  if ((aga.quedas === "sim")) sugestoes.push({ cat: "Quedas", items: ["Revisar medicações que aumentam risco de queda", "Encaminhar fisioterapia para treino de equilíbrio", "Avaliar necessidade de dispositivo de auxílio", "Orientar adaptações domiciliares (barras, tapetes)"] });

  // Vacinas
  const vac = consulta.vacinas || {};
  const vacsAusar = [];
  if (!vac.influenza?.dose) vacsAusar.push("Influenza");
  if (!vac.covid?.dose) vacsAusar.push("COVID-19");
  if (!vac.pneumo?.vpc20 && !vac.pneumo?.vpc13) vacsAusar.push("Pneumocócica");
  if (vacsAusar.length > 0) sugestoes.push({ cat: "Vacinação", items: [`Vacinas pendentes: ${vacsAusar.join(", ")}`, "Verificar calendário de vacinação do idoso"] });

  // Dislipidemia
  const mLDL = labs.match(/\b(?:ldl|ld)\b[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const ldl = mLDL ? parseInt(mLDL[1]) : null;
  if (temDislipidemia && ldl !== null && ldl > 70) sugestoes.push({ cat: "Dislipidemia", items: [`LDL ${ldl} mg/dL — verificar meta conforme risco cardiovascular`, "Confirmar uso de estatina e adesão"] });

  // Vitamina D
  const mVitD2 = labs.match(/(?:vit(?:amina)?\s*d|25-oh|calcidiol)[^\d]*(\d+)\b(?!\s*(?:dia|dias|m[êe]s|meses|ano|anos|semana|semanas|hora|horas|min|minutos)\b)/i);
  const vitD2 = mVitD2 ? parseInt(mVitD2[1]) : null;
  const jaTratandoVitD = /colecalciferol|vitamina d/i.test((consulta.plano || {}).ajuste || "");
  if (vitD2 !== null && vitD2 < 30 && !jaTratandoVitD) sugestoes.push({ cat: "Vitamina D", items: [
    `25-OH vitamina D ${vitD2} ng/mL — ${vitD2 < 20 ? "deficiência" : "insuficiência"}`,
    vitD2 < 20 ? "Repor: colecalciferol 50.000 UI/semana por 8 semanas" : "Repor: colecalciferol 10.000–14.000 UI/semana",
    "Manter manutenção: 10.000 UI/semana após correção",
    "Associar cálcio dietético ou suplementar se ingesta < 1000 mg/dia",
  ]});

  // Anemia
  const mHb2 = labs.match(/(?:hb|hemoglobina|hgb)(?:\s*(?:de|em|[:=])?\s*)(\d+[,.]\d+|\d+)(?!\s*a1c|\s*glicada)/i);
  const hb2 = mHb2 ? parseFloat(mHb2[1].replace(",",".")) : null;
  const sexoPac2 = patient?.ident?.sexo || "";
  const jaInvestigandoAnemia = /ferritina|reticuloc|investiga.{0,15}anemia|ferro s[ée]rico/i.test((consulta.plano || {}).solicito || "");
  if (hb2 && hb2 < (sexoPac2 === "F" ? 12 : 13) && !jaInvestigandoAnemia) sugestoes.push({ cat: "Anemia", items: [
    `Hb ${hb2} g/dL — anemia ${hb2 < 8 ? "grave" : hb2 < 10 ? "moderada" : "leve"}`,
    "Solicitar: ferritina, ferro sérico, TIBC, reticulócitos, B12, folato",
    hb2 < 10 ? "Investigar sangramento oculto (PSO, EDA, colonoscopia)" : "Monitorar evolução",
    "Tratar causa base — não transfundir sem critério (Hb < 7–8 g/dL em estável)",
  ]});

  // Hiponatremia
  const mNa2 = labs.match(/\b(?:na\+|na|s[oó]dio)(?:\s*(?:de|em|[:=])?\s*)(\d+)/i);
  const na2 = mNa2 ? parseInt(mNa2[1]) : null;
  const jaInvestigandoNa = /osmolalidade|s[oó]dio urin[aá]rio/i.test((consulta.plano || {}).solicito || "");
  if (na2 && na2 < 135 && !jaInvestigandoNa) sugestoes.push({ cat: "Hiponatremia", items: [
    `Sódio ${na2} mEq/L — ${na2 < 125 ? "grave" : na2 < 130 ? "moderada" : "leve"}`,
    "Investigar: osmolalidade sérica e urinária, sódio urinário, TSH, função adrenal",
    "Revisar diuréticos tiazídicos, ISRS, desmopressina",
    na2 < 125 ? "⚠ Urgência — corrigir lentamente (máx 8-10 mEq/L/24h)" : "Corrigir causa base, restringir água livre se hiponatremia hiposmolar",
  ]});

  // Osteoporose sem tratamento
  if (ativos.includes("Osteoporose") && !expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/alendronato|risedronato|ibandronato|zoledronato|denosumabe|teriparatida|romosozumabe/)) {
    sugestoes.push({ cat: "Osteoporose sem tratamento antirreabsortivo", items: [
      "Nenhum bisfosfonato ou outro antirreabsortivo identificado nas medicações",
      "Avaliar indicação de alendronato 70mg/semana (1ª linha) ou risedronato",
      "Associar cálcio 1000-1200 mg/dia + vitamina D 800-2000 UI/dia",
      "Verificar FRAX na aba Prevenção",
    ]});
  }

  // GAP TERAPÊUTICO — FA sem anticoagulante (verifica contraindicação antes de alertar)
  const temContraindicacaoAnticoagulacao = (() => {
    const textoCompleto = ((consulta.antecedentes || {}).cirurgias || "") + " " +
      ((consulta.antecedentes || {}).internamentos || "") + " " +
      (consulta.queixas || "") + " " +
      (consulta.problemasCustom || []).filter(c => c.checked).map(c => c.nome).join(" ");
    return temAlgumSemNegacao(textoCompleto, "sangramento ativo", "hemorragia ativa", "sangramento digestivo ativo",
      "hemorragia digestiva ativa", "AVC hemorrágico", "trombocitopenia grave", "varizes esofágicas sangrantes");
  })();
  if ((ativos.includes("FA") || ativos.includes("Flutter atrial")) && !expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/varfarina|warfarina|acenocumarol|rivaroxabana|apixabana|dabigatrana|edoxabana/)) {
    if (temContraindicacaoAnticoagulacao) {
      sugestoes.push({ cat: "FA sem anticoagulante — possível contraindicação identificada", items: [
        "Fibrilação/Flutter atrial sem anticoagulante, MAS foi identificado texto sugestivo de contraindicação (sangramento/hemorragia) nos antecedentes ou queixas",
        "Confirmar se a não-anticoagulação é decisão clínica deliberada — se sim, apenas documentar formalmente",
        "Se a contraindicação não for mais atual, reavaliar anticoagulação com HAS-BLED",
      ]});
    } else {
      sugestoes.push({ cat: "⚠ GAP TERAPÊUTICO: FA sem anticoagulante", items: [
        "Fibrilação/Flutter atrial registrado sem anticoagulante oral identificado",
        "Calcular CHA₂DS₂-VASc (disponível na aba Lista de Problemas) para confirmar indicação",
        "Se indicado e sem contraindicação: considerar apixabana, rivaroxabana ou varfarina",
        "Se não anticoagulado por decisão clínica (ex: sangramento prévio), documentar motivo explicitamente",
      ]});
    }
  }

  // GAP TERAPÊUTICO — DAC sem antiagregante/estatina
  if (ativos.includes("DAC") && !expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/\baas\b|ácido acetilsalicílico|aspirina|clopidogrel|ticagrelor|prasugrel/)) {
    sugestoes.push({ cat: "⚠ GAP TERAPÊUTICO: DAC sem antiagregante", items: [
      "Doença arterial coronariana registrada sem AAS ou outro antiagregante identificado",
      "Prevenção secundária padrão inclui antiagregante — reavaliar indicação",
    ]});
  }
  if (ativos.includes("DAC") && !expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/sinvastatina|atorvastatina|rosuvastatina|pravastatina|lovastatina|fluvastatina|pitavastatina/)) {
    sugestoes.push({ cat: "⚠ GAP TERAPÊUTICO: DAC sem estatina", items: [
      "Doença arterial coronariana sem estatina identificada — indicação de alta intensidade em prevenção secundária",
      "Meta de LDL < 55 mg/dL (muito alto risco) — ver aba Exames",
    ]});
  }

  // GAP TERAPÊUTICO — IC com FE reduzida sem terapia quádrupla
  if ((ativos.includes("Insuficiência cardíaca") || ativos.includes("IC"))) {
    const temIECABRA = expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/captopril|enalapril|lisinopril|ramipril|losartana|valsartana|sacubitril/);
    const temBetabloq = expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/metoprolol|carvedilol|bisoprolol|nebivolol/);
    const temISGLT2 = expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/dapagliflozina|empagliflozina/);
    const temAntiMineralo = expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/espironolactona|eplerenona/);
    const faltando = [];
    if (!temIECABRA) faltando.push("IECA/BRA ou sacubitril-valsartana");
    if (!temBetabloq) faltando.push("betabloqueador");
    if (!temISGLT2) faltando.push("iSGLT2 (dapa/empagliflozina)");
    if (!temAntiMineralo) faltando.push("antagonista mineralocorticoide");
    if (faltando.length >= 2) {
      sugestoes.push({ cat: "⚠ GAP TERAPÊUTICO: IC sem terapia quádrupla completa", items: [
        `Faltando na terapia: ${faltando.join(", ")}`,
        "Terapia quádrupla (IECA/BRA/sacubitril + betabloqueador + iSGLT2 + antagonista mineralocorticoide) reduz mortalidade em IC com FE reduzida",
        "Se FE preservada, adaptar conforme perfil (ver H2FPEF na aba Exame Físico)",
      ]});
    }
  }

  // GAP TERAPÊUTICO — DM2 sem estatina em prevenção primária (se >40 anos)
  if (ativos.includes("DM2") && idade >= 40 && !expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/sinvastatina|atorvastatina|rosuvastatina|pravastatina|lovastatina/)) {
    sugestoes.push({ cat: "GAP TERAPÊUTICO: DM2 sem estatina", items: [
      "DM2 em paciente ≥ 40 anos sem estatina identificada",
      "Diretrizes recomendam estatina em DM2 para prevenção cardiovascular, salvo contraindicação ou expectativa de vida muito reduzida",
    ]});
  }

  // GAP TERAPÊUTICO — Asma/DPOC sem broncodilatador
  if ((ativos.includes("DPOC") || ativos.includes("Asma")) && !expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/salbutamol|formoterol|salmeterol|tiotrópio|budesonida|beclometasona|fluticasona|indacaterol|glicopirrônio/)) {
    sugestoes.push({ cat: "GAP TERAPÊUTICO: DPOC/Asma sem broncodilatador/corticoide inalatório", items: [
      "Doença pulmonar obstrutiva registrada sem broncodilatador ou corticoide inalatório identificado",
      "Revisar necessidade de terapia inalatória de manutenção",
    ]});
  }

  // GAP TERAPÊUTICO — Depressão sem tratamento
  if (ativos.includes("Transtorno depressivo") && !expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/fluoxetina|sertralina|escitalopram|citalopram|paroxetina|venlafaxina|duloxetina|mirtazapina|bupropiona|trazodona/)) {
    sugestoes.push({ cat: "GAP TERAPÊUTICO: Depressão sem antidepressivo", items: [
      "Transtorno depressivo registrado sem antidepressivo identificado nas medicações",
      "Avaliar se em tratamento não farmacológico exclusivo (psicoterapia) ou se há gap a corrigir",
    ]});
  }

  // GAP TERAPÊUTICO — Hipotireoidismo sem levotiroxina
  if (ativos.includes("Hipotireoidismo") && !expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/levotiroxina|puran|synthroid/)) {
    sugestoes.push({ cat: "GAP TERAPÊUTICO: Hipotireoidismo sem reposição", items: [
      "Hipotireoidismo registrado sem levotiroxina identificada nas medicações — verificar se é um erro de registro ou gap real",
    ]});
  }

  // Hipertireoidismo não tratado
  const mTSH2 = labs.match(/(?:tsh)(?:\s*(?:de|em|[:=])?\s*)(\d+[,.]\d+|\d+)/i);
  const tsh2 = mTSH2 ? parseFloat(mTSH2[1].replace(",",".")) : null;
  if (tsh2 !== null && tsh2 < 0.1 && !expandirNomesComerciais(garantirString(consulta.medicacoesTexto)).toLowerCase().match(/metimazol|propiltiouracil|tireoidectomia/)) {
    sugestoes.push({ cat: "Hipertireoidismo — avaliar tratamento", items: [
      `TSH ${tsh2} — suprimido`,
      "Dosar T3 e T4 livre para confirmar hipertireoidismo",
      "Encaminhar endocrinologia",
      "Avaliar beta-bloqueador para controle dos sintomas enquanto aguarda tratamento",
    ]});
  }

  // ============================================================
  // PRIORIZAÇÃO POR GRAVIDADE — ordena sugestões da mais crítica à menos urgente
  // ============================================================
  function classificarGravidade(cat) {
    const catLower = cat.toLowerCase();
    // Nível 1 — Crítico/urgente
    if (/gap terapêutico|⚠|grave|hiponatremia|hipercalemia|delirium|urgência|urgencia|contraindicad/i.test(cat)) return 1;
    // Nível 2 — Importante, requer ação na consulta
    if (/hipertireoidismo|hipotireoidismo|anemia|desnutrição|desnutricao|sarcopenia|fragilidade/i.test(cat)) return 2;
    // Nível 3 — Recomendação de rotina/manutenção
    return 3;
  }

  sugestoes.sort((a, b) => classificarGravidade(a.cat) - classificarGravidade(b.cat));

  return (
    <div style={{ position: "fixed", inset: 0, zIndex: 60, background: "rgba(0,0,0,0.5)", display: "flex", alignItems: "flex-start", justifyContent: "center", padding: "24px 12px", overflowY: "auto" }}>
      <div style={{ background: "var(--color-background-primary)", borderRadius: "12px", width: "100%", maxWidth: "680px", padding: "24px" }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "16px" }}>
          <div style={{ fontWeight: 600, fontSize: "15px", display: "flex", alignItems: "center", gap: "8px" }}>
            <i className="ti ti-checklist" style={{ color: "var(--color-text-info)" }} aria-hidden="true"></i>
            Sugestões de conduta
          </div>
          <button onClick={onClose}><i className="ti ti-x" aria-hidden="true"></i></button>
        </div>

        <div style={{ fontSize: "12px", color: "var(--color-text-secondary)", marginBottom: "12px", padding: "8px 12px", background: "var(--color-background-secondary)", borderRadius: "6px" }}>
          Gerado automaticamente com base nos dados desta consulta. Revise criticamente — a decisão clínica final é sempre do médico.
        </div>

        {sugestoes.length === 0 && (
          <div style={{ textAlign: "center", padding: "2rem", color: "var(--color-text-secondary)" }}>
            <i className="ti ti-circle-check" style={{ fontSize: "32px", display: "block", marginBottom: "8px", color: "var(--color-text-success)" }} aria-hidden="true"></i>
            Nenhuma sugestão específica identificada com os dados preenchidos nesta consulta.
          </div>
        )}

        <div style={{ maxHeight: "65vh", overflowY: "auto" }}>
          {sugestoes.map((s, i) => (
            <div key={i} style={{ marginBottom: "12px", border: "0.5px solid var(--color-border-tertiary)", borderRadius: "8px", overflow: "hidden" }}>
              <div style={{ background: "var(--color-background-info)", padding: "8px 12px", fontWeight: 600, fontSize: "13px", color: "var(--color-text-info)", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <span>{s.cat}</span>
                <button
                  onClick={() => setExpandidoPorque(prev => ({ ...prev, [i]: !prev[i] }))}
                  style={{ fontSize: "10px", padding: "2px 8px", background: "transparent", border: "0.5px solid var(--color-border-info)", color: "var(--color-text-info)" }}
                >
                  {expandidoPorque[i] ? "Ocultar dados" : "Por quê?"}
                </button>
              </div>
              {expandidoPorque[i] && (
                <div style={{ padding: "8px 12px", background: "var(--color-background-secondary)", fontSize: "11px", color: "var(--color-text-tertiary)", borderBottom: "0.5px solid var(--color-border-tertiary)" }}>
                  <strong>Dados usados nesta análise:</strong> idade {idade ?? "não informada"}, {frailClass.toLowerCase()} (FRAIL {frailScore}/5), diagnósticos ativos: {[...ativos, ...customAtivos.map(c => c.nome)].join(", ") || "nenhum"}, medicações em uso: {numMeds}. Cada item acima traz o valor específico (exame/queixa) que motivou a sugestão.
                </div>
              )}
              <div style={{ padding: "10px 12px" }}>
                {s.items.map((item, j) => (
                  <div key={j} style={{ fontSize: "13px", padding: "3px 0", display: "flex", gap: "8px" }}>
                    <span style={{ color: "var(--color-text-info)", flexShrink: 0 }}>→</span>
                    <span>{item}</span>
                  </div>
                ))}
              </div>
            </div>
          ))}
        </div>

        <div style={{ display: "flex", gap: "8px", marginTop: "14px", justifyContent: "flex-end" }}>
          <button onClick={onClose} style={{ fontSize: "13px" }}>Fechar</button>
        </div>
      </div>
    </div>
  );
}


// ============================================================
// LISTA DE MEDICAÇÕES SIMPLIFICADA — para baixa escolaridade
// ============================================================
function ListaMedicacoesSimplificada({ patient, consulta, onClose }) {
  // Prioriza a lista final da última receita gerada; senão usa o texto de medicações da consulta
  const medsRaw = Array.isArray(consulta.ultimaReceitaMeds) && consulta.ultimaReceitaMeds.length > 0
    ? consulta.ultimaReceitaMeds.map(l => l.trim()).filter(Boolean)
    : (consulta.medicacoesTexto || "").split("\n").map(l => l.trim()).filter(Boolean);

  // Junta linhas de continuação (ex: "TOMAR 01 COMPRIMIDO À NOITE...") com a linha anterior
  // (que contém o nome do remédio), pois formatos de receita costumam quebrar em 2 linhas.
  function mesclarContinuacao(linhas) {
    const resultado = [];
    linhas.forEach(linha => {
      const ehContinuacao = /^(tomar|aplicar|usar|ingerir|instilar|pingar|gotejar|utilizar|administrar)\b/i.test(linha);
      if (ehContinuacao && resultado.length > 0) {
        resultado[resultado.length - 1] += " " + linha;
      } else {
        resultado.push(linha);
      }
    });
    return resultado;
  }
  const meds = mesclarContinuacao(medsRaw);
  const i = patient.ident;

  // Detecta horário de cada medicação a partir do padrão comum "1-0-0", "0-0-1", "1-1-1" etc,
  // ou palavras-chave como "manhã", "noite", "almoço", "jantar"
  function detectarHorarios(linha) {
    const lower = linha.toLowerCase();
    const horarios = { manha: false, tarde: false, noite: false };

    // Padrão numérico X-X-X (manhã-tarde-noite) — só considera se parecer posologia (números pequenos 0-9)
    const m = linha.match(/\b(\d)\s*[-x]\s*(\d)\s*[-x]\s*(\d)\b/);
    if (m) {
      horarios.manha = parseInt(m[1]) > 0;
      horarios.tarde = parseInt(m[2]) > 0;
      horarios.noite = parseInt(m[3]) > 0;
      return horarios;
    }

    // Palavras-chave (procura em toda a linha, incluindo texto de continuação já mesclado)
    if (/manh[ãa]|café|acord/i.test(lower)) horarios.manha = true;
    if (/almo[çc]o|tarde|meio.?dia/i.test(lower)) horarios.tarde = true;
    if (/noite|jantar|dormir|deitar/i.test(lower)) horarios.noite = true;

    // Se nada detectado, assume manhã como padrão
    if (!horarios.manha && !horarios.tarde && !horarios.noite) horarios.manha = true;

    return horarios;
  }

  // Extrai nome simplificado (remove dose, preenchimento de traços e instruções técnicas)
  function nomeSimplificado(linha) {
    let nome = linha;
    // Remove run de 3+ traços usados como preenchimento em receitas impressas (ex: "-----CONTÍNUO")
    nome = nome.split(/-{2,}/)[0];
    // Remove a partir de padrão de posologia "1-0-1" ou "1 x 0 x 1"
    nome = nome.split(/\s+\d\s*[-x]\s*\d\s*[-x]\s*\d/i)[0];
    // Remove a partir de instruções mescladas (tomar, aplicar, usar, etc.)
    nome = nome.split(/\b(tomar|aplicar|usar|ingerir|instilar|pingar|gotejar|utilizar|administrar)\b/i)[0];
    // Remove traço isolado com espaços residual no final (ex: "Bisacodil 5mg - ")
    nome = nome.replace(/\s*-\s*$/, "");
    return nome.trim() || linha.trim();
  }

  return (
    <PrintShell title="Lista de Remédios" onClose={onClose} fileName={`Lista_Remedios_${i.nome || "paciente"}`} patient={patient} consulta={consulta}>
      <div id="print-content">
        <div style={{ textAlign: "center", marginBottom: "20px" }}>
          <div style={{ fontWeight: 700, fontSize: "20px" }}>💊 Meus Remédios</div>
          <div style={{ fontSize: "16px", marginTop: "6px" }}>{i.nome || "Paciente"}</div>
          <div style={{ fontSize: "13px", color: "#666" }}>{new Date().toLocaleDateString("pt-BR")}</div>
          {Array.isArray(consulta.ultimaReceitaMeds) && consulta.ultimaReceitaMeds.length > 0 && (
            <div style={{ fontSize: "11px", color: "var(--color-text-tertiary)", marginTop: "6px" }}>
              ℹ️ Baseado na última receita gerada nesta consulta
            </div>
          )}
        </div>

        {/* Cabeçalho da tabela com ícones */}
        <div style={{ display: "grid", gridTemplateColumns: "2fr 60px 60px 60px", gap: "8px", marginBottom: "8px", padding: "8px 0", borderBottom: "2px solid #333" }}>
          <div style={{ fontWeight: 700, fontSize: "15px" }}>Remédio</div>
          <div style={{ textAlign: "center", fontSize: "24px" }}>☀️</div>
          <div style={{ textAlign: "center", fontSize: "24px" }}>🌤️</div>
          <div style={{ textAlign: "center", fontSize: "24px" }}>🌙</div>
        </div>
        <div style={{ display: "grid", gridTemplateColumns: "2fr 60px 60px 60px", gap: "8px", marginBottom: "16px", paddingBottom: "8px", borderBottom: "1px solid #ccc" }}>
          <div></div>
          <div style={{ textAlign: "center", fontSize: "11px", color: "#666" }}>Manhã</div>
          <div style={{ textAlign: "center", fontSize: "11px", color: "#666" }}>Tarde</div>
          <div style={{ textAlign: "center", fontSize: "11px", color: "#666" }}>Noite</div>
        </div>

        {/* Linhas de medicações */}
        {meds.length === 0 && (
          <div style={{ textAlign: "center", color: "#999", padding: "20px" }}>Nenhum remédio cadastrado nesta consulta.</div>
        )}
        {meds.map((linha, idx) => {
          const horarios = detectarHorarios(linha);
          const nome = nomeSimplificado(linha);
          return (
            <div key={idx} style={{ display: "grid", gridTemplateColumns: "2fr 60px 60px 60px", gap: "8px", alignItems: "center", padding: "12px 0", borderBottom: "1px solid #eee" }}>
              <div style={{ fontSize: "16px", fontWeight: 600 }}>{nome}</div>
              <div style={{ textAlign: "center", fontSize: "28px" }}>{horarios.manha ? "💊" : ""}</div>
              <div style={{ textAlign: "center", fontSize: "28px" }}>{horarios.tarde ? "💊" : ""}</div>
              <div style={{ textAlign: "center", fontSize: "28px" }}>{horarios.noite ? "💊" : ""}</div>
            </div>
          );
        })}

        {/* Legenda */}
        <div style={{ marginTop: "24px", padding: "12px", background: "#f0f7ff", borderRadius: "8px", fontSize: "13px" }}>
          <div style={{ fontWeight: 700, marginBottom: "6px" }}>Como usar esta lista:</div>
          <div>☀️ = Tomar de manhã</div>
          <div>🌤️ = Tomar à tarde / no almoço</div>
          <div>🌙 = Tomar à noite / antes de dormir</div>
          <div style={{ marginTop: "6px" }}>💊 = Marca em quais horários tomar cada remédio</div>
        </div>

        <div style={{ marginTop: "20px", padding: "12px", background: "#fff3cd", borderRadius: "8px", fontSize: "13px", border: "1px solid #ffc107" }}>
          <div style={{ fontWeight: 700 }}>⚠️ Importante</div>
          <div>Tome os remédios todos os dias, mesmo se sentir bem.</div>
          <div>Não pare de tomar sem falar com o médico.</div>
          <div>Se esquecer um horário, não tome dose dobrada no próximo.</div>
        </div>

        <div style={{ marginTop: "20px", fontSize: "12px", color: "#888", textAlign: "center" }}>
          Ambulatório de Geriatria — HSE-PE / CEMPRE
        </div>
      </div>
    </PrintShell>
  );
}

function PrintDocRenderer({ doc, patient, consulta, onClose, ambulatorio, nomeAmbulatorioSelecionado }) {
  if (doc.type === "consultaCompleta") return <ConsultaCompletaPrint patient={patient} consulta={consulta} onClose={onClose} ambulatorio={ambulatorio} nomeAmbulatorioSelecionado={nomeAmbulatorioSelecionado} />;
  if (doc.type === "receitaRapida") return <ReceitaRapidaPrint patient={patient} meds={doc.meds} onClose={onClose} />;
  if (doc.type === "examesRapido") return <ExamesRapidoPrint patient={patient} labs={doc.labs} especiais={doc.especiais} onClose={onClose} />;
  if (doc.type === "sugestoesIA") return <SugestoesCondutaIA patient={patient} consulta={consulta} onClose={onClose} />;
  if (doc.type === "listaMedicacoesSimplificada") return <ListaMedicacoesSimplificada patient={patient} consulta={consulta} onClose={onClose} />;
  return null;
}

function ReceitaPrint({ patient, consulta, receitaId, onClose }) {
  const receitas = (consulta.docs && Array.isArray(consulta.docs.receitas)) ? consulta.docs.receitas : [];
  const receita = receitas.find(r => r.id === receitaId) || {};
  const sel = receita.selecionados || {};
  const edits = receita.itensEditados || {};
  const extras = receita.extras || "";
  const titulos = receita.titulosEditados || {};

  const blocosComItens = RECEITA_BLOCOS.map(bloco => ({
    ...bloco,
    tituloExibido: titulos[bloco.categoria] !== undefined ? titulos[bloco.categoria] : bloco.categoria,
    itensSelecionados: bloco.itens
      .filter(item => sel[bloco.categoria + "::" + item.nome])
      .map(item => {
        const edit = edits[bloco.categoria + "::" + item.nome] || {};
        return {
          nome: edit.nome !== undefined ? edit.nome : item.nome,
          qtd: edit.qtd !== undefined ? edit.qtd : item.qtd,
          posologia: edit.posologia !== undefined ? edit.posologia : item.posologia,
          via: item.via,
        };
      })
      .filter(item => item.nome.trim())
  })).filter(b => b.itensSelecionados.length > 0);

  const extrasLinhas = extras.split("\n").map(l => l.trim()).filter(Boolean);

  let counter = 0;

  return (
    <PrintShell title="Receituário" onClose={onClose}>
      <DocHeader title="RECEITUÁRIO" />
      <div style={{ marginBottom: "14px" }}><strong>Paciente:</strong> {patient.ident.nome || ""}</div>
      <div style={{ textAlign: "center", marginBottom: "14px" }}>USO ORAL</div>
      {blocosComItens.length === 0 && extrasLinhas.length === 0 && <p style={{ textAlign: "center", color: "#888" }}>Nenhum item preenchido.</p>}
      {blocosComItens.map(bloco => (
        <div key={bloco.categoria} style={{ marginBottom: "12px" }}>
          <div style={{ fontWeight: 700, marginBottom: "6px" }}>
            {bloco.tituloExibido}:{(bloco.usoTopico || bloco.usoInalatorio) && (bloco.usoTopico ? " USO TÓPICO" : " USO INALATÓRIO")}
          </div>
          {bloco.itensSelecionados.map((item, idx) => {
            counter++;
            return (
              <div key={bloco.categoria + idx} style={{ marginBottom: "8px", paddingLeft: "18px" }}>
                {item.via && <div style={{ fontStyle: "italic" }}>{item.via}</div>}
                <div>{counter}. {item.nome} {"-".repeat(8)} {item.qtd}</div>
                <div style={{ paddingLeft: "18px" }}>{item.posologia}</div>
              </div>
            );
          })}
        </div>
      ))}
      {extrasLinhas.length > 0 && (
        <div style={{ marginBottom: "12px" }}>
          <div style={{ fontWeight: 700, marginBottom: "6px" }}>OUTRAS MEDICAÇÕES:</div>
          <div style={{ paddingLeft: "18px", whiteSpace: "pre-wrap" }}>{extras}</div>
        </div>
      )}
      <DocFooter />
    </PrintShell>
  );
}

// Autocompletar: enquanto você digita o nome na ÚLTIMA linha, sugere medicações comuns; clicar completa a linha.
function sugerirMedicacoes(textoCompleto, limite) {
  const norm = t => garantirString(t).normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();
  const linhas = garantirString(textoCompleto).split("\n");
  const ultima = linhas[linhas.length - 1] || "";
  const q = norm(ultima);
  if (q.length < 2) return [];
  return MEDICACOES_COMUNS.filter(m => { const n = norm(m); return n.startsWith(q) && n !== q; }).slice(0, limite || 6);
}

function SugestoesMedicacao({ texto, onEscolher }) {
  const lista = sugerirMedicacoes(texto, 6);
  if (lista.length === 0) return null;
  return (
    <div style={{ display: "flex", flexWrap: "wrap", gap: "6px", marginTop: "6px", alignItems: "center" }}>
      <span style={{ fontSize: "11px", color: "var(--color-text-tertiary)" }}>Sugestões:</span>
      {lista.map(m => (
        <button
          key={m} type="button"
          onClick={() => {
            const linhas = garantirString(texto).split("\n");
            linhas[linhas.length - 1] = m + " ";
            onEscolher(linhas.join("\n"));
          }}
          style={{ fontSize: "12px", padding: "3px 10px", borderRadius: "14px", border: "0.5px solid var(--color-border-info)", background: "var(--color-background-info)", color: "var(--color-text-info)" }}
        >{m}</button>
      ))}
    </div>
  );
}

// Impressão rápida da receita simples (sem passar pelo Word)
function ReceitaRapidaPrint({ patient, meds, onClose }) {
  const linhas = separarMedicacoesComEspaco(
    transformarPosologiaTexto(garantirString((meds || []).join("\n"))).split("\n").map(l => l.trim()).filter(Boolean)
  );
  const i = patient.ident || {};
  return (
    <PrintShell title="Receituário" onClose={onClose}>
      <DocHeader title="RECEITUÁRIO" />
      <div style={{ marginBottom: "4px" }}><strong>Paciente:</strong> {i.nome || ""}</div>
      <div style={{ marginBottom: "14px", fontSize: "12px" }}>
        {i.prontuario ? <>Prontuário: {i.prontuario} · </>: null}{i.maeNome ? <>Mãe: {i.maeNome} · </> : null}Data: {new Date().toLocaleDateString("pt-BR")}
      </div>
      <div style={{ paddingLeft: "8px" }}>
        {linhas.map((l, k) => l === "" ? <div key={k} style={{ height: "10px" }} /> : <div key={k} style={{ marginBottom: "2px", fontWeight: /^TOMAR\b/i.test(l) ? 400 : 600 }}>{l}</div>)}
      </div>
      <DocFooter />
    </PrintShell>
  );
}

// Impressão rápida dos exames: laboratoriais em folha de receita; imagem/especiais em folha própria (uma para cada)
function ExamesRapidoPrint({ patient, labs, especiais, onClose }) {
  const i = patient.ident || {};
  const idade = calcIdade(i.dn);
  const hoje = new Date().toLocaleDateString("pt-BR");
  const blocosLab = [];
  const listaLabs = Array.isArray(labs) ? labs : [];
  for (let k = 0; k < listaLabs.length; k += MAX_LABS_POR_FOLHA) blocosLab.push(listaLabs.slice(k, k + MAX_LABS_POR_FOLHA));
  const listaEsp = Array.isArray(especiais) ? especiais : [];
  const total = blocosLab.length + listaEsp.length;
  let n = 0;
  const quebra = () => { n++; return n < total ? { pageBreakAfter: "always", breakAfter: "page" } : {}; };
  return (
    <PrintShell title="Solicitação de exames" onClose={onClose}>
      {blocosLab.map((bloco, k) => (
        <div key={"lab" + k} style={quebra()}>
          <DocHeader title="RECEITUÁRIO" />
          <div style={{ marginBottom: "10px" }}><strong>Paciente:</strong> {i.nome || ""}</div>
          <div style={{ textAlign: "center", fontWeight: 700, marginBottom: "14px" }}>SOLICITAÇÃO DE EXAMES LABORATORIAIS</div>
          <div style={{ paddingLeft: "8px", columnCount: 2, columnGap: "24px" }}>{bloco.map((l, j) => <div key={j} style={{ marginBottom: "2px", breakInside: "avoid" }}>{l}</div>)}</div>
          <DocFooter />
        </div>
      ))}
      {listaEsp.map((ex, k) => (
        <div key={"esp" + k} style={quebra()}>
          <DocHeader title="SOLICITAÇÃO E AUTORIZAÇÃO DE EXAMES ESPECIAIS" />
          <div style={{ marginBottom: "4px" }}><strong>Paciente:</strong> {i.nome || ""}</div>
          <div style={{ marginBottom: "14px", fontSize: "12px" }}>
            {i.prontuario ? <>Registro: {i.prontuario} · </> : null}{i.maeNome ? <>Mãe: {i.maeNome} · </> : null}{idade != null ? <>Idade: {idade} · </> : null}{i.sexo ? <>Sexo: {i.sexo} · </> : null}Setor: GERIATRIA · Data: {hoje}
          </div>
          <div style={{ fontWeight: 700, marginBottom: "6px" }}>EXAME SOLICITADO</div>
          <div style={{ paddingLeft: "8px", marginBottom: "40px" }}>{ex}</div>
          <div style={{ display: "flex", justifyContent: "space-between", fontSize: "11px", marginTop: "40px" }}>
            <div>Carimbo e Assinatura do Solicitante</div>
            <div>Carimbo e Assinatura da Chefia</div>
          </div>
          <DocFooter />
        </div>
      ))}
    </PrintShell>
  );
}

function ReceitaEspecialPrint({ patient, consulta, itemId, onClose }) {
  const itens = (consulta.docs && Array.isArray(consulta.docs.receitasEspeciais)) ? consulta.docs.receitasEspeciais : [];
  const re = itens.find(r => r.id === itemId) || {};
  return (
    <PrintShell title="Receituário de controle especial" onClose={onClose}>
      <DocHeader title="RECEITUÁRIO DE CONTROLE ESPECIAL" />
      <div style={{ display: "flex", justifyContent: "space-between", marginBottom: "10px" }}>
        <div>
          <div style={{ fontWeight: 700 }}>IDENTIFICAÇÃO DO EMITENTE</div>
          <div>Nome completo: {re.medicoNome}</div>
        </div>
        <div style={{ textAlign: "right", fontWeight: 700, fontSize: "11px" }}>
          <div>1ª VIA - Farmácia</div>
          <div>2ª VIA - Paciente</div>
        </div>
      </div>
      <div style={{ marginBottom: "4px" }}>CRM: {re.crmNum}    UF: {re.ufMedico}</div>
      <div style={{ marginBottom: "4px" }}>Endereço completo e telefone: {re.enderecoMedico}</div>
      <div style={{ marginBottom: "14px" }}>Cidade: {re.cidadeMedico}    UF: {re.ufMedico}</div>
      <div style={{ marginBottom: "6px" }}><strong>Paciente:</strong> {patient.ident.nome || ""}</div>
      <div style={{ marginBottom: "6px" }}><strong>Endereço:</strong></div>
      <div style={{ marginBottom: "14px" }}><strong>Prescrição:</strong></div>
      <div style={{ whiteSpace: "pre-wrap", marginBottom: "22px", paddingLeft: "8px" }}>{re.prescricao}</div>
      <div style={{ display: "flex", justifyContent: "space-between", fontWeight: 700, marginTop: "30px" }}>
        <div>IDENTIFICAÇÃO DO COMPRADOR</div>
        <div>IDENTIFICAÇÃO DO FORNECEDOR</div>
      </div>
      <div style={{ display: "flex", justifyContent: "space-between", fontSize: "12px", marginTop: "6px" }}>
        <div>
          <div>Nome:</div>
          <div>Ident.: Org. Emissor:</div>
          <div>End.:</div>
          <div>Cidade: UF:</div>
          <div>Telefone:</div>
        </div>
        <div style={{ textAlign: "right" }}>
          <div>______/______/______</div>
          <div style={{ fontSize: "10px", marginTop: "20px" }}>ASSINATURA DO FARMACÊUTICO</div>
          <div style={{ fontSize: "10px" }}>DATA</div>
        </div>
      </div>
      <DocFooter />
    </PrintShell>
  );
}

function ExameSimplesPrint({ patient, consulta, itemId, onClose }) {
  const itens = (consulta.docs && Array.isArray(consulta.docs.examesSimplesLista)) ? consulta.docs.examesSimplesLista : [];
  const es = itens.find(r => r.id === itemId) || { texto: "" };
  const texto = es.texto !== undefined ? es.texto : EXAMES_LABORATORIAIS_PADRAO.join("\n");
  const linhas = texto.split("\n").map(l => l.trim()).filter(Boolean);
  return (
    <PrintShell title="Solicitação de exames laboratoriais" onClose={onClose}>
      <DocHeader title="RECEITUÁRIO" />
      <div style={{ marginBottom: "10px" }}><strong>Paciente:</strong> {patient.ident.nome || ""}</div>
      <div style={{ textAlign: "center", fontWeight: 700, marginBottom: "14px" }}>SOLICITAÇÃO DE EXAMES LABORATORIAIS</div>
      <ol style={{ paddingLeft: "20px" }}>
        {linhas.map((l, i) => <li key={i} style={{ marginBottom: "3px" }}>{l}</li>)}
      </ol>
      <DocFooter />
    </PrintShell>
  );
}

function ExameEspecialPrint({ patient, consulta, itemId, onClose }) {
  const itens = (consulta.docs && Array.isArray(consulta.docs.examesEspeciais)) ? consulta.docs.examesEspeciais : [];
  const ee = itens.find(r => r.id === itemId) || {};
  const idade = calcIdade(patient.ident.dn);
  const carLabel = { urgencia_absoluta: "URGÊNCIA ABSOLUTA", urgencia_relativa: "URGÊNCIA RELATIVA", rotina: "ROTINA", controle: "CONTROLE" };
  const cellStyle = { border: "1px solid #000", padding: "5px 8px", fontSize: "12px" };
  const headStyle = { border: "1px solid #000", padding: "4px 8px", fontWeight: 700, fontSize: "11px", background: "#f0f0f0" };
  return (
    <PrintShell title="Solicitação e autorização de exames especiais" onClose={onClose}>
      <div style={{ textAlign: "center", fontWeight: 700, fontSize: "13px", marginBottom: "10px" }}>
        HOSPITAL DOS SERVIDORES DO ESTADO<br />SOLICITAÇÃO E AUTORIZAÇÃO DE EXAMES ESPECIAIS
      </div>
      <table style={{ width: "100%", borderCollapse: "collapse", marginBottom: "10px" }}>
        <tbody>
          <tr><td style={cellStyle}><strong>PACIENTE:</strong> {patient.ident.nome}</td><td style={cellStyle}><strong>REGISTRO:</strong> {ee.registro || patient.ident.prontuario}</td></tr>
          <tr><td style={cellStyle}><strong>MÃE:</strong> {patient.ident.maeNome}</td><td style={cellStyle}><strong>ENF.:</strong> {ee.enf}</td></tr>
          <tr>
            <td style={cellStyle}><strong>LEITO:</strong> {ee.leito} &nbsp;&nbsp; <strong>IDADE:</strong> {idade != null ? idade : ""} &nbsp;&nbsp; <strong>SEXO:</strong> {patient.ident.sexo}</td>
            <td style={cellStyle}><strong>SETOR SOLICITANTE:</strong> {ee.setorSolicitante || "GERIATRIA"}</td>
          </tr>
        </tbody>
      </table>
      <div style={headStyle}>EXAMES REALIZADOS</div>
      <div style={{ ...cellStyle, minHeight: "40px", marginBottom: "8px" }}>{ee.examesRealizados}</div>
      <div style={headStyle}>DADOS CLÍNICOS</div>
      <div style={{ ...cellStyle, minHeight: "50px", marginBottom: "8px" }}>{ee.dadosClinicos}</div>
      <div style={headStyle}>HIPÓTESE DIAGNÓSTICA</div>
      <div style={{ ...cellStyle, minHeight: "30px", marginBottom: "8px" }}>{ee.hipoteseDiagnostica}</div>
      <div style={headStyle}>EXAME SOLICITADO</div>
      <div style={{ ...cellStyle, minHeight: "30px", marginBottom: "8px" }}>{ee.exameSolicitado}</div>
      <div style={headStyle}>CARÁTER</div>
      <table style={{ width: "100%", borderCollapse: "collapse", marginBottom: "10px" }}>
        <tbody>
          <tr>
            {["urgencia_absoluta","urgencia_relativa","rotina","controle"].map(c => (
              <td key={c} style={{ ...cellStyle, fontWeight: ee.carater === c ? 700 : 400, background: ee.carater === c ? "#dde" : "transparent" }}>
                {ee.carater === c ? "[X] " : "[ ] "}{carLabel[c]}
              </td>
            ))}
          </tr>
        </tbody>
      </table>
      <div style={{ ...cellStyle, marginBottom: "8px" }}>Data: {fmtDateShort()}</div>
      <div style={{ display: "flex", justifyContent: "space-between", margin: "20px 0", fontSize: "11px" }}>
        <div>Carimbo e Assinatura do Solicitante</div>
        <div>Carimbo e Assinatura da Chefia</div>
      </div>
      <div style={headStyle}>OBSERVAÇÕES</div>
      <div style={{ ...cellStyle, minHeight: "30px" }}>{ee.observacoes}</div>
      <DocFooter />
    </PrintShell>
  );
}

function VacinacaoPrint({ patient, consulta, onClose }) {
  const vd = (consulta.docs && consulta.docs.vacinacao) || { selecionados: {} };
  const selRaw = vd.selecionados || {};
  const sel = {};
  VACINAS_DOC.forEach(v => { sel[v] = selRaw[v] !== false; });
  return (
    <PrintShell title="Solicitação de atualização vacinal" onClose={onClose}>
      <DocHeader title="RECEITUÁRIO" />
      <div style={{ marginBottom: "10px" }}><strong>Paciente:</strong> {patient.ident.nome || ""}</div>
      <div style={{ textAlign: "center", fontWeight: 700, marginBottom: "14px" }}>SOLICITO ATUALIZAÇÃO VACINAL - CALENDÁRIO DE VACINAÇÃO DO IDOSO</div>

      {sel["Influenza"] && (
        <div style={{ marginBottom: "10px" }}>
          <strong>•</strong> Influenza (Dose anual):
          <div style={{ paddingLeft: "16px" }}>○ Dose: _____/_____/_____ &gt; Reforço anual.</div>
        </div>
      )}
      {sel["COVID-19"] && (
        <div style={{ marginBottom: "10px" }}>
          <strong>•</strong> COVID-19 (Dose de reforço a cada 6 meses):
          <div style={{ paddingLeft: "16px" }}>○ Dose: _____/_____/_____ &gt; Repetir após 6 meses: _____/_____/_____ &gt; Reforço a cada 6 meses.</div>
        </div>
      )}
      {sel["Pneumocócica"] && (
        <div style={{ marginBottom: "10px" }}>
          <strong>•</strong> Pneumocócica:
          <div style={{ paddingLeft: "16px" }}>
            <div>○ Preferência = VPC20 (Dose única): _____/_____/_____.</div>
            <div style={{ fontWeight: 700, fontSize: "11px" }}>OBS: DISPONÍVEL APENAS NA REDE PARTICULAR - R$ 350-550,00.</div>
            <div>○ Se indisponibilidade de VPC20:</div>
            <div style={{ paddingLeft: "16px" }}>
              <div>■ VPC13: _____/_____/_____ &gt; Após 6 meses, fazer:</div>
              <div>■ VPP23: _____/_____/_____ &gt; Repetir após 5 anos: _____/_____/_____.</div>
            </div>
            <div style={{ fontWeight: 700, fontSize: "11px" }}>OBS: DISPONÍVEL NO SUS APENAS PARA GRUPOS DE RISCO NO CRIE: Hospital Universitário Oswaldo Cruz – UPE - CRIE-PE (Rua Arnóbio Marques, 310, Santo Amaro, Recife – PE). Contato: (81) 3184-1370 ou (81) 3184-1369.</div>
          </div>
        </div>
      )}
      {sel["dT/dTpa"] && (
        <div style={{ marginBottom: "10px" }}>
          <strong>•</strong> dT/dTpa:
          <div style={{ paddingLeft: "16px" }}>
            <div>○ Sem esquema prévio:</div>
            <div style={{ paddingLeft: "16px" }}>
              <div>■ dT: _____/_____/_____ &gt; Repetir após 2 meses: _____/_____/_____ &gt; Após 2 meses da última dose, fazer:</div>
              <div>■ dTpa: _____/_____/_____ &gt; Repetir a cada 10 anos.</div>
            </div>
            <div>○ Com esquema prévio:</div>
            <div style={{ paddingLeft: "16px" }}>■ dTpa (Dose de reforço a cada 10 anos): _____/_____/_____ &gt; Repetir a cada 10 anos.</div>
          </div>
        </div>
      )}
      {sel["Hepatite B"] && (
        <div style={{ marginBottom: "10px" }}>
          <strong>•</strong> Hepatite B:
          <div style={{ paddingLeft: "16px" }}>○ Dose: _____/_____/_____ &gt; Repetir após 1 mês: _____/_____/_____ &gt; Repetir após 6 meses da 1ª dose: _____/_____/_____.</div>
        </div>
      )}
      {sel["Vírus sincicial respiratório (VSR)"] && (
        <div style={{ marginBottom: "10px" }}>
          <strong>•</strong> Vírus sincicial respiratório (VSR) (Dose única): _____/_____/_____.
        </div>
      )}
      {sel["Herpes-zóster (VZR recombinante)"] && (
        <div style={{ marginBottom: "10px" }}>
          <strong>•</strong> Herpes-zóster (VZR recombinante - Shingrix):
          <div style={{ paddingLeft: "16px" }}>
            <div>○ Dose: _____/_____/_____ &gt; Repetir após 2 meses: _____/_____/_____.</div>
            <div style={{ fontWeight: 700, fontSize: "11px" }}>OBS: DISPONÍVEL APENAS NA REDE PARTICULAR - R$ 700-950,00 POR DOSE (R$ 1400-1900,00 TOTAL).</div>
          </div>
        </div>
      )}
      <DocFooter />
    </PrintShell>
  );
}

function ConsultaCompletaPrint({ patient, consulta, onClose, ambulatorio, nomeAmbulatorioSelecionado }) {
  const idade = calcIdade(patient.ident.dn);
  const i = patient.ident;
  const a = consulta.antecedentes || {};
  const aga = consulta.aga || {};
  const ef = consulta.exameFisico || {};
  const pl = consulta.plano || {};
  const ativos = PROBLEMAS.filter(p => consulta.problemas && consulta.problemas[p]);
  const customAtivos = (consulta.problemasCustom || []).filter(c => c.checked);
  const notas = consulta.problemasNotas || {};
  const pend = consulta.pendencias || [];

  // Dados herdados da consulta anterior (se esta consulta foi criada copiando de outra)
  // Usado para identificar na impressão o que foi mantido vs. editado nesta consulta.
  // Prioriza o snapshot salvo no momento da criação (mais preciso: reflete o estado antes de qualquer
  // edição nesta sessão). Se não existir (consultas criadas antes desta funcionalidade), busca
  // dinamicamente a consulta anterior real do paciente por data, para funcionar retroativamente.
  const consultasAnterioresPorData = (patient.consultas || [])
    .filter(c => !c.deletedAt && c.id !== consulta.id)
    .sort((a, b) => new Date(b.data) - new Date(a.data));
  const herdado = consulta._dadosHerdados || consultasAnterioresPorData[0] || null;
  const aHerdado = herdado?.antecedentes || {};
  const plHerdado = herdado?.plano || {};
  const agaHerdado = herdado?.aga || {};
  const efHerdado = herdado?.exameFisico || {};

  // Selo visual indicando origem do dado
  function SeloOrigem({ atual, herdadoVal }) {
    if (!herdado) return null; // primeira consulta, sem comparação
    const mudou = (atual || "") !== (herdadoVal || "");
    return (
      <span style={{
        fontSize: "9px", marginLeft: "6px", padding: "1px 6px", borderRadius: "8px",
        background: mudou ? "#fff3cd" : "#e8f0fe",
        color: mudou ? "#856404" : "#1a73e8",
        fontWeight: 600, verticalAlign: "middle",
      }}>
        {mudou ? "ATUALIZADO" : "mantido"}
      </span>
    );
  }

  // Selo de seção — compara múltiplos campos de uma vez e mostra um único selo agregado no título
  function SeloSecao({ campos }) {
    if (!herdado) return null;
    const mudou = campos.some(([atual, herdadoVal]) => (atual || "") !== (herdadoVal || ""));
    return (
      <span style={{
        fontSize: "9px", marginLeft: "8px", padding: "2px 8px", borderRadius: "8px",
        background: mudou ? "#fff3cd" : "#e8f0fe",
        color: mudou ? "#856404" : "#1a73e8",
        fontWeight: 600, verticalAlign: "middle",
      }}>
        {mudou ? "ATUALIZADO" : "mantido"}
      </span>
    );
  }

  // Diff de medicações — identifica linhas novas e suspensas desde a consulta anterior
  const medsAtuais = (consulta.medicacoesTexto || "").split("\n").map(l => l.trim()).filter(Boolean);
  const medsHerdadas = herdado ? (herdado.medicacoesTexto || "").split("\n").map(l => l.trim()).filter(Boolean) : [];
  const medsNovasSet = new Set(medsAtuais.filter(m => !medsHerdadas.some(h => h.toLowerCase().slice(0,15) === m.toLowerCase().slice(0,15))));
  const medsSuspensas = herdado ? medsHerdadas.filter(h => !medsAtuais.some(m => m.toLowerCase().slice(0,15) === h.toLowerCase().slice(0,15))) : [];

  // Comorbidades novas desde a última consulta
  const probHerdado = herdado?.problemas || {};
  const customHerdado = (herdado?.problemasCustom || []).filter(c => c.checked).map(c => c.nome);

  const sectionTitle = { fontWeight: 700, fontSize: "13px", marginTop: "16px", marginBottom: "6px", borderBottom: "1px solid #ccc", paddingBottom: "3px" };
  const label = { fontWeight: 700 };

  // Nome do arquivo: "NomePaciente_DD-MM-AAAA"
  const nomeArquivo = [
    (i.nome || 'Paciente').replace(/[^a-zA-ZÀ-ÿ0-9 ]/g, '').trim().replace(/ +/g, '_'),
    fmtDate(consulta.data).replace(/\//g, '-'),
  ].join('_');

  return (
    <PrintShell title="Consulta completa" onClose={onClose} fileName={nomeArquivo} patient={patient} consulta={consulta}>
      <div id="print-content" style={{ lineHeight: 1.65 }}>
      {herdado && (
        <div style={{ background: "#f0f7ff", border: "1px solid #cce0ff", borderRadius: "8px", padding: "8px 12px", fontSize: "12px", marginBottom: "12px" }}>
          <i className="ti ti-info-circle" aria-hidden="true"></i> Comparando com a consulta anterior de <strong>{fmtDate(herdado.data)}</strong>. Trechos marcados <span style={{ background: "#fff3cd", padding: "1px 5px", borderRadius: "6px", color: "#856404", fontWeight: 600 }}>ATUALIZADO</span> foram alterados desde então; os demais foram mantidos sem edição.
        </div>
      )}
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: "12px" }}>
        <img src={`data:image/png;base64,${LOGO_HSE_BASE64}`} alt="HSE" style={{ height: "48px", objectFit: "contain" }} />
        <div style={{ textAlign: "center", flex: 1, fontWeight: 700, fontSize: "14px", letterSpacing: "0.3px" }}>
          {getNomeAmbulatorio(ambulatorio || storageGet(sessionStorage, "ambulatorio") || "cempre")}
          {nomeAmbulatorioSelecionado && (
            <div style={{ fontSize: "11px", fontWeight: 400, marginTop: "2px" }}>{nomeAmbulatorioSelecionado}</div>
          )}
        </div>
        <img src={`data:image/png;base64,${LOGO_GERIATRIA_BASE64}`} alt="Geriatria" style={{ height: "48px", objectFit: "contain" }} />
      </div>
      <div style={{ marginBottom: "4px" }}><span style={label}>Paciente:</span> {i.nome || "—"}</div>
      <div style={{ marginBottom: "4px" }}><span style={label}>Data da consulta:</span> {fmtDate(consulta.data)}</div>

      <div style={sectionTitle}>IDENTIFICAÇÃO</div>
      <div>Prontuário: {i.prontuario || "—"} · CPF: {i.cpf || "—"} · Sexo: {i.sexo || "—"} · Data de nascimento: {i.dn ? fmtDate(i.dn) : "—"} · Idade: {idade != null ? idade + " anos" : "—"}</div>
      <div>Nome da mãe: {i.maeNome || "—"} · Naturalidade: {i.natural || "—"} · Procedência: {i.procedente || "—"}</div>
      <div>Profissão: {i.profissao || "—"} · Escolaridade: {i.escolaridade || "—"} · Estado civil: {i.estadoCivil || "—"} · Religião: {i.religiao || "—"}</div>
      <div>Acompanhante: {i.acompanhante || "—"} · Cuidador: {i.cuidador || "—"} · Mora com: {i.moraCom || "—"} · Pode contar com: {i.podeContarCom || "—"} · Telefone: {i.telefone || "—"}</div>

      <div style={sectionTitle}>LISTA DE PROBLEMAS<SeloSecao campos={[
        [JSON.stringify(consulta.problemas || {}), JSON.stringify(probHerdado)],
        [JSON.stringify((consulta.problemasCustom || []).filter(c => c.checked).map(c => c.nome)), JSON.stringify(customHerdado)],
      ]} /></div>
      {ativos.length === 0 && customAtivos.length === 0 ? <div>Nenhuma comorbidade ativa registrada.</div> : (() => {
        const ordemSalvaImpressao = consulta.problemasOrdem || [];
        const itensParaImprimir = [
          ...ativos.map(p => ({ chave: p, nome: p, nota: notas[p], ehNova: herdado && !probHerdado[p], key: p })),
          ...customAtivos.map(c => ({ chave: `custom:${c.id}`, nome: c.nome, nota: c.nota, ehNova: herdado && !customHerdado.includes(c.nome), key: c.id })),
        ];
        itensParaImprimir.sort((a, b) => {
          const idxA = ordemSalvaImpressao.indexOf(a.chave);
          const idxB = ordemSalvaImpressao.indexOf(b.chave);
          if (idxA === -1 && idxB === -1) return 0;
          if (idxA === -1) return 1;
          if (idxB === -1) return -1;
          return idxA - idxB;
        });
        return (
          <ol style={{ margin: 0, paddingLeft: "18px" }}>
            {itensParaImprimir.map(item => (
              <li key={item.key}>{item.nome}{item.nota ? ` - ${item.nota}` : ""}{item.ehNova && <span style={{ fontSize: "9px", marginLeft: "6px", padding: "1px 6px", borderRadius: "8px", background: "#e6f4ea", color: "#1e7e34", fontWeight: 600 }}>NOVO</span>}</li>
            ))}
          </ol>
        );
      })()}

      <div style={sectionTitle}>ANTECEDENTES<SeloSecao campos={[
        [a.tabagismo, aHerdado.tabagismo], [a.etilismo, aHerdado.etilismo],
        [a.cirurgias, aHerdado.cirurgias], [a.internamentos, aHerdado.internamentos],
        [a.alergias, aHerdado.alergias], [a.historicoFamiliar, aHerdado.historicoFamiliar],
      ]} /></div>
      <div>Tabagismo: {a.tabagismo || "—"}{a.tabagismo && a.tabagismo !== "Nunca fumou" && (a.macosAno || a.macosDia) ? ` — ${a.macosDia || "?"}mç/dia, ${a.macosAno || "?"}mç-ano${a.tabagismoInicio ? `, início ${a.tabagismoInicio}` : ""}${a.tabagismoCessou ? `, cessou ${a.tabagismoCessou}` : ""}` : ""}{a.tabagismoObs ? ` — ${a.tabagismoObs}` : ""}{a.tabagismoPassivo ? ` · Tabagismo passivo: Sim${a.tabagismoPassivoObs ? ` (${a.tabagismoPassivoObs})` : ""}` : ""}</div>
      <div>Etilismo: {a.etilismo || "—"}{a.etilismo && a.etilismo !== "Nega" ? ` — ${a.etilismoTipo || ""}${a.etilismoFrequencia ? `, ${a.etilismoFrequencia}` : ""}${a.etilismoInicio ? `, início ${a.etilismoInicio}` : ""}${a.etilismoCessou ? `, cessou ${a.etilismoCessou}` : ""}` : ""}{a.etilismoObs ? ` — ${a.etilismoObs}` : ""}</div>
      <div>Cirurgias prévias:</div>
      <div style={{ whiteSpace: "pre-wrap", marginBottom: "6px" }}>{a.cirurgias || "—"}</div>
      <div>Internamentos no último ano:</div>
      <div style={{ whiteSpace: "pre-wrap", marginBottom: "6px" }}>{a.internamentos || "—"}</div>
      <div>Alergias: {a.alergias || "—"}</div>
      <div>Histórico familiar:</div>
      <div style={{ whiteSpace: "pre-wrap", marginBottom: "6px" }}>{a.historicoFamiliar || "—"}</div>

      <div style={sectionTitle}>MEDICAÇÕES EM USO<SeloSecao campos={[
        [consulta.medicacoesTexto, herdado?.medicacoesTexto], [consulta.medicacoesPrevias, herdado?.medicacoesPrevias],
      ]} /></div>
      {herdado && (medsNovasSet.size > 0 || medsSuspensas.length > 0) ? (
        <div>
          {medsAtuais.map((m, idx) => (
            <div key={idx} style={{ display: "flex", alignItems: "center", gap: "6px" }}>
              <span>{m}</span>
              {medsNovasSet.has(m) && <span style={{ fontSize: "9px", padding: "1px 6px", borderRadius: "8px", background: "#e6f4ea", color: "#1e7e34", fontWeight: 600 }}>NOVA</span>}
            </div>
          ))}
          {medsSuspensas.length > 0 && (
            <div style={{ marginTop: "6px", fontSize: "12px" }}>
              <span style={{ fontWeight: 700, color: "#856404" }}>Suspensas desde a última consulta:</span>
              {medsSuspensas.map((m, idx) => <div key={idx} style={{ textDecoration: "line-through", color: "#999" }}>{m}</div>)}
            </div>
          )}
        </div>
      ) : (
        <div style={{ whiteSpace: "pre-wrap" }}>{consulta.medicacoesTexto || "—"}</div>
      )}
      {consulta.medicacoesPrevias && (<><div style={{ fontWeight: 700, marginTop: "6px" }}>Uso prévio:</div><div style={{ whiteSpace: "pre-wrap" }}>{consulta.medicacoesPrevias}</div></>)}

      <div style={sectionTitle}>QUEIXAS<SeloOrigem atual={consulta.queixas} herdadoVal={herdado?.queixas} /></div>
      <div style={{ whiteSpace: "pre-wrap" }}>{consulta.queixas || "—"}</div>

      {(() => {
        const isda = consulta.isda || {};
        const isdaHerdado = herdado?.isda || {};
        const sistemas = getSistemasISDA(i.sexo || "");
        const sistemasComDados = sistemas.filter(sis => {
          const d = isda[sis.chave] || {};
          return sis.itens.some(it => d[it]) || d._obs;
        });
        return (
          <>
            <div style={sectionTitle}>INTERROGATÓRIO SINTOMATOLÓGICO POR SISTEMAS (ISDA)<SeloSecao campos={[
              [JSON.stringify(isda), JSON.stringify(isdaHerdado)],
            ]} /></div>
            {sistemasComDados.length === 0 ? <div>Sem sintomas positivos registrados no ISDA.</div> : sistemasComDados.map(sis => {
              const d = isda[sis.chave] || {};
              const positivos = sis.itens.filter(it => d[it]);
              return (
                <div key={sis.chave} style={{ marginBottom: "4px" }}>
                  <span style={{ fontWeight: 700 }}>{sis.label}:</span> {positivos.join(", ") || "—"}
                  {d._obs && <span> — {d._obs}</span>}
                </div>
              );
            })}
          </>
        );
      })()}

      <div style={sectionTitle}>AVALIAÇÃO GERIÁTRICA AMPLA<SeloSecao campos={[
        [JSON.stringify(aga.aivd), JSON.stringify(agaHerdado.aivd)], [JSON.stringify(aga.abvd), JSON.stringify(agaHerdado.abvd)],
        [aga.marcha, agaHerdado.marcha], [aga.quedas, agaHerdado.quedas], [aga.peso, agaHerdado.peso],
        [aga.queixasCognitivasDescricao, agaHerdado.queixasCognitivasDescricao], [aga.meem, agaHerdado.meem], [aga.moca, agaHerdado.moca],
        [aga.queixasHumorDescricao, agaHerdado.queixasHumorDescricao], [aga.phq9, agaHerdado.phq9],
        [aga.sonoObservacoes, agaHerdado.sonoObservacoes], [aga.higieneSono, agaHerdado.higieneSono],
      ]} /></div>
      <div>AIVD independentes: {Object.values(aga.aivd || {}).filter(Boolean).length}/9 ({Object.keys(aga.aivd || {}).filter(k => aga.aivd[k]).join(", ") || "—"})</div>
      {aga.aivdJustificativa && <div style={{ fontSize: "11px", marginLeft: "8px" }}>Obs. AIVD: {aga.aivdJustificativa}</div>}
      <div>ABVD independentes: {Object.values(aga.abvd || {}).filter(Boolean).length}/6 ({Object.keys(aga.abvd || {}).filter(k => aga.abvd[k]).join(", ") || "—"})</div>
      {aga.abvdJustificativa && <div style={{ fontSize: "11px", marginLeft: "8px" }}>Obs. ABVD: {aga.abvdJustificativa}</div>}
      <div>Marcha: {aga.marcha || "—"}{aga.marcha === "auxilio" && aga.marchaAuxilioDescricao ? ` — ${aga.marchaAuxilioDescricao}` : ""} · Dispositivo: {aga.dispositivo || "—"}</div>
      {(aga.tug || aga.sppbEquilibrio || aga.sppbMarcha || aga.sppbLevantarSentar) && (
        <div>
          {aga.tug && <>TUG: {aga.tug}s{parseFloat(aga.tug) >= 20 ? " (risco elevado de queda)" : ""} · </>}
          {(aga.sppbEquilibrio || aga.sppbMarcha || aga.sppbLevantarSentar) && (() => {
            const total = (parseInt(aga.sppbEquilibrio) || 0) + (parseInt(aga.sppbMarcha) || 0) + (parseInt(aga.sppbLevantarSentar) || 0);
            return <>SPPB: {total}/12 (equilíbrio {aga.sppbEquilibrio ?? "—"}, marcha {aga.sppbMarcha ?? "—"}, levantar/sentar {aga.sppbLevantarSentar ?? "—"})</>;
          })()}
        </div>
      )}
      <div>Quedas: {aga.quedas === "sim" ? `Sim (${aga.quedasNum || "?"})${aga.quedasDescricao ? " — " + aga.quedasDescricao : ""}` : "Não"}</div>
      {aga.fraturas === "sim" && <div>Fraturas: Sim{aga.fraturasDescricao ? ` — ${aga.fraturasDescricao}` : ""}</div>}
      {aga.tce === "sim" && <div>TCE: Sim{aga.tceDescricao ? ` — ${aga.tceDescricao}` : ""}</div>}
      <div>FRAIL: {Object.values(aga.frail || {}).filter(Boolean).length}/5 critérios — {Object.values(aga.frail || {}).filter(Boolean).length === 0 ? "Robusto" : Object.values(aga.frail || {}).filter(Boolean).length <= 2 ? "Pré-frágil" : "Frágil"}</div>

      {/* COGNIÇÃO — MEEM, MoCA, Mini-Cog detalhados */}
      <div>Cognição: {aga.semQueixasCognitivas ? "Sem queixas cognitivas" : aga.queixasCognitivasDescricao || "Queixa cognitiva referida"}</div>
      {!aga.semQueixasCognitivas && (() => {
        const meemItens = [
          { key: "meemOrientacaoTempo", label: "Orientação tempo", max: 5 },
          { key: "meemOrientacaoEspaco", label: "Orientação espaço", max: 5 },
          { key: "meemRegistro", label: "Registro", max: 3 },
          { key: "meemAtencao", label: "Atenção/cálculo", max: 5 },
          { key: "meemEvocacao", label: "Evocação", max: 3 },
          { key: "meemLinguagemNomeacao", label: "Nomeação", max: 2 },
          { key: "meemLinguagemRepetir", label: "Repetição", max: 1 },
          { key: "meemLinguagemComando", label: "Comando", max: 3 },
          { key: "meemLinguagemLer", label: "Leitura", max: 1 },
          { key: "meemLinguagemEscrever", label: "Escrita", max: 1 },
          { key: "meemCopia", label: "Cópia do pentágono", max: 1 },
        ];
        const meemTotal = meemItens.reduce((s, it) => s + (parseInt(aga[it.key]) || 0), 0);
        const temMEEM = meemItens.some(it => aga[it.key] !== undefined && aga[it.key] !== "");

        const mocaItens = [
          { key: "mocaVisuoespacial", label: "Visuoespacial/Executivo", max: 5 },
          { key: "mocaNomeacao", label: "Nomeação", max: 3 },
          { key: "mocaMemoria", label: "Memória", max: 5 },
          { key: "mocaAtencao", label: "Atenção", max: 6 },
          { key: "mocaLinguagem", label: "Linguagem", max: 3 },
          { key: "mocaAbstracao", label: "Abstração", max: 2 },
          { key: "mocaEvocacao", label: "Evocação tardia", max: 5 },
          { key: "mocaOrientacao", label: "Orientação", max: 6 },
        ];
        const mocaTotal = mocaItens.reduce((s, it) => s + (parseInt(aga[it.key]) || 0), 0);
        const temMoCA = mocaItens.some(it => aga[it.key] !== undefined && aga[it.key] !== "");

        const temMiniCog = aga.minicogEvocacao !== undefined || aga.minicogRelogio !== undefined;
        const minicogResult = (() => {
          const ev = parseInt(aga.minicogEvocacao); const rel = parseInt(aga.minicogRelogio);
          if (isNaN(ev)) return null;
          if (ev === 3) return "Normal";
          if (ev === 0) return "Alterado";
          return rel === 1 ? "Normal" : "Alterado";
        })();

        return (
          <div style={{ marginLeft: "16px", marginTop: "4px", fontSize: "12px" }}>
            {temMiniCog && (
              <div style={{ marginBottom: "4px" }}>
                <strong>Mini-Cog:</strong> Evocação {aga.minicogEvocacao ?? "—"}/3 · Relógio {aga.minicogRelogio === "1" ? "Normal" : aga.minicogRelogio === "0" ? "Anormal" : "—"} → <strong>{minicogResult || aga.minicog || "—"}</strong>
              </div>
            )}
            {temMEEM && (
              <div style={{ marginBottom: "4px" }}>
                <strong>MEEM: {meemTotal}/30</strong>
                <span style={{ marginLeft: "8px", color: "#666" }}>
                  ({meemItens.filter(it => aga[it.key] !== undefined && aga[it.key] !== "").map(it => `${it.label}: ${aga[it.key]}/${it.max}`).join(" · ")})
                </span>
              </div>
            )}
            {!temMEEM && aga.meem && <div><strong>MEEM:</strong> {aga.meem}/30</div>}
            {temMoCA && (
              <div style={{ marginBottom: "4px" }}>
                <strong>MoCA: {mocaTotal}/30</strong>
                <span style={{ marginLeft: "8px", color: "#666" }}>
                  ({mocaItens.filter(it => aga[it.key] !== undefined && aga[it.key] !== "").map(it => `${it.label}: ${aga[it.key]}/${it.max}`).join(" · ")})
                </span>
              </div>
            )}
            {!temMoCA && aga.moca && <div><strong>MoCA:</strong> {aga.moca}/30</div>}
            {/* CDR */}
            {aga.cdrGlobal && (
              <div><strong>CDR Global:</strong> {aga.cdrGlobal} — {aga.cdrGlobal === "0" ? "Sem demência" : aga.cdrGlobal === "0.5" ? "CCL/Questionável" : aga.cdrGlobal === "1" ? "Demência leve" : aga.cdrGlobal === "2" ? "Demência moderada" : "Demência grave"}</div>
            )}
          </div>
        );
      })()}

      {/* HUMOR — PHQ-9 detalhado */}
      <div>Humor: {aga.semQueixasHumor ? "Sem queixas de humor" : aga.queixasHumorDescricao || "Queixa de humor referida"}</div>
      {!aga.semQueixasHumor && (() => {
        const PHQ9_QUESTOES = [
          { key: "phq9Q1", texto: "1. Pouco interesse ou prazer" },
          { key: "phq9Q2", texto: "2. Para baixo/deprimido/sem esperança" },
          { key: "phq9Q3", texto: "3. Problemas de sono" },
          { key: "phq9Q4", texto: "4. Cansaço/pouca energia" },
          { key: "phq9Q5", texto: "5. Apetite alterado" },
          { key: "phq9Q6", texto: "6. Sentir-se mal consigo/fracasso" },
          { key: "phq9Q7", texto: "7. Dificuldade de concentração" },
          { key: "phq9Q8", texto: "8. Lentidão ou agitação" },
          { key: "phq9Q9", texto: "9. Pensamentos de morte/autolesão" },
        ];
        const respondidas = PHQ9_QUESTOES.filter(q => aga[q.key] !== undefined && aga[q.key] !== "");
        if (respondidas.length === 0 && !aga.phq9) return null;
        const pontos = PHQ9_QUESTOES.reduce((s, q) => s + (parseInt(aga[q.key]) || 0), 0);
        const nivel = pontos <= 4 ? "Mínima/ausente" : pontos <= 9 ? "Leve" : pontos <= 14 ? "Moderada" : pontos <= 19 ? "Moderadamente grave" : "Grave";
        const item9Positivo = parseInt(aga.phq9Q9) > 0;
        return (
          <div style={{ marginLeft: "16px", marginTop: "4px", fontSize: "12px" }}>
            {respondidas.length > 0 ? (
              <>
                <strong>PHQ-9: {pontos}/27 — Depressão {nivel}</strong>
                {item9Positivo && <div style={{ color: "#c00", fontWeight: 700 }}>⚠ Item 9 positivo — pensamentos de morte/autolesão relatados</div>}
                <div style={{ marginTop: "4px", display: "grid", gridTemplateColumns: "1fr 1fr", gap: "2px" }}>
                  {PHQ9_QUESTOES.map(q => aga[q.key] !== undefined && aga[q.key] !== "" ? (
                    <div key={q.key} style={{ fontSize: "11px" }}>
                      {q.texto} <strong>[{aga[q.key]}]</strong>
                    </div>
                  ) : null)}
                </div>
              </>
            ) : (
              <div><strong>PHQ-9:</strong> {aga.phq9}/27</div>
            )}
            {/* NPI */}
            {(() => {
              const NPI_SINTOMAS = [
                { key: "npiDelirios", label: "Delírios" }, { key: "npiAlucinacoes", label: "Alucinações" },
                { key: "npiAgitacao", label: "Agitação" }, { key: "npiDepressao", label: "Depressão" },
                { key: "npiAnsiedade", label: "Ansiedade" }, { key: "npiEuforia", label: "Euforia" },
                { key: "npiApatia", label: "Apatia" }, { key: "npiDesinibicao", label: "Desinibição" },
                { key: "npiIrritabilidade", label: "Irritabilidade" }, { key: "npiMotor", label: "Motor aberrante" },
                { key: "npiSono", label: "Sono" }, { key: "npiApetite", label: "Apetite" },
              ];
              const presentes = NPI_SINTOMAS.filter(s => aga[s.key] === "sim");
              if (presentes.length === 0) return null;
              return (
                <div style={{ marginTop: "4px" }}>
                  <strong>NPI:</strong> {presentes.map(s => s.label).join(", ")}
                  {aga.npiObservacoes && <div style={{ fontSize: "11px" }}>Obs: {aga.npiObservacoes}</div>}
                  {aga.npiImpactoCuidador && <div style={{ fontSize: "11px" }}>Impacto no cuidador: {aga.npiImpactoCuidador}/5</div>}
                </div>
              );
            })()}
          </div>
        );
      })()}
      {/* FAST — independente de queixa de humor/cognição, pode estar preenchido mesmo sem elas */}
      {aga.fastEstagio && (() => {
        const numero = parseInt(aga.fastEstagio);
        const estagioTexto = numero <= 3 ? "Envelhecimento normal / Comprometimento muito leve" : numero === 4 ? "Demência leve" : numero === 5 ? "Demência moderada" : numero === 6 ? "Demência moderadamente grave" : "Demência muito grave";
        const elegivelPaliativo = ["7a","7b","7c","7d","7e","7f"].includes(aga.fastEstagio);
        return (
          <div>
            <strong>FAST:</strong> Estágio {aga.fastEstagio} — {estagioTexto}
            {elegivelPaliativo && <div style={{ fontSize: "11px", fontWeight: 700 }}>⚕ FAST ≥ 7a: critério funcional compatível com elegibilidade para cuidados paliativos/hospice.</div>}
          </div>
        );
      })()}
      {/* Zarit (ZBI-12) — sobrecarga do cuidador */}
      {aga.zaritTotal && (() => {
        const total = parseInt(aga.zaritTotal);
        const classificacao = total <= 20 ? "Sobrecarga ausente/leve" : total <= 40 ? "Sobrecarga moderada" : "Sobrecarga severa";
        return <div><strong>Zarit (ZBI-12):</strong> {total}/48 — {classificacao}</div>;
      })()}
      {/* Sobrecarga do cuidador (marcada sem escala aplicada) */}
      {aga.sobrecargaCuidador && !aga.zaritTotal && (
        <div><strong>Sobrecarga do cuidador:</strong> referida/identificada (escala de Zarit não aplicada)</div>
      )}
      {/* Autopercepção de saúde (0–10) */}
      {(aga.autopercepcaoSaude !== undefined && aga.autopercepcaoSaude !== "" || aga.autopercepcaoMelhora || aga.autopercepcaoPiora) && (
        <div>
          <strong>Autopercepção de saúde:</strong> {aga.autopercepcaoSaude !== undefined && aga.autopercepcaoSaude !== "" ? `${aga.autopercepcaoSaude}/10` : "—"}
          {aga.autopercepcaoMelhora && <div style={{ fontSize: "11px" }}>O que melhora: {aga.autopercepcaoMelhora}</div>}
          {aga.autopercepcaoPiora && <div style={{ fontSize: "11px" }}>O que piora: {aga.autopercepcaoPiora}</div>}
        </div>
      )}
      {/* Solidão (0–10) */}
      {aga.solidao !== undefined && aga.solidao !== "" && (
        <div><strong>Solidão:</strong> {aga.solidao}/10</div>
      )}
      {/* Pergunta Surpresa — triagem paliativa */}
      {aga.perguntaSurpresa && (
        <div>
          <strong>Pergunta Surpresa:</strong> {aga.perguntaSurpresa === "sim" ? "Se surpreenderia se o paciente morresse no próximo ano" : "NÃO se surpreenderia se o paciente morresse no próximo ano"}
          {aga.metasDeCuidadoObs && <div style={{ fontSize: "11px" }}>Metas de cuidado: {aga.metasDeCuidadoObs}</div>}
        </div>
      )}
      <div>Sono: {aga.semQueixasSono ? "Sem queixas de sono" : `Roncos: ${aga.roncos || "—"} · Sonolência diurna: ${aga.sonolenciaDiurna || "—"} · Higiene do sono: ${aga.higieneSono || "—"}`}{aga.sonoObservacoes ? ` — ${aga.sonoObservacoes}` : ""}</div>
      <div>Visão: {aga.visao || "—"}{aga.visaoLentes === "sim" ? " (usa lentes corretivas)" : ""}{aga.visao === "alterada" && aga.visaoDescricao ? ` — ${aga.visaoDescricao}` : ""} · Audição: {aga.audicao || "—"}{aga.audicaoAparelho === "sim" ? " (usa aparelho auditivo)" : ""}{aga.audicao === "alterada" && aga.audicaoDescricao ? ` — ${aga.audicaoDescricao}` : ""}</div>
      <div>Incontinência urinária: {aga.incontinenciaUrinaria === "sim" ? `Sim${aga.incontinenciaUrinariaDes ? " — " + aga.incontinenciaUrinariaDes : ""}` : "Não"} · Incontinência fecal: {aga.incontinenciaFecal === "sim" ? `Sim${aga.incontinenciaFecalDes ? " — " + aga.incontinenciaFecalDes : ""}` : "Não"} · Constipação: {aga.constipacao === "sim" ? `Sim${aga.constipacaoDescricao ? " — " + aga.constipacaoDescricao : ""}` : "Não"}</div>
      <div>Peso: {aga.peso || "—"} kg · Peso habitual: {aga.pesoHabitual || "—"} kg · Altura: {aga.altura || "—"} m · IMC: {calcIMC(aga.peso, aga.altura) || "—"}</div>
      <div>Perda de peso: {aga.perdaPeso === "sim" ? `Sim — ${aga.perdaPesoKg || "?"} kg${aga.perdaPesoTempo ? ` em ${aga.perdaPesoTempo}` : ""}` : "Não"}</div>
      <div>Apetite: {aga.apetite || "—"} · Disfagia: {aga.disfagia || "—"}{aga.disfagiaDieta ? ` (${aga.disfagiaDieta})` : ""}</div>
      <div>Problemas dentários: {aga.problemasDentarios === "sim" ? `Sim${aga.problemasDentariosDes ? " — " + aga.problemasDentariosDes : ""}` : "Não"} · Prótese dentária: {aga.proteseDentaria === "sim" ? "Sim" : "Não"}</div>
      <div>Teste de força: {aga.testeForca || "—"} kgf · Circunferência da panturrilha: {aga.circPanturrilha || "—"} cm · Atividade física: {aga.atividadeFisica || "—"}</div>
      {aga.dieta && <div><strong>Dieta:</strong> {aga.dieta}</div>}
      {(() => {
        const sarcfKeys = ["sarcfForca","sarcfCaminhada","sarcfLevantarCadeira","sarcfEscadas","sarcfQuedas"];
        const temSARCF = sarcfKeys.some(k => aga[k] !== undefined && aga[k] !== "");
        if (!temSARCF) return null;
        const total = sarcfKeys.reduce((s, k) => s + (parseInt(aga[k]) || 0), 0);
        const positivo = total >= 4;
        return <div><strong>SARC-F:</strong> {total}/10 — {positivo ? "Rastreio POSITIVO para sarcopenia (≥4 pontos)" : "Rastreio negativo (<4 pontos)"}</div>;
      })()}
      {(() => {
        const mnaKeys = ["mnaPerdaApetite","mnaPerdaPeso","mnaMobilidade","mnaEstresse","mnaCognicao"];
        const temMNA = mnaKeys.some(k => aga[k] !== undefined && aga[k] !== "");
        if (!temMNA) return null;
        const imcMna = parseFloat(calcIMC(aga.peso, aga.altura));
        const qImc = !isNaN(imcMna) ? (imcMna < 19 ? 0 : imcMna < 21 ? 1 : imcMna < 23 ? 2 : 3) : 0;
        const total = mnaKeys.reduce((s, k) => s + (parseInt(aga[k]) || 0), 0) + qImc;
        const status = total <= 7 ? "Desnutrição" : total <= 11 ? "Risco de desnutrição" : "Estado nutricional normal";
        return <div><strong>MNA (triagem):</strong> {total}/14 — {status}</div>;
      })()}
      {aga.sexualidade && <div><strong>Sexualidade:</strong> {aga.sexualidade}</div>}

      <div style={sectionTitle}>PREVENÇÃO E VACINAS<SeloSecao campos={[
        [JSON.stringify(consulta.rastreioGeral || {}), JSON.stringify(herdado?.rastreioGeral || {})],
        [JSON.stringify(consulta.rastreioEspecifico || {}), JSON.stringify(herdado?.rastreioEspecifico || {})],
        [JSON.stringify(consulta.vacinas || {}), JSON.stringify(herdado?.vacinas || {})],
      ]} /></div>
      {(() => {
        const rg = consulta.rastreioGeral || {};
        const re = consulta.rastreioEspecifico || {};
        const vac = consulta.vacinas || {};
        const rgPreenchidos = RASTREIO_GERAL.filter(r => Array.isArray(rg[r.nome]) && rg[r.nome].some(reg => reg.data || reg.resultado));
        const reChaves = Object.keys(re).filter(k => Array.isArray(re[k]) && re[k].some(reg => reg.data || reg.resultado));
        const vacLabels = { influenza: "Influenza", covid: "COVID-19", pneumo: "Pneumocócica", dtpa: "dT/dTpa", hepB: "Hepatite B", vsr: "VSR", vzr: "Herpes-zóster (VZR)" };
        const vacPreenchidas = Object.keys(vac).filter(k => vac[k] && Object.values(vac[k]).some(v => v));
        const nadaPreenchido = rgPreenchidos.length === 0 && reChaves.length === 0 && vacPreenchidas.length === 0;
        if (nadaPreenchido) return <div>Nenhum item de prevenção ou vacina preenchido nesta consulta.</div>;
        return (
          <>
            {rgPreenchidos.length > 0 && (
              <>
                <div style={{ fontWeight: 700, marginTop: "6px" }}>Rastreio geral:</div>
                {rgPreenchidos.map(r => (
                  <div key={r.nome} style={{ marginBottom: "4px" }}>
                    <div style={{ fontWeight: 500 }}>{r.nome}:</div>
                    {rg[r.nome].filter(reg => reg.data || reg.resultado).map((reg, idx) => (
                      <div key={reg.id || idx} style={{ paddingLeft: "12px", whiteSpace: "pre-wrap" }}>
                        {reg.data ? fmtDate(reg.data) : "—"}{reg.resultado ? ` — ${reg.resultado}` : ""}
                      </div>
                    ))}
                  </div>
                ))}
              </>
            )}
            {reChaves.length > 0 && (
              <>
                <div style={{ fontWeight: 700, marginTop: "6px" }}>Rastreio específico por comorbidade:</div>
                {reChaves.map(k => (
                  <div key={k} style={{ marginBottom: "4px" }}>
                    <div style={{ fontWeight: 500 }}>{k.replace("::", " — ")}:</div>
                    {re[k].filter(reg => reg.data || reg.resultado).map((reg, idx) => (
                      <div key={reg.id || idx} style={{ paddingLeft: "12px", whiteSpace: "pre-wrap" }}>
                        {reg.data ? fmtDate(reg.data) : "—"}{reg.resultado ? ` — ${reg.resultado}` : ""}
                      </div>
                    ))}
                  </div>
                ))}
              </>
            )}
            {vacPreenchidas.length > 0 && (
              <>
                <div style={{ fontWeight: 700, marginTop: "6px" }}>Vacinas:</div>
                {vacPreenchidas.map(k => (
                  <div key={k}>
                    {vacLabels[k] || k}: {Object.entries(vac[k]).filter(([, v]) => v).map(([campo, v]) => `${campo}: ${fmtDate(v)}`).join(" · ")}
                  </div>
                ))}
              </>
            )}
          </>
        );
      })()}

      <div style={sectionTitle}>EXAME FÍSICO<SeloSecao campos={[
        [ef.geral, efHerdado.geral], [ef.acv, efHerdado.acv], [ef.ar, efHerdado.ar],
        [ef.abd, efHerdado.abd], [ef.ext, efHerdado.ext], [ef.sn, efHerdado.sn],
        [ef.pele, efHerdado.pele], [ef.outros, efHerdado.outros],
      ]} /></div>
      <div>PA sentado: {ef.paSentado || "—"} · PA em pé (3 min): {ef.paEmPe || "—"} · FC: {ef.fc || "—"} · FR: {ef.fr || "—"} · SatO2: {ef.sato2 || "—"} · Temp: {ef.temp || "—"}{ef.eva !== undefined && ef.eva !== "" ? ` · Dor (EVA): ${ef.eva}/10` : ""}</div>
      {(ef.peso || ef.hgt) && <div>Peso: {ef.peso || "—"} kg · HGT: {ef.hgt || "—"} mg/dL</div>}
      <div>Geral: {ef.geral || "—"}</div>
      <div>ACV: {ef.acv || "—"}</div>
      <div>AR: {ef.ar || "—"}</div>
      <div>ABD: {ef.abd || "—"}</div>
      <div>EXT: {ef.ext || "—"}</div>
      <div>SN: {ef.sn || "—"}</div>
      {ef.pele && <div>Pele: {ef.pele}</div>}
      {ef.outros && <div>Outros: {ef.outros}</div>}

      <div style={sectionTitle}>EXAMES<SeloSecao campos={[
        [consulta.labsTexto, herdado?.labsTexto], [consulta.imagemTexto, herdado?.imagemTexto],
      ]} /></div>
      <div style={{ whiteSpace: "pre-wrap" }}>{consulta.labsTexto || "—"}</div>
      {consulta.imagemTexto && (<><div style={{ fontWeight: 700, marginTop: "6px" }}>Imagem/outros:</div><div style={{ whiteSpace: "pre-wrap" }}>{consulta.imagemTexto}</div></>)}

      <div style={sectionTitle}>PLANO TERAPÊUTICO<SeloSecao campos={[
        [pl.ajuste, plHerdado.ajuste], [pl.solicito, plHerdado.solicito],
        [pl.orientacoes, plHerdado.orientacoes], [pl.encaminhamentos, plHerdado.encaminhamentos],
        [pl.retorno, plHerdado.retorno],
      ]} /></div>
      <div><strong>1. Ajuste medicamentoso:</strong></div>
      <div style={{ whiteSpace: "pre-wrap", marginBottom: "6px" }}>{pl.ajuste || "—"}</div>
      <div><strong>2. Solicito:</strong></div>
      <div style={{ whiteSpace: "pre-wrap", marginBottom: "6px" }}>{pl.solicito || "—"}</div>
      <div><strong>3. Orientações:</strong></div>
      <div style={{ whiteSpace: "pre-wrap", marginBottom: "6px" }}>{pl.orientacoes || "—"}</div>
      <div><strong>4. Encaminho para:</strong></div>
      <div style={{ whiteSpace: "pre-wrap", marginBottom: "6px" }}>{pl.encaminhamentos || "—"}</div>
      <div>5. Retorno(s) agendado(s):
        {(() => {
          const retornos = Array.isArray(pl.retornos) && pl.retornos.length > 0
            ? pl.retornos.filter(r => r.data)
            : (pl.retorno ? [{ id: "legado", data: pl.retorno, medico: "" }] : []);
          if (retornos.length === 0) return " —";
          return (
            <ul style={{ margin: "4px 0 0", paddingLeft: "18px" }}>
              {retornos.map(r => (
                <li key={r.id}>{fmtDate(r.data)}{r.medico ? ` — Dr(a). ${r.medico}` : ""}</li>
              ))}
            </ul>
          );
        })()}
      </div>

      {pl.impressaoGeriatrica && !pl.omitirImpressaoGeriatricaNaImpressao && (
        <>
          <div style={sectionTitle}>IMPRESSÃO GERIÁTRICA</div>
          <div style={{ whiteSpace: "pre-wrap" }}>{pl.impressaoGeriatrica}</div>
        </>
      )}

      <div style={sectionTitle}>PENDÊNCIAS</div>
      {pend.length === 0 ? <div>Nenhuma pendência registrada.</div> : (
        <ul style={{ margin: 0, paddingLeft: "18px" }}>
          {pend.map(p => <li key={p.id} style={{ textDecoration: p.done ? "line-through" : "none" }}>{p.text}</li>)}
        </ul>
      )}

      <DocFooter />
      </div>
    </PrintShell>
  );
}
