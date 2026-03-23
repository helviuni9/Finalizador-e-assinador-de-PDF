"""
Automatizador de Traduções Juramentadas v3
- Substituição correta de marcadores (runs fragmentados)
- Campo de referência livre com numeração automática dos arquivos
- Certificado + senha salvos nas configurações
- Conversão PDF via LibreOffice Windows
- Assinatura digital embutida via cryptography + pypdf
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import json, os, shutil, threading, copy, base64
from pathlib import Path
from datetime import datetime

# ── Diretórios base ────────────────────────────────────────────────────────
BASE_DIR    = Path(__file__).parent
LAYOUTS_DIG = BASE_DIR / "layouts" / "digital"
LAYOUTS_IMP = BASE_DIR / "layouts" / "impressa"
OUTPUT_DIR  = BASE_DIR / "saida"
DATA_FILE   = BASE_DIR / "numeracao.json"
CONFIG_FILE = BASE_DIR / "config.json"

for d in (LAYOUTS_DIG, LAYOUTS_IMP, OUTPUT_DIR):
    d.mkdir(parents=True, exist_ok=True)

# ── Pares de idiomas ───────────────────────────────────────────────────────
PARES = [
    "Português → Espanhol",
    "Espanhol → Português",
    "Português → Inglês",
    "Inglês → Português",
    "Inglês → Espanhol",
    "Espanhol → Inglês",
    "Português → Italiano",
    "Italiano → Português",
    "Português → Francês",
    "Francês → Português",
]

def chave(par):
    return par.replace(" ", "_").replace("→", "para")

# ══════════════════════════════════════════════════════════════════════════
#  CONFIG
# ══════════════════════════════════════════════════════════════════════════

def carregar_config():
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {
        "libreoffice_path": "",
        "tradutores": {
            "Valdir": {"pfx_path": "", "pfx_senha": "", "idiomas": ["Inglês", "Espanhol", "Francês"]},
            "Walter": {"pfx_path": "", "pfx_senha": "", "idiomas": ["Italiano"]},
        },
        "livros": {}
    }

def salvar_config(cfg):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

def get_libreoffice_path():
    cfg = carregar_config()
    if cfg.get("libreoffice_path") and Path(cfg["libreoffice_path"]).exists():
        return cfg["libreoffice_path"]
    candidatos = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        r"C:\LibreOffice\program\soffice.exe",
    ]
    for c in candidatos:
        if Path(c).exists():
            return c
    return "soffice"

# ══════════════════════════════════════════════════════════════════════════
#  NUMERAÇÃO
# ══════════════════════════════════════════════════════════════════════════

def carregar_numeracao():
    if DATA_FILE.exists():
        with open(DATA_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def salvar_numeracao(data):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def proximo_numero(par):
    return carregar_numeracao().get(par, 0) + 1

def confirmar_uso(par, qtd):
    data = carregar_numeracao()
    data[par] = data.get(par, 0) + qtd
    salvar_numeracao(data)


# Mapeamento de valores de livro atuais nos layouts (detectados automaticamente)
LIVROS_ATUAIS = {
    "Português_para_Francês":    {"texto": "Livro nº XXX",  "valor": "XXX"},
    "Inglês_para_Português":     {"texto": "Livro nº xxx",  "valor": "xxx"},
    "Italiano_para_Português":   {"texto": "Livro xx",      "valor": "xx"},
    "Português_para_Inglês":     {"texto": "Livro nº 194",  "valor": "194"},
    "Francês_para_Português":    {"texto": "Livro nº xxx",  "valor": "xxx"},
    "Italiano_para_Português_imp": {"texto": "Livro XX",    "valor": "XX"},
    "Português_para_Italiano":   {"texto": "Libro 27",      "valor": "27"},
    "Português_para_Espanhol":   {"texto": "Livro nº 137",  "valor": "137"},
    "Espanhol_para_Português":   {"texto": "Livro nº 139",  "valor": "139"},
    "Português_para_Italiano_imp": {"texto": "Libro 26",    "valor": "26"},
}

def livro_atual_para_par(par_chave):
    """Retorna o valor atual do livro para um par de idiomas."""
    return LIVROS_ATUAIS.get(par_chave, {}).get("valor", "")

# ══════════════════════════════════════════════════════════════════════════
#  SUBSTITUIÇÃO DE MARCADORES (runs fragmentados)
# ══════════════════════════════════════════════════════════════════════════

def inserir_campo_page(paragrafo, marcador):
    """Substitui [numero pagina] por campo PAGE de NUMPAGES (ex: 1 de 2)."""
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    import copy

    texto = "".join(r.text for r in paragrafo.runs)
    if marcador not in texto:
        return False

    partes = texto.split(marcador, 1)
    antes  = partes[0]
    depois = partes[1] if len(partes) > 1 else ""

    # Pega formatação do run do marcador para herdar
    rpr_base = None
    for r in paragrafo.runs:
        if marcador in r.text or "[numero" in r.text or "pagina]" in r.text:
            rpr_base = r._element.find(qn('w:rPr'))
            break
    if rpr_base is None and paragrafo.runs:
        rpr_base = paragrafo.runs[0]._element.find(qn('w:rPr'))

    def make_run(texto_val):
        r = OxmlElement('w:r')
        if rpr_base is not None:
            r.append(copy.deepcopy(rpr_base))
        t = OxmlElement('w:t')
        t.text = texto_val
        if texto_val.startswith(' ') or texto_val.endswith(' '):
            t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        r.append(t)
        return r

    def make_campo(instr, placeholder):
        fld = OxmlElement('w:fldSimple')
        fld.set(qn('w:instr'), instr)
        r = OxmlElement('w:r')
        if rpr_base is not None:
            r.append(copy.deepcopy(rpr_base))
        t = OxmlElement('w:t')
        t.text = placeholder
        r.append(t)
        fld.append(r)
        return fld

    # Limpa todos os runs
    for r in paragrafo.runs:
        r.text = ""
    if paragrafo.runs:
        paragrafo.runs[0].text = antes

    p_elem = paragrafo._element
    runs = p_elem.findall(qn('w:r'))
    ref = runs[-1] if runs else None

    # Insere: PAGE + " de " + NUMPAGES
    fld_page = make_campo(' PAGE ', '1')
    r_de     = make_run(' de ')
    fld_num  = make_campo(' NUMPAGES ', '1')

    if ref is not None:
        ref.addnext(fld_page)
        fld_page.addnext(r_de)
        r_de.addnext(fld_num)
    else:
        p_elem.append(fld_page)
        p_elem.append(r_de)
        p_elem.append(fld_num)

    # Texto depois do marcador
    if depois:
        r_dep = make_run(depois)
        fld_num.addnext(r_dep)

    return True


def substituir_runs(paragrafo, marcador, valor):
    """Substitui marcador no parágrafo mesmo que fragmentado entre runs."""
    # [numero pagina] usa campo PAGE automático do Word
    if marcador == "[numero pagina]":
        return inserir_campo_page(paragrafo, marcador)

    texto = "".join(r.text for r in paragrafo.runs)
    if marcador not in texto:
        return False
    novo = texto.replace(marcador, valor)
    if paragrafo.runs:
        paragrafo.runs[0].text = novo
        for r in paragrafo.runs[1:]:
            r.text = ""
    return True

def substituir_runs_header(section, marcador, valor):
    """Substitui marcador no cabeçalho mesmo que fragmentado entre runs, inclusive em tabelas."""
    # Parágrafos diretos do cabeçalho
    for p in section.header.paragraphs:
        if substituir_runs(p, marcador, valor):
            return True
    # Tabelas dentro do cabeçalho
    for tabela in section.header.tables:
        for row in tabela.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    if substituir_runs(p, marcador, valor):
                        return True
    return False

def inserir_conteudo_traducao(layout_doc, marcador, trad_doc):
    """
    Localiza o parágrafo com o marcador e substitui pelo conteúdo da tradução.
    """
    for i, p in enumerate(layout_doc.paragraphs):
        texto = "".join(r.text for r in p.runs)
        if marcador in texto:
            p_elem = p._element
            parent = p_elem.getparent()
            idx = list(parent).index(p_elem)
            parent.remove(p_elem)
            inseridos = 0
            for el in trad_doc.element.body:
                tag = el.tag.split("}")[-1] if "}" in el.tag else el.tag
                if tag in ("p", "tbl"):
                    parent.insert(idx + inseridos, copy.deepcopy(el))
                    inseridos += 1
            return True
    return False

def aplicar_layout(docx_trad: Path, docx_layout: Path, numero: int, destino: Path, num_livro: str = ""):
    from docx import Document

    layout = Document(str(docx_layout))
    trad   = Document(str(docx_trad))

    data_hoje = datetime.now().strftime("%d/%m/%Y")
    num_str   = str(numero).zfill(6)

    # Cabeçalho — numeração sequencial
    for section in layout.sections:
        substituir_runs_header(section, "[colocar aqui numeração sequencial]", num_str)
        substituir_runs_header(section, "[colocar aqui a mesma numeração do nome do arquivo]", num_str)

        # Substituição do número do livro via marcador [Livro]
        if num_livro:
            substituir_runs_header(section, "[Livro]", num_livro)
            # Substitui também em tabelas do cabeçalho
            for tabela in section.header.tables:
                for row in tabela.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            substituir_runs(p, "[Livro]", num_livro)

    # Corpo — substitui [Livro] se existir
    if num_livro:
        for p in layout.paragraphs:
            substituir_runs(p, "[Livro]", num_livro)

    # Corpo — primeiro insere conteúdo (altera estrutura), depois data
    inserir_conteudo_traducao(layout, "[colar texto aqui]", trad)

    # Após inserção recarrega parágrafos para substituir data
    for p in layout.paragraphs:
        substituir_runs(p, "[data de hoje]", data_hoje)

    layout.save(str(destino))

# ══════════════════════════════════════════════════════════════════════════
#  CONVERSÃO DOCX → PDF
# ══════════════════════════════════════════════════════════════════════════

def docx_para_pdf(docx_path: Path, pasta: Path) -> Path:
    import subprocess
    soffice = get_libreoffice_path()
    flags = 0x08000000 if os.name == "nt" else 0  # NO_WINDOW
    r = subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf",
         "--outdir", str(pasta), str(docx_path)],
        capture_output=True, text=True, timeout=120,
        creationflags=flags
    )
    pdf = pasta / (docx_path.stem + ".pdf")
    if not pdf.exists():
        raise RuntimeError(
            f"LibreOffice não gerou o PDF.\n"
            f"Caminho usado: {soffice}\n"
            f"Verifique em Configurações > Sistema o caminho do LibreOffice.\n"
            f"Detalhe: {r.stderr[:200]}"
        )
    return pdf

# ══════════════════════════════════════════════════════════════════════════
#  NUMERAÇÃO DE PÁGINAS NO PDF
# ══════════════════════════════════════════════════════════════════════════

def numerar_paginas_pdf(pdf_path: Path) -> Path:
    """
    Adiciona número de página no canto superior direito de cada página do PDF.
    Sobrescreve o arquivo original.
    """
    import io
    from pypdf import PdfReader, PdfWriter
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4

    reader = PdfReader(str(pdf_path))
    writer = PdfWriter()
    total  = len(reader.pages)

    for i, page in enumerate(reader.pages):
        # Pega dimensões reais da página
        w = float(page.mediabox.width)
        h = float(page.mediabox.height)

        # Cria overlay com o número no canto superior direito
        buf = io.BytesIO()
        c = canvas.Canvas(buf, pagesize=(w, h))
        c.setFont("Helvetica", 10)
        numero = str(i + 1)
        # Posição: 20pt da margem direita, 20pt do topo
        x = w - 30
        y = h - 20
        c.drawRightString(x, y, numero)
        c.save()
        buf.seek(0)

        from pypdf import PdfReader as _R
        overlay_page = _R(buf).pages[0]
        page.merge_page(overlay_page)
        writer.add_page(page)

    # Salva no mesmo arquivo
    tmp = pdf_path.with_suffix(".tmp.pdf")
    with open(tmp, "wb") as f:
        writer.write(f)
    tmp.replace(pdf_path)
    return pdf_path

# ══════════════════════════════════════════════════════════════════════════
#  ASSINATURA DIGITAL PDF
# ══════════════════════════════════════════════════════════════════════════


def cert_para_par(par):
    """Retorna (pfx_path, pfx_senha, nome_tradutor) para o par de idiomas."""
    cfg = carregar_config()
    tradutores = cfg.get("tradutores", {})
    for nome, dados in tradutores.items():
        for idioma in dados.get("idiomas", []):
            if idioma.lower() in par.lower():
                return dados.get("pfx_path", ""), dados.get("pfx_senha", ""), nome
    # fallback: primeiro tradutor disponível
    for nome, dados in tradutores.items():
        if dados.get("pfx_path"):
            return dados.get("pfx_path", ""), dados.get("pfx_senha", ""), nome
    return "", "", ""

def assinar_pdf(pdf_path: Path, pfx_path: Path, pfx_senha: str) -> Path:
    """
    Assina digitalmente o PDF usando pyHanko diretamente.
    Assinatura PKCS#7 visível no rodapé da última página, canto inferior direito.
    Não depende do Adobe Acrobat.
    """
    import asyncio
    from pyhanko.sign import signers
    from pyhanko.sign.fields import SigFieldSpec
    from pyhanko.sign import fields as sig_fields
    from pyhanko.pdf_utils.incremental_writer import IncrementalPdfFileWriter
    from pyhanko.pdf_utils.reader import PdfFileReader
    from pyhanko.sign.signers.pdf_signer import PdfSignatureMetadata
    from cryptography import x509
    from cryptography.hazmat.primitives.serialization import pkcs12

    senha_b = pfx_senha.encode("utf-8") if pfx_senha else None

    # Obtém nome do certificado
    try:
        with open(pfx_path, "rb") as f:
            pfx_data = f.read()
        _, cert, _ = pkcs12.load_key_and_certificates(pfx_data, senha_b)
        nome_cn = cert.subject.get_attributes_for_oid(x509.NameOID.COMMON_NAME)[0].value
    except Exception:
        nome_cn = "Tradutor Juramentado"

    signer = signers.SimpleSigner.load_pkcs12(
        pfx_file=str(pfx_path),
        passphrase=senha_b,
    )

    pdf_assinado = pdf_path.parent / (pdf_path.stem + "_ASSINADO.pdf")
    temp_pdf     = pdf_path.parent / ("_tmp_" + pdf_path.name)
    temp_pdf2    = pdf_path.parent / ("_tmp2_" + pdf_path.name)

    # Descobre número da última página via pypdf
    from pypdf import PdfReader as _PdfReader, PdfWriter as _PdfWriter
    with open(pdf_path, "rb") as f:
        _r = _PdfReader(f)
        num_paginas = len(_r.pages)
    ultima_pagina = num_paginas - 1

    BOX = (330, 15, 580, 95)  # rodapé direito — A4 = 595x842 pts

    # ── Passo 1: injeta aparência de texto limpo no PDF (sem ícone) ────
    import io
    from reportlab.pdfgen import canvas as _canvas
    from reportlab.lib.colors import white, black, HexColor
    from pypdf import PdfReader as _R2, PdfWriter as _W2

    bx0, by0, bx1, by1 = BOX
    bw, bh = bx1 - bx0, by1 - by0
    pw = float(_PdfReader(str(pdf_path)).pages[ultima_pagina].mediabox.width)
    ph = float(_PdfReader(str(pdf_path)).pages[ultima_pagina].mediabox.height)
    data_str = datetime.now().strftime("%d/%m/%Y %H:%M")
    linhas = [
        "Assinado digitalmente por:",
        nome_cn,
        "Tradução Juramentada",
        f"Data: {data_str}",
    ]

    buf = io.BytesIO()
    c = _canvas.Canvas(buf, pagesize=(pw, ph))
    c.setFillColor(white)
    c.rect(bx0, by0, bw, bh, fill=1, stroke=0)
    c.setStrokeColor(HexColor("#444444"))
    c.setLineWidth(0.5)
    c.rect(bx0, by0, bw, bh, fill=0, stroke=1)
    c.setFillColor(black)
    y = by0 + bh - 13
    for linha in linhas:
        c.setFont("Helvetica-Bold" if linha == nome_cn else "Helvetica", 7.5)
        c.drawString(bx0 + 5, y, linha)
        y -= 11
    c.save()
    buf.seek(0)

    reader_orig = _R2(str(pdf_path))
    writer_pre  = _W2()
    overlay_pg  = _R2(buf).pages[0]
    for i, pg in enumerate(reader_orig.pages):
        if i == ultima_pagina:
            pg.merge_page(overlay_pg)
        writer_pre.add_page(pg)
    with open(temp_pdf2, "wb") as f2:
        writer_pre.write(f2)

    # ── Passo 2: adiciona campo de assinatura INVISÍVEL (box 0,0,0,0) ──
    # pyHanko não desenha nada — aparência fica só com nosso texto
    sig_field_spec = SigFieldSpec(
        sig_field_name="Assinatura",
        on_page=ultima_pagina,
        box=(0, 0, 0, 0),
    )
    with open(temp_pdf2, "rb") as inf:
        w1 = IncrementalPdfFileWriter(inf)
        sig_fields.append_signature_field(w1, sig_field_spec)
        with open(temp_pdf, "wb") as tmp:
            w1.write(tmp)

    # ── Passo 3: assina digitalmente ───────────────────────────────────
    meta = PdfSignatureMetadata(
        field_name="Assinatura",
        reason="Traducao Juramentada",
        location="Sao Paulo, SP, Brasil",
        name=nome_cn,
    )
    with open(temp_pdf, "rb") as inf:
        w2 = IncrementalPdfFileWriter(inf)
        with open(pdf_assinado, "wb") as outf:
            signers.sign_pdf(w2, signature_meta=meta, signer=signer, output=outf)

    pdf_path.unlink(missing_ok=True)
    temp_pdf.unlink(missing_ok=True)
    temp_pdf2.unlink(missing_ok=True)

    # Log
    log = pdf_assinado.parent / "log_assinaturas.txt"
    with open(log, "a", encoding="utf-8") as f:
        f.write(
            f"{datetime.now().isoformat()} | {pdf_assinado.name} | Cert: {nome_cn}\n"
        )
    return pdf_assinado
# ══════════════════════════════════════════════════════════════════════════
#  JANELA DE CONFIGURAÇÕES
# ══════════════════════════════════════════════════════════════════════════

class JanelaConfig(tk.Toplevel):
    def __init__(self, master):
        super().__init__(master)
        self.title("⚙  Configurações — Admin")
        self.geometry("760x640")
        self.resizable(False, False)
        self.configure(bg="#f0f4f8")
        self.grab_set()
        self.cfg = carregar_config()
        self._build()

    def _build(self):
        tk.Label(self, text="⚙  Configurações",
                 font=("Segoe UI", 14, "bold"),
                 bg="#1a3a5c", fg="white", pady=10).pack(fill="x")

        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=16, pady=12)

        f1 = tk.Frame(nb, bg="#f0f4f8"); nb.add(f1, text="  Layouts por Idioma  ")
        self._aba_layouts(f1)

        f2 = tk.Frame(nb, bg="#f0f4f8"); nb.add(f2, text="  Certificado Digital  ")
        self._aba_certificado(f2)

        f3 = tk.Frame(nb, bg="#f0f4f8"); nb.add(f3, text="  Sistema  ")
        self._aba_sistema(f3)

        tk.Button(self, text="💾  Salvar Configurações",
                  font=("Segoe UI", 11, "bold"),
                  bg="#16a34a", fg="white", relief="flat",
                  cursor="hand2", pady=8, command=self._salvar
                  ).pack(fill="x", padx=16, pady=(0, 12))

    # ── Layouts ────────────────────────────────────────────────────────────
    def _aba_layouts(self, parent):
        tk.Label(parent,
                 text="Associe um layout (.docx) para cada par de idiomas.",
                 font=("Segoe UI", 9), bg="#f0f4f8", fg="#374151"
                 ).pack(anchor="w", padx=12, pady=(10, 6))

        cab = tk.Frame(parent, bg="#1a3a5c"); cab.pack(fill="x", padx=12)
        for txt, w in [("Par de Idiomas", 26), ("Layout Digital", 17), ("Layout Impressa", 17)]:
            tk.Label(cab, text=txt, font=("Segoe UI", 9, "bold"),
                     bg="#1a3a5c", fg="white", width=w,
                     anchor="w", padx=6, pady=4).pack(side="left")

        canvas = tk.Canvas(parent, bg="#f0f4f8", highlightthickness=0, height=390)
        scroll = ttk.Scrollbar(parent, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scroll.set)
        canvas.pack(side="left", fill="both", expand=True, padx=(12, 0), pady=4)
        scroll.pack(side="right", fill="y", pady=4, padx=(0, 12))

        fl = tk.Frame(canvas, bg="#f0f4f8")
        canvas.create_window((0, 0), window=fl, anchor="nw")
        fl.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))

        self.vars_dig = {}; self.vars_imp = {}

        for i, par in enumerate(PARES):
            k = chave(par)
            bg = "#ffffff" if i % 2 == 0 else "#e8f0fe"
            ln = tk.Frame(fl, bg=bg); ln.pack(fill="x")
            tk.Label(ln, text=par, font=("Segoe UI", 9),
                     bg=bg, width=26, anchor="w", padx=6, pady=5).pack(side="left")

            vd = tk.StringVar(value=self._nome(k, "digital")); self.vars_dig[k] = vd
            tk.Entry(ln, textvariable=vd, font=("Segoe UI", 8),
                     width=17, state="readonly", relief="solid").pack(side="left", padx=(0, 2))
            tk.Button(ln, text="📂", font=("Segoe UI", 9), bg="#2563eb", fg="white",
                      relief="flat", cursor="hand2", padx=3,
                      command=lambda k=k, v=vd: self._pick(k, "digital", v)
                      ).pack(side="left", padx=(0, 8))

            vi = tk.StringVar(value=self._nome(k, "impressa")); self.vars_imp[k] = vi
            tk.Entry(ln, textvariable=vi, font=("Segoe UI", 8),
                     width=17, state="readonly", relief="solid").pack(side="left", padx=(0, 2))
            tk.Button(ln, text="📂", font=("Segoe UI", 9), bg="#7c3aed", fg="white",
                      relief="flat", cursor="hand2", padx=3,
                      command=lambda k=k, v=vi: self._pick(k, "impressa", v)
                      ).pack(side="left")

    def _nome(self, k, tipo):
        p = LAYOUTS_DIG if tipo == "digital" else LAYOUTS_IMP
        a = p / f"{k}.docx"
        return a.name if a.exists() else "— não definido —"

    def _pick(self, k, tipo, var):
        a = filedialog.askopenfilename(
            title=f"Layout {tipo} — {k}",
            filetypes=[("Word Documents", "*.docx")]
        )
        if a:
            p = LAYOUTS_DIG if tipo == "digital" else LAYOUTS_IMP
            dst = p / f"{k}.docx"
            shutil.copy(a, dst)
            var.set(dst.name)

    # ── Certificados por Tradutor ──────────────────────────────────────────
    def _aba_certificado(self, parent):
        nb2 = ttk.Notebook(parent)
        nb2.pack(fill="both", expand=True, padx=8, pady=8)

        self.vars_trad = {}
        cores = {"Valdir": "#2563eb", "Walter": "#7c3aed"}

        for nome in ["Valdir", "Walter"]:
            aba = tk.Frame(nb2, bg="#f0f4f8")
            nb2.add(aba, text=f"  {nome}  ")
            dados = self.cfg.get("tradutores", {}).get(nome, {})

            tk.Label(aba,
                     text=f"Certificado A1 do tradutor {nome}. Configure uma única vez. O app seleciona automaticamente pelo idioma.",
                     font=("Segoe UI", 9), bg="#f0f4f8", fg="#374151",
                     justify="left").pack(anchor="w", padx=12, pady=(12, 8))

            f = tk.Frame(aba, bg="#f0f4f8"); f.pack(fill="x", padx=12)
            cor = cores.get(nome, "#2563eb")

            tk.Label(f, text="Arquivo .pfx / .p12:",
                     font=("Segoe UI", 10, "bold"), bg="#f0f4f8"
                     ).grid(row=0, column=0, sticky="w", pady=(0, 4))
            var_pfx = tk.StringVar(value=dados.get("pfx_path", ""))
            tk.Entry(f, textvariable=var_pfx, font=("Segoe UI", 9),
                     width=46, state="readonly", relief="solid"
                     ).grid(row=1, column=0, sticky="ew")
            tk.Button(f, text="Procurar", font=("Segoe UI", 9),
                      bg=cor, fg="white", relief="flat", cursor="hand2", padx=8,
                      command=lambda v=var_pfx, n=nome: self._pick_pfx_trad(v, n)
                      ).grid(row=1, column=1, padx=(6, 0))

            tk.Label(f, text="Senha do certificado:",
                     font=("Segoe UI", 10, "bold"), bg="#f0f4f8"
                     ).grid(row=2, column=0, sticky="w", pady=(12, 4))
            var_senha = tk.StringVar(value=dados.get("pfx_senha", ""))
            sf = tk.Frame(f, bg="#f0f4f8")
            sf.grid(row=3, column=0, columnspan=2, sticky="w")
            entry = tk.Entry(sf, textvariable=var_senha, show="●",
                             font=("Segoe UI", 11), width=28, relief="solid")
            entry.pack(side="left")
            var_show = tk.BooleanVar()
            tk.Checkbutton(sf, text="Mostrar", variable=var_show,
                           bg="#f0f4f8", font=("Segoe UI", 9), cursor="hand2",
                           command=lambda e=entry, v=var_show: e.configure(
                               show="" if v.get() else "●")
                           ).pack(side="left", padx=(10, 0))

            # Idiomas associados
            idiomas_atuais = dados.get("idiomas", [])
            tk.Label(f, text="Idiomas associados (automático):",
                     font=("Segoe UI", 9, "bold"), bg="#f0f4f8"
                     ).grid(row=4, column=0, sticky="w", pady=(12, 2))
            tk.Label(f, text=", ".join(idiomas_atuais) if idiomas_atuais else "Nenhum",
                     font=("Segoe UI", 9, "italic"), bg="#f0f4f8", fg="#374151"
                     ).grid(row=5, column=0, columnspan=2, sticky="w")

            tk.Label(f, text="🔒  Senha armazenada localmente neste computador.",
                     font=("Segoe UI", 8), bg="#f0f4f8", fg="#6b7280"
                     ).grid(row=6, column=0, columnspan=2, sticky="w", pady=(10, 0))

            self.vars_trad[nome] = {"pfx": var_pfx, "senha": var_senha}

    def _pick_pfx_trad(self, var, nome):
        a = filedialog.askopenfilename(
            title=f"Certificado digital — {nome}",
            filetypes=[("PFX/P12", "*.pfx *.p12"), ("Todos", "*.*")]
        )
        if a: var.set(a)

    # ── Sistema ────────────────────────────────────────────────────────────
    def _aba_sistema(self, parent):
        tk.Label(parent, text="Configurações do sistema.",
                 font=("Segoe UI", 9), bg="#f0f4f8", fg="#374151"
                 ).pack(anchor="w", padx=12, pady=(14, 8))

        f = tk.Frame(parent, bg="#f0f4f8"); f.pack(fill="x", padx=12)
        tk.Label(f, text="Caminho do LibreOffice (soffice.exe):",
                 font=("Segoe UI", 10, "bold"), bg="#f0f4f8"
                 ).grid(row=0, column=0, sticky="w", pady=(0, 4))
        self.var_lo = tk.StringVar(value=self.cfg.get("libreoffice_path", ""))
        tk.Entry(f, textvariable=self.var_lo, font=("Segoe UI", 9),
                 width=50, state="readonly", relief="solid"
                 ).grid(row=1, column=0, sticky="ew")
        tk.Button(f, text="Procurar", font=("Segoe UI", 9),
                  bg="#2563eb", fg="white", relief="flat", cursor="hand2", padx=8,
                  command=self._pick_lo).grid(row=1, column=1, padx=(6, 0))
        tk.Label(f, text="Normalmente em: C:\\Program Files\\LibreOffice\\program\\soffice.exe",
                 font=("Segoe UI", 8), bg="#f0f4f8", fg="#6b7280"
                 ).grid(row=2, column=0, columnspan=2, sticky="w")
        tk.Button(f, text="🔍  Detectar automaticamente",
                  font=("Segoe UI", 9), bg="#374151", fg="white",
                  relief="flat", cursor="hand2", padx=10, pady=4,
                  command=self._detectar_lo
                  ).grid(row=3, column=0, sticky="w", pady=(12, 0))

    def _pick_lo(self):
        a = filedialog.askopenfilename(
            title="Localizar soffice.exe",
            filetypes=[("Executável", "*.exe"), ("Todos", "*.*")]
        )
        if a: self.var_lo.set(a)

    def _detectar_lo(self):
        for c in [r"C:\Program Files\LibreOffice\program\soffice.exe",
                  r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"]:
            if Path(c).exists():
                self.var_lo.set(c)
                messagebox.showinfo("Encontrado!", f"LibreOffice encontrado em:\n{c}")
                return
        messagebox.showwarning("Não encontrado",
                               "Use 'Procurar' para localizar o soffice.exe manualmente.")

    # ── Salvar ─────────────────────────────────────────────────────────────
    def _salvar(self):
        self.cfg["libreoffice_path"] = self.var_lo.get()
        if "tradutores" not in self.cfg:
            self.cfg["tradutores"] = {}
        for nome, vars_ in self.vars_trad.items():
            if nome not in self.cfg["tradutores"]:
                self.cfg["tradutores"][nome] = {}
            self.cfg["tradutores"][nome]["pfx_path"] = vars_["pfx"].get()
            self.cfg["tradutores"][nome]["pfx_senha"] = vars_["senha"].get()
            # Mantém idiomas existentes
            if "idiomas" not in self.cfg["tradutores"][nome]:
                defaults = {"Valdir": ["Inglês", "Espanhol", "Francês"], "Walter": ["Italiano"]}
                self.cfg["tradutores"][nome]["idiomas"] = defaults.get(nome, [])
        salvar_config(self.cfg)
        messagebox.showinfo("Salvo", "Configurações salvas com sucesso!")
        self.master._carregar_config()
        self.destroy()

# ══════════════════════════════════════════════════════════════════════════
#  JANELA PRINCIPAL
# ══════════════════════════════════════════════════════════════════════════

COR_H = "#1a3a5c"; COR_BG = "#f0f4f8"
COR_D = "#2563eb"; COR_I  = "#7c3aed"; COR_OK = "#16a34a"

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Automatizador de Traduções Juramentadas")
        self.geometry("720x660")
        self.resizable(False, False)
        self.configure(bg=COR_BG)
        self._build_ui()
        self._carregar_config()
        self._atualizar_numero()

    def _build_ui(self):
        hdr = tk.Frame(self, bg=COR_H); hdr.pack(fill="x")
        tk.Label(hdr, text="⚖  Traduções Juramentadas",
                 font=("Segoe UI", 15, "bold"), bg=COR_H, fg="white", pady=12
                 ).pack(side="left", padx=18)
        tk.Button(hdr, text="⚙  Configurações",
                  font=("Segoe UI", 9), bg="#2d5a8e", fg="white",
                  relief="flat", cursor="hand2", padx=10, pady=6,
                  command=lambda: JanelaConfig(self)
                  ).pack(side="right", padx=14, pady=10)

        f = tk.Frame(self, bg=COR_BG, padx=28, pady=14)
        f.pack(fill="both", expand=True)

        # 1. Tipo
        self._sec(f, "1. Tipo de Tradução", 0)
        tf = tk.Frame(f, bg=COR_BG)
        tf.grid(row=1, column=0, columnspan=3, sticky="w", pady=(0, 10))
        self.var_tipo = tk.StringVar(value="digital")
        tk.Radiobutton(tf, text="  🔏  Digital  (PDF + Assinatura)",
                       variable=self.var_tipo, value="digital",
                       font=("Segoe UI", 10), bg=COR_BG, fg=COR_D,
                       activebackground=COR_BG, selectcolor=COR_BG,
                       cursor="hand2", command=self._on_tipo
                       ).pack(side="left", padx=(0, 20))
        tk.Radiobutton(tf, text="  🖨  Impressa  (apenas Word)",
                       variable=self.var_tipo, value="impressa",
                       font=("Segoe UI", 10), bg=COR_BG, fg=COR_I,
                       activebackground=COR_BG, selectcolor=COR_BG,
                       cursor="hand2", command=self._on_tipo
                       ).pack(side="left")

        # 2. Par de idiomas
        self._sec(f, "2. Par de Idiomas", 2)
        self.var_par = tk.StringVar(value=PARES[0])
        cb = ttk.Combobox(f, textvariable=self.var_par, values=PARES,
                          state="readonly", width=36, font=("Segoe UI", 11))
        cb.grid(row=3, column=0, columnspan=2, sticky="w", pady=(0, 2))
        cb.bind("<<ComboboxSelected>>", self._on_par)
        self.var_ls = tk.StringVar()
        self.lbl_ls = tk.Label(f, textvariable=self.var_ls,
                               font=("Segoe UI", 8, "italic"), bg=COR_BG)
        self.lbl_ls.grid(row=4, column=0, columnspan=3, sticky="w", pady=(0, 8))

        # 3. Referência + número
        self._sec(f, "3. Referência e Numeração dos Arquivos", 5)
        # Linha 1: Referência + Próximo Nº
        rf = tk.Frame(f, bg=COR_BG)
        rf.grid(row=6, column=0, columnspan=3, sticky="w", pady=(0, 2))
        tk.Label(rf, text="Referência:", font=("Segoe UI", 9), bg=COR_BG).pack(side="left")
        self.var_ref = tk.StringVar()
        tk.Entry(rf, textvariable=self.var_ref, font=("Segoe UI", 10),
                 width=18, relief="solid").pack(side="left", padx=(6, 14))
        tk.Label(rf, text="Próximo Nº:", font=("Segoe UI", 9), bg=COR_BG).pack(side="left")
        self.var_numero = tk.StringVar()
        tk.Label(rf, textvariable=self.var_numero,
                 font=("Segoe UI", 11, "bold"), bg="#e8f0fe", fg=COR_H,
                 width=10, padx=6, pady=3).pack(side="left", padx=(6, 4))
        tk.Button(rf, text="✏", font=("Segoe UI", 9), bg="#d0dff0",
                  relief="flat", cursor="hand2",
                  command=self._ajustar_numero).pack(side="left")

        # Linha 2: Nº do Livro
        lf = tk.Frame(f, bg=COR_BG)
        lf.grid(row=7, column=0, columnspan=3, sticky="w", pady=(4, 2))
        tk.Label(lf, text="Nº do Livro:", font=("Segoe UI", 9), bg=COR_BG).pack(side="left")
        self.var_livro = tk.StringVar()
        tk.Entry(lf, textvariable=self.var_livro,
                 font=("Segoe UI", 10), width=10, relief="solid"
                 ).pack(side="left", padx=(6, 10))
        tk.Label(lf, text="(substitui o marcador [Livro] no layout)",
                 font=("Segoe UI", 8, "italic"), bg=COR_BG, fg="#6b7280"
                 ).pack(side="left")

        tk.Label(f, text='Ex: Referência "REF 12324" → gera REF 12324_1, REF 12324_2, REF 12324_3',
                 font=("Segoe UI", 8, "italic"), bg=COR_BG, fg="#6b7280"
                 ).grid(row=8, column=0, columnspan=3, sticky="w", pady=(0, 8))

        # 4. Arquivos
        self._sec(f, "4. Arquivos de Tradução (.docx)", 8)
        self.lista = tk.Listbox(f, height=5, font=("Segoe UI", 9),
                                bg="white", selectmode="extended",
                                relief="solid", bd=1)
        self.lista.grid(row=10, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        bf = tk.Frame(f, bg=COR_BG); bf.grid(row=10, column=2, sticky="n", padx=(8, 0))
        tk.Button(bf, text="+ Adicionar", font=("Segoe UI", 9),
                  bg=COR_D, fg="white", relief="flat", cursor="hand2",
                  padx=10, pady=4, command=self._add).pack(fill="x", pady=(0, 4))
        tk.Button(bf, text="✕ Remover", font=("Segoe UI", 9),
                  bg="#dc2626", fg="white", relief="flat", cursor="hand2",
                  padx=10, pady=4, command=self._rem).pack(fill="x")

        # Processar
        self.btn_proc = tk.Button(
            f, text="▶  PROCESSAR TRADUÇÕES",
            font=("Segoe UI", 12, "bold"), bg=COR_OK, fg="white",
            activebackground="#15803d", relief="flat", cursor="hand2",
            pady=10, command=self._iniciar)
        self.btn_proc.grid(row=11, column=0, columnspan=3, sticky="ew", pady=(12, 6))

        self.var_status = tk.StringVar(value="Aguardando...")
        tk.Label(f, textvariable=self.var_status,
                 font=("Segoe UI", 9), bg=COR_BG, fg="#374151", anchor="w"
                 ).grid(row=12, column=0, columnspan=3, sticky="ew")
        self.progress = ttk.Progressbar(f, mode="determinate", length=580)
        self.progress.grid(row=13, column=0, columnspan=3, sticky="ew", pady=(4, 0))

        f.columnconfigure(0, weight=1); f.columnconfigure(1, weight=1)

    def _sec(self, p, t, r):
        tk.Label(p, text=t, font=("Segoe UI", 10, "bold"),
                 bg=COR_BG, fg=COR_H
                 ).grid(row=r, column=0, columnspan=3, sticky="w", pady=(8, 2))

    def _carregar_config(self):
        self._on_par()

    def _on_tipo(self): self._on_par()

    def _on_par(self, *_):
        self._atualizar_numero()
        par  = self.var_par.get()
        k    = chave(par)
        tipo = self.var_tipo.get()
        pasta = LAYOUTS_DIG if tipo == "digital" else LAYOUTS_IMP
        arq = pasta / f"{k}.docx"

        layout_ok = arq.exists()
        _, _, tradutor = cert_para_par(par)

        if layout_ok:
            msg = f"✅  Layout encontrado: {arq.name}"
            if tipo == "digital" and tradutor:
                msg += f"   |   🔏 Certificado: {tradutor}"
            self.var_ls.set(msg)
            self.lbl_ls.configure(fg="#16a34a")
        else:
            self.var_ls.set("⚠  Layout não configurado. Acesse Configurações.")
            self.lbl_ls.configure(fg="#b45309")

    def _atualizar_numero(self, *_):
        self.var_numero.set(f"  {str(proximo_numero(self.var_par.get())).zfill(6)}  ")

    def _ajustar_numero(self):
        win = tk.Toplevel(self); win.title("Ajustar Número")
        win.geometry("300x130"); win.resizable(False, False); win.grab_set()
        tk.Label(win, text="Informe o número inicial:",
                 font=("Segoe UI", 10)).pack(pady=(18, 4))
        var = tk.StringVar(value=str(proximo_numero(self.var_par.get())))
        e = tk.Entry(win, textvariable=var, font=("Segoe UI", 11),
                     width=12, justify="center")
        e.pack(); e.select_range(0, "end"); e.focus()
        def ok():
            try:
                v = int(var.get())
                data = carregar_numeracao()
                data[self.var_par.get()] = v - 1
                salvar_numeracao(data); self._atualizar_numero(); win.destroy()
            except ValueError:
                messagebox.showerror("Erro", "Digite um número válido.")
        tk.Button(win, text="Confirmar", bg=COR_OK, fg="white",
                  font=("Segoe UI", 10), relief="flat", padx=12, pady=4,
                  command=ok).pack(pady=10)

    def _add(self):
        for a in filedialog.askopenfilenames(
                title="Selecionar traduções",
                filetypes=[("Word Documents", "*.docx")]):
            if a not in self.lista.get(0, "end"):
                self.lista.insert("end", a)

    def _rem(self):
        for i in reversed(self.lista.curselection()):
            self.lista.delete(i)

    def _iniciar(self):
        erros = []
        if not list(self.lista.get(0, "end")):
            erros.append("Adicione pelo menos um arquivo de tradução.")
        if not self.var_ref.get().strip():
            erros.append("Preencha o campo de Referência (ex: REF 12324).")
        k = chave(self.var_par.get())
        pasta = LAYOUTS_DIG if self.var_tipo.get() == "digital" else LAYOUTS_IMP
        if not (pasta / f"{k}.docx").exists():
            erros.append("Layout não configurado. Acesse Configurações.")
        if self.var_tipo.get() == "digital":
            pfx, senha, trad = cert_para_par(self.var_par.get())
            if not pfx or not Path(pfx).exists():
                erros.append("Certificado digital não configurado para este idioma.\nAcesse Configurações.")
            if not senha:
                erros.append("Senha do certificado não configurada.\nAcesse Configurações.")
        if erros:
            messagebox.showerror("Atenção", "\n\n".join(erros)); return
        self.btn_proc.config(state="disabled")
        threading.Thread(target=self._processar, daemon=True).start()

    def _processar(self):
        trad_list  = list(self.lista.get(0, "end"))
        par        = self.var_par.get()
        tipo       = self.var_tipo.get()
        is_dig     = tipo == "digital"
        ref        = self.var_ref.get().strip()
        k          = chave(par)
        layout_arq = (LAYOUTS_DIG if is_dig else LAYOUTS_IMP) / f"{k}.docx"
        if is_dig:
            pfx_str, pfx_senha, nome_trad = cert_para_par(par)
            pfx_path = Path(pfx_str) if pfx_str else None
        else:
            pfx_path = None
            pfx_senha = ""
            nome_trad = ""
        num_ini    = proximo_numero(par)
        total      = len(trad_list)
        sucesso    = 0; falhas = []

        pasta_saida = OUTPUT_DIR / f"{ref.replace(' ','_')}_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        pasta_saida.mkdir(parents=True, exist_ok=True)
        self.progress.configure(maximum=total, value=0)

        for i, trad_str in enumerate(trad_list):
            trad_path = Path(trad_str)
            numero    = num_ini + i
            nome      = f"{ref}_{i + 1}"
            self._status(f"Processando {i+1}/{total}: {trad_path.name}")
            try:
                docx_out = pasta_saida / f"{nome}.docx"
                num_livro = self.var_livro.get().strip()
                aplicar_layout(trad_path, layout_arq, numero, docx_out, num_livro)
                if is_dig:
                    self._status(f"Convertendo PDF: {nome}")
                    pdf = docx_para_pdf(docx_out, pasta_saida)
                    pdf_ren = pasta_saida / f"{nome}.pdf"
                    if pdf != pdf_ren: pdf.rename(pdf_ren); pdf = pdf_ren
                    self._status(f"Numerando páginas: {nome}")
                    numerar_paginas_pdf(pdf_ren)
                    self._status(f"Assinando: {nome}")
                    assinar_pdf(pdf_ren, pfx_path, pfx_senha)
                else:
                    # Impressa: gera PDF sem assinatura mas com numeração de páginas
                    self._status(f"Convertendo PDF: {nome}")
                    pdf = docx_para_pdf(docx_out, pasta_saida)
                    pdf_ren = pasta_saida / f"{nome}.pdf"
                    if pdf != pdf_ren: pdf.rename(pdf_ren); pdf = pdf_ren
                    self._status(f"Numerando páginas: {nome}")
                    numerar_paginas_pdf(pdf_ren)
                sucesso += 1
            except Exception as e:
                falhas.append(f"{nome}: {e}")
            self.after(0, lambda v=i+1: self.progress.configure(value=v))

        confirmar_uso(par, sucesso)
        self.after(0, self._atualizar_numero)
        fmt = "PDF assinado + Word" if is_dig else "PDF + Word (impressa)"
        msg = f"✅ {sucesso}/{total} tradução(ões) processada(s)!\nFormato: {fmt}\n\nSalvas em:\n{pasta_saida}"
        if falhas: msg += "\n\n⚠ Falhas:\n" + "\n".join(falhas)
        self.after(0, lambda: self._finalizar(msg, str(pasta_saida)))

    def _finalizar(self, msg, pasta):
        self.btn_proc.config(state="normal")
        self.progress["value"] = 0
        self._status("Concluído!")
        messagebox.showinfo("Processamento Concluído", msg)
        if os.name == "nt": os.startfile(pasta)

    def _status(self, t):
        self.after(0, lambda: self.var_status.set(t))

# ══════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = App()
    app.mainloop()
