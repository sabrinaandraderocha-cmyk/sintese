import re
from io import BytesIO
from datetime import date

import pandas as pd
import streamlit as st
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.enum.shapes import MSO_SHAPE

# =========================
# Temas / Cores (MELHORIA 1)
# =========================
THEMES = {
    "Síntese (Padrão)": {
        "azul": RGBColor(0x1E, 0x2A, 0x78),       # #1E2A78
        "dourado": RGBColor(0xC9, 0xA2, 0x27),    # #C9A227
        "cinza": RGBColor(0x6B, 0x72, 0x80),      # #6B7280
        "cinza_claro": RGBColor(0xD1, 0xD5, 0xDB),# #D1D5DB
        "preto": RGBColor(0x11, 0x12, 0x18),      # #111218
    },
    "Corporativo (Sóbrio)": {
        "azul": RGBColor(0x2C, 0x3E, 0x50),       # Dark Slate
        "dourado": RGBColor(0xE6, 0x7E, 0x22),    # Laranja Queimado
        "cinza": RGBColor(0x7F, 0x8C, 0x8D),
        "cinza_claro": RGBColor(0xBD, 0xC3, 0xC7),
        "preto": RGBColor(0x2C, 0x3E, 0x50),
    },
    "Moderno (Contraste)": {
        "azul": RGBColor(0x00, 0x00, 0x00),       # Preto absoluto para títulos
        "dourado": RGBColor(0x00, 0xAD, 0xB5),    # Teal (Ciano) de destaque
        "cinza": RGBColor(0x59, 0x59, 0x59),
        "cinza_claro": RGBColor(0xE0, 0xE0, 0xE0),
        "preto": RGBColor(0x22, 0x28, 0x31),
    }
}

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
FONT_TITLE = "Calibri"
FONT_BODY = "Calibri"

# =========================
# Texto: normalização e síntese
# =========================
def normalize_ws(text: str) -> str:
    text = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text).strip()
    return text

def is_heading_line(line: str) -> bool:
    l = line.strip()
    if not l:
        return False
    if len(l) <= 60 and (l.isupper() or l.endswith(":")):
        return True
    if re.match(r"^\d+[\)\.\-]\s+\S+", l) and len(l) <= 70:
        return True
    return False

def split_blocks(text: str) -> list[str]:
    text = normalize_ws(text)
    if not text:
        return []
    return [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]

def sentence_chunks(paragraph: str) -> list[str]:
    p = paragraph.strip()
    if not p:
        return []
    chunks = re.split(r"(?<=[\.\!\?])\s+|;\s+", p)
    return [c.strip(" -•\t") for c in chunks if c.strip()]

# MELHORIA 3: Smart Word Clamping (Tenta cortar na pontuação)
def clamp_words(s: str, max_words: int) -> str:
    words = s.split()
    if len(words) <= max_words:
        return s.strip()
    
    target = words[:max_words]
    # Procura pontuação nas 4 últimas palavras antes do corte para não quebrar no meio do pensamento
    for i in range(1, 5):
        if len(target) >= i:
            if target[-i].endswith(('.', ',', ';', ':')):
                return " ".join(target[:-i+1]).rstrip(":,;") + "…"
                
    return " ".join(target).rstrip(",;:.") + "…"

def to_bullets(text: str, max_bullets: int = 5, max_words: int = 12) -> list[str]:
    lines = [l.strip() for l in (text or "").split("\n") if l.strip()]
    raw = []
    for l in lines:
        if re.match(r"^(\-|\•|\*|\d+[\)\.\-])\s+", l):
            raw.append(re.sub(r"^(\-|\•|\*|\d+[\)\.\-])\s+", "", l).strip())
        else:
            raw.extend(sentence_chunks(l))

    bullets = []
    seen = set()
    for item in raw:
        item = clamp_words(item, max_words=max_words)
        k = item.lower()
        if len(item) >= 3 and k not in seen:
            seen.add(k)
            bullets.append(item)
    return bullets[:max_bullets]

def clean_title(line: str) -> str:
    t = re.sub(r"^\d+[\)\.\-]\s+", "", line.strip()).rstrip(":—- ").strip()
    if t.isupper() and len(t) <= 45:
        return t.title()
    return t

def suggest_title_from_text(text: str, fallback: str) -> str:
    t = re.sub(r"\s+", " ", (text or "").strip())
    if not t: return fallback
    return clamp_words(re.sub(r"[;:,\.\!\?]+$", "", t), 9)

def _base_title(t: str) -> str:
    return re.sub(r"\s*—\s*continuação(\s+\d+)?\s*$", "", (t or "").strip(), flags=re.I)

def _cont_title(base: str, n: int) -> str:
    return f"{base} — continuação" if n <= 1 else f"{base} — continuação {n}"

def _expand_sections_to_target(sections_with_body: list[dict], target: int) -> list[dict]:
    slides = []
    for s in sections_with_body:
        body = s.get("body", "") or ""
        bullets = to_bullets(body, max_bullets=5, max_words=12)
        if not bullets and body:
            bullets = to_bullets(body, max_bullets=4, max_words=14)
        slides.append({"title": s["title"], "bullets": bullets, "body": body, "cont_n": 0})

    if len(slides) >= target:
        return slides[:target]

    while len(slides) < target:
        best_idx, best_sent_count = None, 0
        for i, s in enumerate(slides):
            sent = sentence_chunks(s.get("body", ""))
            if len(sent) >= 4 and len(sent) > best_sent_count:
                best_sent_count = len(sent)
                best_idx = i

        if best_idx is None: break

        s = slides.pop(best_idx)
        sent = sentence_chunks(s.get("body", ""))
        mid = max(2, len(sent) // 2)
        
        base = _base_title(s["title"])
        cont_n = int(s.get("cont_n", 0)) + 1

        slides.insert(best_idx, {
            "title": base if cont_n == 1 else _cont_title(base, cont_n - 1),
            "bullets": to_bullets(" ".join(sent[:mid]), max_bullets=5, max_words=12),
            "body": " ".join(sent[:mid]),
            "cont_n": cont_n - 1 if cont_n > 1 else 0
        })
        slides.insert(best_idx + 1, {
            "title": _cont_title(base, cont_n),
            "bullets": to_bullets(" ".join(sent[mid:]), max_bullets=5, max_words=12),
            "body": " ".join(sent[mid:]),
            "cont_n": cont_n
        })
        if len(slides) >= target: break

    if len(slides) < target:
        bases = list(dict.fromkeys([_base_title(s.get("title", "")) for s in slides]))
        while len(slides) < target:
            ref = bases[min(len(bases)-1, max(0, len(slides)-1))] if bases else "conteúdo"
            slides.append({
                "title": f"Desdobramento: {clamp_words(ref, 5)}",
                "bullets": ["Aprofundamento prático.", "Análise de cenário ou exemplo relevante.", "Implicações diretas."],
                "body": "", "cont_n": 0
            })
    return slides[:target]

def build_sections_auto(text: str, n_content_slides: int, include_conclusion: bool) -> list[dict]:
    text = normalize_ws(text)
    if not text: return []
    sections, current_title, current_body = [], None, []

    def flush():
        nonlocal current_title, current_body
        body = "\n".join(current_body).strip()
        if body or current_title:
            title = clean_title(current_title) if current_title else suggest_title_from_text(body, "Tópico")
            sections.append({"title": title or "Tópico", "body": body})
        current_title, current_body = None, []

    for ln in text.split("\n"):
        if is_heading_line(ln):
            flush()
            current_title = ln
        else:
            current_body.append(ln)
    flush()

    if not sections:
        for i, b in enumerate(split_blocks(text), start=1):
            sections.append({"title": suggest_title_from_text(b, f"Tópico {i}"), "body": b})

    main_target = max(1, n_content_slides - (1 if include_conclusion else 0))
    slides = _expand_sections_to_target(sections, target=main_target)

    if include_conclusion:
        all_blocks = split_blocks(text)
        conc_bullets = to_bullets(all_blocks[-1] if all_blocks else "", max_bullets=4, max_words=12)
        if len(conc_bullets) < 2:
            conc_bullets = ["Síntese dos principais pontos.", "Alinhamento de próximos passos.", "Aplicação prática do conteúdo."]
        slides.append({"title": "Conclusão", "bullets": conc_bullets})

    return [{"title": s["title"], "bullets": s.get("bullets", [])} for s in slides[:n_content_slides]]

def parse_script_mode(text: str) -> list[dict]:
    text = normalize_ws(text)
    if not text: return []
    slides, current = [], None

    for ln in text.split("\n"):
        m = re.match(r"^slide\s*\d+\s*:\s*(.+)$", ln.strip(), flags=re.I)
        if m:
            if current: slides.append(current)
            current = {"title": m.group(1).strip() or "Slide", "bullets": []}
            continue
        if current is None:
            if ln.strip(): current = {"title": ln.strip(), "bullets": []}
            continue

        if re.match(r"^(\-|\•|\*|\d+[\)\.\-])\s+", ln.strip()):
            b = re.sub(r"^(\-|\•|\*|\d+[\)\.\-])\s+", "", ln.strip()).strip()
            if b: current["bullets"].append(clamp_words(b, 14))
        elif ln.strip():
            current["bullets"].append(clamp_words(ln.strip(), 14))

    if current: slides.append(current)

    out = []
    for s in slides:
        seen, bullets = set(), []
        for b in s["bullets"]:
            if b.lower() not in seen:
                seen.add(b.lower())
                bullets.append(b)
        out.append({"title": clean_title(s["title"]), "bullets": bullets[:6]})
    return out


# =========================
# PPT: componentes premium
# =========================
def set_slide_size(prs: Presentation):
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

def add_brand_bar(slide, colors, strong: bool = False):
    left, top = Inches(0.40), Inches(0.55)
    width, height = Inches(0.05 if not strong else 0.08), SLIDE_H - Inches(1.10)
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = colors["dourado"]
    shape.line.fill.background()

def add_top_hairline(slide, colors):
    left, top = Inches(1.15), Inches(1.58)
    width, height = SLIDE_W - Inches(1.85), Inches(0.01)
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = colors["cinza_claro"]
    shape.line.fill.background()

def _clamp_title(t: str, max_words: int = 15) -> str:
    return clamp_words((t or "").strip(), max_words)

def add_title(slide, title: str, colors, cover: bool = False):
    title = _clamp_title(title, 12 if not cover else 15)
    left, top = Inches(1.15), Inches(1.55 if cover else 0.65)
    width, height = SLIDE_W - Inches(1.95), Inches(1.35 if cover else 0.8)
    
    tx = slide.shapes.add_textbox(left, top, width, height)
    tf = tx.text_frame
    tf.clear()
    tf.word_wrap = True
    if not cover: tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = title
    run.font.name = FONT_TITLE
    run.font.bold = True
    run.font.size = Pt(52 if cover else 40)
    run.font.color.rgb = colors["azul"]
    return tx

def add_subtitle(slide, subtitle: str, colors):
    tx = slide.shapes.add_textbox(Inches(1.15), Inches(2.85), SLIDE_W - Inches(2.10), Inches(0.9))
    tf = tx.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = subtitle.strip()
    run.font.name, run.font.size, run.font.color.rgb = FONT_BODY, Pt(22), colors["cinza"]
    return tx

def add_footer(slide, text: str, colors):
    if not text.strip(): return
    tx = slide.shapes.add_textbox(Inches(1.15), SLIDE_H - Inches(0.78), SLIDE_W - Inches(2.0), Inches(0.35))
    p = tx.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = text.strip()
    run.font.name, run.font.size, run.font.color.rgb = FONT_BODY, Pt(12), colors["cinza"]

# MELHORIA 4: Layouts Dinâmicos (ajusta fonte e espaço se tiver pouco texto)
def add_bullets(slide, bullets: list[str], colors):
    tx = slide.shapes.add_textbox(Inches(1.15), Inches(1.85), SLIDE_W - Inches(2.15), SLIDE_H - Inches(3.0))
    tf = tx.text_frame
    tf.clear()
    tf.word_wrap = True

    is_short = len(bullets) <= 3 and sum(len(b) for b in bullets) < 150

    for i, b in enumerate(bullets[:6]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = b
        p.level = 0
        p.space_before = Pt(10 if is_short else 0) # Centraliza verticalmente
        p.space_after = Pt(24 if is_short else 14) # Mais respiro
        p.font.name = FONT_BODY
        p.font.size = Pt(30 if is_short else 24)   # Fonte maior para preencher
        p.font.color.rgb = colors["preto"]

    if not bullets:
        p = tf.paragraphs[0]
        p.text = "—"
        p.font.name, p.font.size, p.font.color.rgb = FONT_BODY, Pt(22), colors["cinza"]

def add_pagination(slide, idx: int, total: int, colors):
    box_w, box_h = Inches(1.2), Inches(0.35)
    tx = slide.shapes.add_textbox(SLIDE_W - Inches(0.65) - box_w, SLIDE_H - Inches(0.58), box_w, box_h)
    p = tx.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    run = p.add_run()
    run.text = f"{idx}/{total}"
    run.font.name, run.font.size, run.font.color.rgb = FONT_BODY, Pt(11), colors["cinza"]

def build_pptx(title, subtitle, author, sections, tone, include_notes, include_footer, include_hairline, theme_name):
    prs = Presentation()
    set_slide_size(prs)
    blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    colors = THEMES[theme_name]

    # Capa
    cover = prs.slides.add_slide(blank_layout)
    add_brand_bar(cover, colors, strong=True)
    add_title(cover, title, colors, cover=True)
    if subtitle.strip(): add_subtitle(cover, subtitle, colors)
    if include_footer:
        footer_text = " • ".join(filter(None, [author.strip(), date.today().strftime("%d/%m/%Y")]))
        add_footer(cover, footer_text, colors)

    # Conteúdo
    for i, sec in enumerate(sections, start=1):
        sld = prs.slides.add_slide(blank_layout)
        add_brand_bar(sld, colors, strong=False)
        add_title(sld, sec["title"], colors, cover=False)
        if include_hairline: add_top_hairline(sld, colors)
        add_bullets(sld, sec.get("bullets", []), colors)
        add_pagination(sld, i, len(sections), colors)

        if include_notes:
            notes = [f"Foco principal: {sec['title']}"]
            if sec.get("bullets"):
                notes.append("Aborde:")
                notes.extend([f"• {b}" for b in sec["bullets"][:4]])
            sld.notes_slide.notes_text_frame.text = "\n".join(notes)

    bio = BytesIO()
    prs.save(bio)
    bio.seek(0)
    return bio


# =========================
# UI e Interatividade
# =========================
st.set_page_config(page_title="Síntese – Gerador de Slides", layout="centered")

# Inicializa sessão para o preview editável (MELHORIA 2)
if "generated_sections" not in st.session_state:
    st.session_state.generated_sections = None

st.markdown("""
    <div style="max-width: 980px; margin: 0 auto;">
      <h1 style="margin-bottom: 0.2rem;">Síntese</h1>
      <div style="color:#6B7280; font-size: 1rem; margin-top: 0;">
        Gere e edite slides rapidamente antes de exportar.
      </div>
    </div>
    <br>
""", unsafe_allow_html=True)

with st.sidebar:
    st.subheader("Configurações Base")
    pres_title = st.text_input("Título", value="Síntese")
    pres_subtitle = st.text_input("Subtítulo", value="Gerador inteligente")
    author = st.text_input("Autor", value="")
    
    st.divider()
    theme_choice = st.selectbox("Paleta de Cores", list(THEMES.keys()))
    tone = st.selectbox("Tom (Notas)", ["Acadêmico", "Jurídico", "Didático", "Resumo rápido"])

    st.divider()
    mode = st.radio("Modo de conteúdo", ["Texto (auto)", "Roteiro (controle)"], index=0)
    n_slides = st.slider("Quantidade de slides", 4, 14, 10)

    st.divider()
    include_conclusion = st.checkbox("Incluir conclusão", value=True)
    include_notes = st.checkbox("Gerar notas", value=True)
    include_footer = st.checkbox("Rodapé na capa", value=True)
    include_hairline = st.checkbox("Linha de design no título", value=True)

st.markdown("### 1. Inserir Conteúdo")
placeholder = "Exemplo (Texto auto):\n\nINTRODUÇÃO\nSeu texto...\n\nCONCLUSÃO\nSeu texto..." if mode == "Texto (auto)" else "Slide 1: Tema\n- Ponto 1\n- Ponto 2"
text = st.text_area("Cole aqui seu conteúdo base.", height=250, placeholder=placeholder)

if st.button("Construir Estrutura (Passo 1)", type="primary"):
    if not text.strip():
        st.error("Cole algum conteúdo primeiro.")
    else:
        if mode == "Roteiro (controle)":
            secs = parse_script_mode(text)
            target = max(1, n_slides - (1 if include_conclusion else 0))
            if len(secs) > target: secs = secs[:target]
            if include_conclusion:
                secs.append({"title": "Conclusão", "bullets": ["Síntese dos pontos abordados.", "Próximos passos."]})
            st.session_state.generated_sections = secs
        else:
            st.session_state.generated_sections = build_sections_auto(text, n_slides, include_conclusion)

# MELHORIA 2: Preview interativo em tabela
if st.session_state.generated_sections:
    st.markdown("---")
    st.markdown("### 2. Revisar e Editar (Opcional)")
    st.info("💡 Você pode clicar na tabela abaixo para editar os títulos ou alterar os textos dos tópicos antes de baixar o arquivo.")
    
    # Prepara dados para o data_editor
    df_data = []
    for i, s in enumerate(st.session_state.generated_sections):
        df_data.append({
            "Título do Slide": s["title"],
            "Tópicos (1 por linha)": "\n".join(s.get("bullets", []))
        })
    
    edited_df = st.data_editor(
        pd.DataFrame(df_data),
        use_container_width=True,
        num_rows="dynamic",
        hide_index=True
    )

    # Processa os dados editados de volta para a lista
    final_sections = []
    for _, row in edited_df.iterrows():
        title = str(row["Título do Slide"]).strip()
        bullets_raw = str(row["Tópicos (1 por linha)"]).split("\n")
        bullets = [b.strip() for b in bullets_raw if b.strip()]
        if title or bullets:  # Ignora linhas totalmente vazias deletadas no UI
            final_sections.append({"title": title, "bullets": bullets})

    st.markdown("---")
    st.markdown("### 3. Exportar")
    
    pptx_bytes = build_pptx(
        title=pres_title.strip() or "Síntese",
        subtitle=pres_subtitle.strip(),
        author=author.strip(),
        sections=final_sections,
        tone=tone,
        include_notes=include_notes,
        include_footer=include_footer,
        include_hairline=include_hairline,
        theme_name=theme_choice # Nova variável do selectbox
    )

    colA, colB = st.columns([1, 2])
    with colA:
        st.download_button(
            label="Baixar PPTX Final",
            data=pptx_bytes,
            file_name="sintese_slides_final.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            type="primary"
        )
    with colB:
        st.success(f"Pronto! Você está gerando 1 capa + {len(final_sections)} slides.")