import re
import os
import tkinter as tk
from tkinter import filedialog, messagebox
from docx import Document

# --- MAPA DE LIVROS PARA REFERÊNCIAS ---
MAPA_LIVROS = {
    "Gn": "Gênesis", "Gen": "Gênesis", "Ex": "Êxodo", "Lv": "Levítico", "Nm": "Números", "Dt": "Deuteronômio",
    "Js": "Josué", "Jz": "Juízes", "Rt": "Rute", "1Sm": "1Samuel", "2Sm": "2Samuel", "1Rs": "1Reis", "2Rs": "2Reis",
    "1Cr": "1Crônicas", "2Cr": "2Crônicas", "Ed": "Esdras", "Ne": "Neemias", "Et": "Ester", "Jó": "Jó", "Sl": "Salmos",
    "Pv": "Provérbios", "Ec": "Eclesiastes", "Ct": "Cânticos", "Is": "Isaías", "Jr": "Jeremias", "Lm": "Lamentações",
    "Ez": "Ezequiel", "Dn": "Daniel", "Os": "Oseias", "Jl": "Joel", "Am": "Amós", "Ob": "Obadias", "Jn": "Jonas",
    "Mq": "Miqueias", "Na": "Naum", "Hc": "Habacuque", "Hab": "Habacuque", "Sf": "Sofonias", "Ag": "Ageu", "Zc": "Zacarias",
    "Ml": "Malaquias", "Mt": "Mateus", "Mc": "Marcos", "Lc": "Lucas", "Jo": "João", "At": "Atos", "Rm": "Romanos",
    "1Co": "1Coríntios", "2Co": "2Coríntios", "Gl": "Gálatas", "Ef": "Efésios", "Fp": "Filipenses", "Cl": "Colossenses",
    "1Ts": "1Tessalonicenses", "2Ts": "2Tessalonicenses", "1Tm": "1Timóteo", "2Tm": "2Timóteo", "Tt": "Tito",
    "Fm": "Filemom", "Hb": "Hebreus", "Tg": "Tiago", "1Pe": "1Pedro", "2Pe": "2Pedro", "1Jo": "1João", "2Jo": "2João",
    "3Jo": "3João", "Jd": "Judas", "Ap": "Apocalipse", "Apoc": "Apocalipse"
}

def normalizar_livro(sigla):
    sigla_limpa = sigla.strip().replace(".", "")
    sigla_limpa = re.sub(r'^([1-3])\s+', r'\1', sigla_limpa)
    return MAPA_LIVROS.get(sigla_limpa, sigla_limpa)

def limpar_sujeira_tags(texto):
    """Remove tags corrompidas e duplicadas de testes anteriores para um recomeço limpo"""
    texto = re.sub(r'\[\[(?:@)?(?:Hebrew|Greek)Strongs?:\s*([GH]\d+)\]\]', r'\1', texto, flags=re.IGNORECASE)
    texto = re.sub(r'\[\[(?:@)?(?:Hebrew|Greek)Strongs?:\s*\[\[.*?\]\]\s*([GH]\d+)?\s*\]\]', r'\1', texto, flags=re.IGNORECASE)
    texto = texto.replace("[[[[", "").replace("]]]]", "").replace("[[", "").replace("]]", "")
    texto = texto.replace("{{field-on:gloss}}", "").replace("{{field-off:gloss}}", "")
    return texto

def processar_unificado(caminho_input, modo, esp, refs, tags):
    doc = Document(caminho_input)
    estado = {'livro': '', 'capitulo': ''}

    padrao_biblico = re.compile(
        r'(?P<contexto>[\(\;\[\]]\s*|\b[eE]\s+|,\s+|^)?'
        r'(?P<prefixo>\b(?:cf\.|[cC]p\.|ver|veja|ex\.|e\.g\.|i\.e\.|por\sexemplo[,\s]*)\s*)?'
        r'(?P<livro>[1-3]?\s?[A-Z][a-zà-ÿ]+(?:\s+[a-z]+\s+[A-Z][a-zà-ÿ]+)?(?:\.)?(?=\s+\d+\s*[:\,]))?\s*'
        r'(?P<capitulo>\d+)\s*[:\,]\s*'
        r'(?P<versos>\d+[a-z]?(?:[\s\,\-\–\—]+\d+[a-z]?)*)'
        r'(?P<colchete>\s*\[[^\]]+\])?'
        r'|'
        r'(?P<v_contexto>[\(\;\[\]]\s*|\b[eE]\s+|,\s+|^)?'
        r'(?P<v_prefixo>\b(?:cf\.|[cC]p\.|ver|veja|ex\.|e\.g\.|i\.e\.|por\sexemplo[,\s]*)\s*)?'
        r'(?P<v_indicador>[vV]{1,2}\.\s*)'
        r'(?P<v_versos>\d+[a-z]?(?:[\s\,\-\–\—]+\d+[a-z]?)*)'
        r'(?P<v_colchete>\s*\[[^\]]+\])?'
    )

    def resolver_referencia(match):
        def processar_colchetes(texto_colchete, livro_atual):
            if not texto_colchete: return ""
            resultado = re.sub(r'^(\s*\[)\s*(\d+\s*[:\,])', f"\\g<1>{livro_atual} \\g<2>", texto_colchete)
            match_lxx = re.search(r'\[\s*(LXX|lxx)\s+(\d+[a-z]?(?:[\s\,\-\–\—;:]+\d+[a-z]?)*)\s*\]', texto_colchete)
            if match_lxx:
                versos_lxx = match_lxx.group(2).strip()
                resultado = f" [ [[LXX {versos_lxx} >> BibleLXX:{livro_atual} {versos_lxx}]] ]"
            return resultado

        if match.group('capitulo'):
            ctx, pref, livro_cru, cap, vers, colch = match.group('contexto') or "", match.group('prefixo') or "", match.group('livro'), match.group('capitulo'), match.group('versos'), match.group('colchete') or ""
            if livro_cru:
                estado['livro'] = normalizar_livro(livro_cru)
                estado['capitulo'] = cap.strip()
            elif ctx and estado['livro']:
                estado['capitulo'] = cap.strip()
            else: return match.group(0)
            colch_proc = processar_colchetes(colch, estado['livro'])
            return f"{ctx}{pref}{estado['livro']} {estado['capitulo']}:{vers}{colch_proc}"
        
        elif match.group('v_indicador'):
            ctx, pref, vers, colch = match.group('v_contexto') or "", match.group('v_prefixo') or "", match.group('v_versos'), match.group('v_colchete') or ""
            if ctx and estado['livro'] and estado['capitulo']:
                colch_proc = processar_colchetes(colch, estado['livro'])
                return f"{ctx}{pref}{estado['livro']} {estado['capitulo']}:{vers}{colch_proc}"
            return match.group(0)
        return match.group(0)

    for p in doc.paragraphs:
        texto = p.text
        if not texto.strip(): continue

        if modo == "amg":
            # -------------------------------------------------------------
            # REGRAS DO DICIONÁRIO AMG (Limpeza + Strongs com S)
            # -------------------------------------------------------------
            texto = limpar_sujeira_tags(texto)
            
            def tag_amg(match):
                letra = match.group(1).upper()
                num = re.sub(r'\D+', '', match.group(2))
                idioma = "Greek" if letra == 'G' else "Hebrew"
                # AQUI ESTÁ: Devolvido o "s" para Strongs
                return f"[[@{idioma}Strongs:{letra}{num}]]{letra}{num}" if match.start() == 0 else f"[[{idioma}Strongs:{letra}{num}]]"
            
            texto = re.sub(r'\b([GHgh])((?:[\s\x00-\xA0\u200B-\uFEFF]*\d+)+)', tag_amg, texto)
            
            if ":—" in texto:
                p_gloss = texto.split(":—", 1)
                texto = p_gloss[0] + ":—{{field-on:gloss}}" + p_gloss[1].strip()
                texto = texto[:-1] + "{{field-off:gloss}}." if texto.endswith(".") else texto + "{{field-off:gloss}}"
            
            texto = re.sub(r'(\]\][GH]\d+\s+)([\u0370-\u03ff\u1f00-\u1fff\u0590-\u05ff\w\s]+?)(?=\s*\(|\s*:—|:—)', r'\1@@B@@\2@@B@@', texto)
        
        else:
            # -------------------------------------------------------------
            # REGRAS PARA LIVROS NORMAIS
            # -------------------------------------------------------------
            if esp:
                texto = re.sub(r'(?<=\b[1-3])\s+(?=[A-Z][a-zà-ÿ]+)', '', texto)
                texto = re.sub(r'(^|[\s\(\[\{])(em|de|do|da|no|na|aos|ao|com|por|e|ou|para|pelo|pela|dos|das|nos|nas|Em|De|Do|Da|No|Na)(?=[1-3]?[A-Z])', r'\1\2 ', texto)
            if refs:
                texto = padrao_biblico.sub(resolver_referencia, texto)
            if tags:
                def tag_gk(m):
                    letra = m.group(1).upper()
                    num = re.sub(r'\D+', '', m.group(2))
                    idioma = "Greek" if letra == 'G' else "Hebrew"
                    return f"[[{idioma}GK:{letra}{num}]]"
                texto = re.sub(r'(?<![:\[\]\@A-Za-zÀ-ÿ0-9\-])([GgHh])((?:[\s\x00-\xA0\u200B-\uFEFF]*\d+)+)', tag_gk, texto)

        # Vassoura de espaços final e Injeção visual do Negrito
        texto = re.sub(r' {2,}', ' ', texto)
        p.text = ""
        partes = re.split(r'(@@B@@.*?@@B@@)', texto)
        for pt in partes:
            if pt.startswith("@@B@@"):
                p.add_run(pt.replace("@@B@@", "")).bold = True
            else:
                p.add_run(pt)

    saida = caminho_input.replace(".docx", "_FinalLogos.docx")
    doc.save(saida)
    messagebox.showinfo("Sucesso", f"Processamento concluído com sucesso!\nArquivo guardado em:\n{os.path.basename(saida)}")

# ====================================================================================
# INTERFACE GRÁFICA
# ====================================================================================
def iniciar_app():
    root = tk.Tk()
    root.title("Logos PB Pro V26 - Robert Neves")
    root.geometry("500x420")
    
    try:
        root.eval('tk::PlaceWindow . center')
    except:
        pass

    caminho_arquivo = tk.StringVar()
    modo = tk.StringVar(value="normal")
    var_espacos = tk.BooleanVar(value=True)
    var_refs = tk.BooleanVar(value=True)
    var_tags = tk.BooleanVar(value=True)
    
    def selecionar():
        arq = filedialog.askopenfilename(filetypes=(("Word", "*.docx"), ("Todos", "*.*")))
        if arq:
            caminho_arquivo.set(arq)
            lbl_arquivo.config(text=os.path.basename(arq), fg="blue")

    tk.Label(root, text="Processador de Textos para Logos", font=("Arial", 12, "bold")).pack(pady=10)
    tk.Button(root, text="1. Selecionar Arquivo Word", command=selecionar, width=30).pack()
    lbl_arquivo = tk.Label(root, text="Nenhum ficheiro selecionado", fg="gray")
    lbl_arquivo.pack(pady=5)

    f_modo = tk.LabelFrame(root, text="2. O que vamos processar hoje?", padx=10, pady=10)
    f_modo.pack(fill="x", padx=20)
    
    tk.Radiobutton(f_modo, text="Livro Comum (Referências Sl, Gn e tags GK)", variable=modo, value="normal").pack(anchor="w")
    tk.Radiobutton(f_modo, text="Dicionário AMG (Limpa Erros, Negrito, Auto-Gloss)", variable=modo, value="amg", fg="red").pack(anchor="w")

    f_opcoes = tk.LabelFrame(root, text="3. Opções para Livros Normais", padx=10, pady=5)
    f_opcoes.pack(fill="both", expand="yes", padx=20, pady=5)

    chk1 = tk.Checkbutton(f_opcoes, text="Corrigir Tipografia (ex: 2 Cor -> 2Cor)", variable=var_espacos)
    chk1.pack(anchor="w")
    chk2 = tk.Checkbutton(f_opcoes, text="Completar Referências Bíblicas", variable=var_refs)
    chk2.pack(anchor="w")
    chk3 = tk.Checkbutton(f_opcoes, text="Codificar Números GK (Exclui Strong)", variable=var_tags)
    chk3.pack(anchor="w")

    def atualizar_interface(*args):
        estado = tk.NORMAL if modo.get() == "normal" else tk.DISABLED
        chk1.config(state=estado)
        chk2.config(state=estado)
        chk3.config(state=estado)

    modo.trace("w", atualizar_interface)

    tk.Button(root, text="PROCESSAR E LIMPAR", command=lambda: processar_unificado(caminho_arquivo.get(), modo.get(), var_espacos.get(), var_refs.get(), var_tags.get()) if caminho_arquivo.get() else messagebox.showwarning("Aviso", "Selecione um ficheiro!"), bg="green", fg="white", font=("Arial", 10, "bold"), width=30).pack(pady=15)

    root.mainloop()

if __name__ == "__main__":
    iniciar_app()