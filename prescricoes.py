"""Modelos de prescrição: padrões fixos + modelos cadastrados (com senha)."""

import hmac
import json
import os

import requests
import streamlit as st

ARQUIVO_LOCAL = "prescricoes_comuns.json"
LARGURA = 60  # nº de caracteres de "nome ---- quantidade"


def item(n, nome, qtd, posologia):
  """Uma linha de medicamento com tracejado até a quantidade."""
  pontos = max(4, LARGURA - len(f"{n}. {nome}") - len(qtd))
  return f"{n}. {nome} {'-' * pontos} {qtd}\n{posologia}"


def receita(*itens):
  return "USO INTERNO\n" + "\n".join(
      item(i, *x) for i, x in enumerate(itens, 1)
  )


CETOPROFENO = ("Cetoprofeno 150 mg", "1 caixa",
               "Tomar 1 comprimido, via oral, de 12/12h, por 5 dias.")
DIPIRONA = ("Dipirona 1g", "1 caixa",
            "Tomar 1 comprimido, via oral, de 6/6h, se dor e/ou febre.")
ONDANSETRONA = ("Ondansetrona 4 mg", "1 caixa",
                "Tomar 1 comprimido, via oral, de 8/8h, se náusea e/ou vômito.")
FLANCOX = ("Flancox 500 mg", "10 comprimidos",
           "Tomar 1 comprimido, via oral, de 12/12 h, por 5 dias.")
XARELTO = ("Xarelto 10 mg", "30 comprimidos",
           "Tomar 1 comprimido, via oral, 1 vez ao dia, por 30 dias.")
PARACETAMOL = ("Paracetamol 500 mg", "1 caixa",
               "Tomar 01 comprimido, via oral, de 6/6h, se dor e/ou febre.")

PADROES_COMUNS = {
    "Em branco (preencher na hora)": "",
    "Padrão geral (não idoso / sem comorbidades)": receita(
        CETOPROFENO, DIPIRONA, ONDANSETRONA),
    "Padrão idoso / comorbidade": receita(DIPIRONA, ONDANSETRONA),
    "Ortopédica sem membro inferior grande": receita(FLANCOX, DIPIRONA),
    "Ortopédica com membro inferior grande": receita(
        FLANCOX, XARELTO, DIPIRONA),
    "Geral sem dipirona": receita(CETOPROFENO, PARACETAMOL, ONDANSETRONA),
    "Ortopédica com tromboprofilaxia, sem dipirona": receita(
        FLANCOX, XARELTO, PARACETAMOL),
    "Ortopédica sem tromboprofilaxia, sem dipirona": receita(
        FLANCOX, PARACETAMOL),
}

PADROES_ESPECIAIS = {
    "Em branco (preencher na hora)": "",
    "Cefadroxila": receita((
        "Cefadroxila 500 mg", "14 comprimidos",
        "Tomar 1 comprimido, via oral, de 12/12h, por 7 dias.")),
    "Cefalexina": receita((
        "Cefalexina 500 mg", "28 comprimidos",
        "Tomar 1 comprimido, via oral, de 6/6h, por 7 dias.")),
    "Clavulin": receita((
        "Amoxicilina 875 mg + Clavulanato 125 mg", "14 comprimidos",
        "Tomar 1 comprimido, via oral, de 12/12h, por 7 dias.")),
    "Metronidazol": receita((
        "Metronidazol 250 mg", "21 comprimidos",
        "Tomar 1 comprimido, via oral, de 8/8h, por 7 dias.")),
    "Ciprofloxacino + clindamicina": receita(
        ("Ciprofloxacino 500mg", "7 comprimidos",
         "Tomar 01 comprimido, VO, 1x/dia, por 7 dias."),
        ("Clindamicina 300mg", "21 comprimidos",
         "Tomar 01 cápsula, VO, de 8/8h, por 7 dias.")),
}


# ---------------- acesso ao banco (independente de outros módulos) ----------------
def _segredo(chave):
  try:
    return st.secrets.get(chave, "")
  except Exception:
    return ""


def _usa_supabase():
  return bool(_segredo("supabase_url") and _segredo("supabase_key"))


def _supabase(metodo, params=None, corpo=None, prefer=None):
  chave = str(_segredo("supabase_key")).strip()
  headers = {"apikey": chave}
  if chave.startswith("eyJ"):
    headers["Authorization"] = f"Bearer {chave}"
  if prefer:
    headers["Prefer"] = prefer
  base = str(_segredo("supabase_url")).strip().rstrip("/").removesuffix("/rest/v1")
  r = requests.request(
      metodo, base + "/rest/v1/prescricoes",
      headers=headers, params=params, json=corpo, timeout=15,
  )
  r.raise_for_status()
  return r.json() if metodo == "GET" else None


def _detalhe(erro):
  resposta = getattr(erro, "response", None)
  if resposta is not None:
    return f"Erro {resposta.status_code}: {resposta.text[:300]}"
  texto = str(erro)
  chave = str(_segredo("supabase_key")).strip()
  if chave:
    texto = texto.replace(chave, "***")
  return f"{type(erro).__name__}: {texto[:300]}"


# ---------------- modelos cadastrados ----------------
def _listar():
  if _usa_supabase():
    linhas = _supabase("GET", params={"select": "*", "order": "nome"})
    return {m["nome"]: m["texto"] for m in linhas}
  if os.path.exists(ARQUIVO_LOCAL):
    with open(ARQUIVO_LOCAL, encoding="utf-8") as f:
      return json.load(f)
  return {}


def _salvar(nome, texto):
  if _usa_supabase():
    _supabase(
        "POST", params={"on_conflict": "nome"},
        corpo={"nome": nome, "texto": texto},
        prefer="resolution=merge-duplicates")
  else:
    todos = _listar()
    todos[nome] = texto
    with open(ARQUIVO_LOCAL, "w", encoding="utf-8") as f:
      json.dump(todos, f, ensure_ascii=False, indent=2)


def _excluir(nome):
  if _usa_supabase():
    _supabase("DELETE", params={"nome": f"eq.{nome}"})
  else:
    todos = _listar()
    todos.pop(nome, None)
    with open(ARQUIVO_LOCAL, "w", encoding="utf-8") as f:
      json.dump(todos, f, ensure_ascii=False, indent=2)


# ---------------- campos para o app ----------------
def campo_comum(prefixo):
  """Seletor de modelo + texto editável + cadastro com senha. Devolve o texto."""
  try:
    salvos = _listar()
  except Exception as erro:
    st.error("Não foi possível acessar os modelos de prescrição salvos.")
    st.code(_detalhe(erro))
    salvos = {}
  opcoes = {**PADROES_COMUNS, **{f"⭐ {n}": t for n, t in salvos.items()}}
  escolha = st.selectbox(
      "Modelo de prescrição (Receituário Comum):", list(opcoes),
      key=f"{prefixo}_modelo_comum")
  texto = st.text_area(
      "Prescrição para Receituário Comum:", opcoes[escolha], height=260,
      key=f"{prefixo}_texto_comum_{escolha}")

  with st.expander("🔒 Salvar ou excluir modelo de prescrição"):
    st.caption("Não inclua nome nem dados de pacientes no modelo.")
    nome = st.text_input(
        "Nome do modelo:", escolha.removeprefix("⭐ ") if escolha.startswith("⭐ ") else "",
        key=f"{prefixo}_nome_modelo_{escolha}").strip()
    senha = st.text_input("Senha:", type="password", key=f"{prefixo}_senha_presc")
    c1, c2 = st.columns(2)
    gravar = c1.button("💾 Salvar modelo", key=f"{prefixo}_gravar_presc",
                       use_container_width=True)
    apagar = c2.button("🗑️ Excluir modelo", key=f"{prefixo}_apagar_presc",
                       use_container_width=True,
                       disabled=not escolha.startswith("⭐ "))
    if gravar or apagar:
      correta = str(_segredo("senha_modelos"))
      if not correta:
        st.error("Defina 'senha_modelos' nos Secrets do Streamlit.")
      elif not hmac.compare_digest(senha.encode(), correta.encode()):
        st.error("Senha incorreta.")
      elif gravar and not (nome and texto.strip()):
        st.error("Preencha o nome do modelo e a prescrição.")
      elif gravar and nome in PADROES_COMUNS:
        st.error("Esse nome é de um modelo padrão. Escolha outro nome.")
      else:
        try:
          if gravar:
            _salvar(nome, texto.strip())
            st.success(f"Modelo '{nome}' salvo. Ele aparece na lista com ⭐.")
          else:
            _excluir(escolha.removeprefix("⭐ "))
            st.success("Modelo excluído.")
        except Exception as erro:
          st.error("Falha ao gravar no banco de modelos.")
          st.code(_detalhe(erro))
  return texto.strip()


def campo_especial(prefixo):
  escolha = st.selectbox(
      "Modelo de prescrição (Receituário Especial):", list(PADROES_ESPECIAIS),
      key=f"{prefixo}_modelo_especial")
  return st.text_area(
      "Prescrição para Receituário Especial (Ex: Medicação, dose, via e"
      " posologia):", PADROES_ESPECIAIS[escolha], height=200,
      key=f"{prefixo}_texto_especial_{escolha}").strip()
