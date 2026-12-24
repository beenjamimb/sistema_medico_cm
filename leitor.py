"""Lê a ficha de prescrição/aprazamento (PDF com texto) e extrai dados do paciente.

O arquivo é lido na memória e não é gravado em disco nem no banco. Só os campos
extraídos ficam na sessão do usuário, e podem ser conferidos e corrigidos.
"""

import io
import re

import streamlit as st
from pypdf import PdfReader


def ler_ficha(conteudo):
  """Devolve dict com os campos encontrados (vazio se o formato não bater)."""
  try:
    texto = "\n".join(
        p.extract_text() or "" for p in PdfReader(io.BytesIO(conteudo)).pages[:2]
    )
  except Exception:
    return {}
  texto = texto.replace("\u00a0", " ")

  def achar(padrao, flags=re.I):
    m = re.search(padrao, texto, flags)
    return re.sub(r"\s+", " ", m.group(1)).strip() if m else ""

  d = {}
  m = re.search(r"Paciente:\s*(\d+)\s*-\s*([^\n]+)", texto, re.I)
  if m:
    d["prontuario"] = m.group(1)
    d["nome"] = re.sub(r"\s+", " ", m.group(2)).strip().upper()
  d["nascimento"] = achar(r"NASCIMENTO:\s*(\d{1,2}/\d{1,2}/\d{4})")
  d["sexo"] = achar(r"SEXO:\s*([MF])\b", 0).upper()
  d["sus"] = achar(r"CART[ÃA]O SUS:\s*(\d{10,})")
  d["mae"] = achar(r"M[ÃA]E:\s*(.+?)(?:\s{2,}|\s+PAI:|\n|$)").upper()
  d["pai"] = achar(r"PAI:[ \t]*([^\n]*)").upper()
  d["leito"] = achar(r"LEITO\s+([A-Z0-9\-]+)").upper()
  return {k: v for k, v in d.items() if v}


def carregar(prefixo):
  """Mostra o envio do arquivo e devolve (dados, versão) para as chaves dos campos."""
  ss = st.session_state
  ss.setdefault("ficha_dados", {})
  ss.setdefault("ficha_versao", 0)
  ss.setdefault("ficha_id", None)

  with st.expander("📎 Preencher com a ficha de prescrição (opcional)"):
    st.caption(
        "Envie o PDF da ficha de prescrição/aprazamento. O arquivo é lido e"
        " descartado: nada é gravado. Confira os campos antes de gerar."
    )
    arq = st.file_uploader(
        "Ficha em PDF", type=["pdf"], key=f"{prefixo}_ficha_pdf",
        label_visibility="collapsed",
    )
    if arq is not None and arq.file_id != ss["ficha_id"]:
      dados = ler_ficha(arq.getvalue())
      ss["ficha_id"] = arq.file_id
      ss["ficha_dados"] = dados
      ss["ficha_versao"] += 1
      if dados.get("nome"):
        st.success("Dados lidos. Os campos abaixo foram preenchidos.")
      else:
        st.warning("Não encontrei os dados do paciente neste arquivo.")
    elif arq is None and ss["ficha_id"] is not None:
      ss["ficha_id"] = None
      ss["ficha_dados"] = {}
      ss["ficha_versao"] += 1
  return ss["ficha_dados"], ss["ficha_versao"]
