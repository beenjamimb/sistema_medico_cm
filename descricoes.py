"""Módulo de Descrições Cirúrgicas: banco de modelos + preenchimento do formulário."""

import copy
import hmac
import io
import json
import os
import re

import requests
import streamlit as st

import leitor
from docx import Document
from docx.text.paragraph import Paragraph

FORMULARIO = "modelo_descricao.docx"
ARQUIVO_LOCAL = "modelos_cirurgicos.json"
OBS_PADRAO = (
    "PACIENTE ENCAMINHADO(A) PARA SALA DE RECUPERAÇÃO PÓS-ANESTÉSICA, APÓS A"
    " LIBERAÇÃO PELA EQUIPE DE ANESTESIOLOGIA."
)


def segredo(chave):
  try:
    return st.secrets.get(chave, "")
  except Exception:  # sem arquivo de segredos
    return ""


# ---------------- armazenamento ----------------
def _supabase(metodo, params=None, corpo=None, prefer=None, tabela="modelos"):
  chave = segredo("supabase_key").strip()
  headers = {"apikey": chave}
  if chave.startswith("eyJ"):  # chaves antigas (service_role) são JWT
    headers["Authorization"] = f"Bearer {chave}"
  if prefer:
    headers["Prefer"] = prefer
  r = requests.request(
      metodo,
      segredo("supabase_url").strip().rstrip("/").removesuffix("/rest/v1")
      + f"/rest/v1/{tabela}",
      headers=headers, params=params, json=corpo, timeout=15,
  )
  r.raise_for_status()
  return r.json() if metodo == "GET" else None


def detalhe(erro):
  """Texto do erro para diagnóstico, sem expor a chave."""
  resposta = getattr(erro, "response", None)
  if resposta is not None:
    return f"Erro {resposta.status_code}: {resposta.text[:300]}"
  texto = str(erro)
  chave = segredo("supabase_key").strip()
  if chave:
    texto = texto.replace(chave, "***")
  if type(erro).__name__ in ("InvalidHeader", "UnicodeEncodeError"):
    texto = "a supabase_key contém caracteres inválidos; copie-a novamente."
  return f"{type(erro).__name__}: {texto[:300]}"


def usa_supabase():
  return bool(segredo("supabase_url") and segredo("supabase_key"))


def listar():
  if usa_supabase():
    linhas = _supabase("GET", params={"select": "*", "order": "nome"})
    return {m["nome"]: m for m in linhas}
  if os.path.exists(ARQUIVO_LOCAL):
    with open(ARQUIVO_LOCAL, encoding="utf-8") as f:
      return json.load(f)
  return {}


def _gravar_local(modelos):
  with open(ARQUIVO_LOCAL, "w", encoding="utf-8") as f:
    json.dump(modelos, f, ensure_ascii=False, indent=2)


def salvar(modelo):
  if usa_supabase():
    _supabase("POST", params={"on_conflict": "nome"}, corpo=modelo,
              prefer="resolution=merge-duplicates")
  else:
    modelos = listar()
    modelos[modelo["nome"]] = modelo
    _gravar_local(modelos)


def excluir(nome):
  if usa_supabase():
    _supabase("DELETE", params={"nome": f"eq.{nome}"})
  else:
    modelos = listar()
    modelos.pop(nome, None)
    _gravar_local(modelos)


# ---------------- documento ----------------
def _acrescentar(paragrafo, texto):
  """Escreve depois do rótulo, copiando a formatação dele."""
  base = paragrafo.runs[-1] if paragrafo.runs else None
  run = paragrafo.add_run(" " + texto)
  if base is not None and base._r.rPr is not None:
    run._r.insert(0, copy.deepcopy(base._r.rPr))
  run.bold = False
  run.font.name = "Arial"
  run.font.size = 114300  # 9 pt


def gerar_docx(campos, codigo, passos, sem_intercorrencias, observacoes):
  doc = Document(FORMULARIO)
  tabela = doc.tables[0]

  pendentes = list(campos)  # [(rótulo, valor)] na ordem do formulário
  vistas = []
  for linha in tabela.rows:
    for celula in linha.cells:
      if any(celula._tc is v for v in vistas):
        continue  # célula mesclada já tratada
      vistas.append(celula._tc)
      for p in celula.paragraphs:
        for i, (rotulo, valor) in enumerate(pendentes):
          if p.text.strip().endswith(rotulo):
            if valor:
              _acrescentar(p, valor)
            pendentes.pop(i)
            break

  corpo = next(
      c for linha in tabela.rows for c in linha.cells if "CÓDIGO SUS" in c.text
  )
  paragrafos = corpo.paragraphs
  i_codigo = next(i for i, p in enumerate(paragrafos) if "CÓDIGO SUS" in p.text)
  if codigo:
    _acrescentar(paragrafos[i_codigo], codigo)

  # O item "1." vazio do formulário serve de molde para cada passo
  molde = next(
      p for p in paragrafos[i_codigo + 1:]
      if p._p.pPr is not None and p._p.pPr.numPr is not None
  )
  for texto in passos:
    novo = copy.deepcopy(molde._p)
    molde._p.addprevious(novo)
    p = Paragraph(novo, molde._parent)
    run = p.add_run(texto)
    run.font.name = "Arial"
    run.font.size = 114300  # 9 pt
    # Passos sem espaçamento extra; letra menor em descrições longas
    p.paragraph_format.space_before = p.paragraph_format.space_after = 0
    p.paragraph_format.line_spacing = 1.0
    linhas = sum(len(x) // 95 + 1 for x in passos)
    if linhas > 18:
      run.font.size = 88900  # 7 pt
    elif linhas > 16:
      run.font.size = 95250  # 7,5 pt
    elif len(passos) > 15:
      run.font.size = 101600  # 8 pt
  if passos:
    molde._p.getparent().remove(molde._p)

  # O item do encaminhamento serve de molde para as observações do modelo
  molde_obs = next(p for p in corpo.paragraphs if "PACIENTE ENCAMINHADO" in p.text)
  for texto in observacoes:
    novo = copy.deepcopy(molde_obs._p)
    molde_obs._p.addprevious(novo)
    p = Paragraph(novo, molde_obs._parent)
    formato = copy.deepcopy(p.runs[0]._r.rPr)
    for filho in list(p._p):
      if filho is not p._p.pPr:
        p._p.remove(filho)
    run = p.add_run(texto)
    if formato is not None:
      run._r.insert(0, formato)
  molde_obs._p.getparent().remove(molde_obs._p)

  if not sem_intercorrencias:
    for p in corpo.paragraphs:
      if "NÃO HOUVE INTERCORRÊNCIAS" in p.text:
        p._p.getparent().remove(p._p)

  # Retira linhas em branco do campo para o formulário caber em uma página
  vazios = [p for p in corpo.paragraphs if not p.text.strip()]
  for p in vazios[1:]:
    if p._p.getnext() is not None:  # a célula precisa terminar em parágrafo
      p._p.getparent().remove(p._p)

  # Parágrafos soltos depois da tabela podem empurrar uma página em branco:
  # mantém só o último (o Word exige um) e o deixa mínimo.
  from docx.shared import Pt
  apos = []
  no = tabela._tbl.getnext()
  while no is not None:
    if no.tag.endswith("}p"):
      apos.append(Paragraph(no, doc))
    no = no.getnext()
  for p in apos[:-1]:
    p._p.getparent().remove(p._p)
  if apos:
    f = apos[-1].paragraph_format
    f.space_before = f.space_after = Pt(0)
    f.line_spacing = Pt(1)
    for r in apos[-1].runs:
      r.font.size = Pt(1)

  bio = io.BytesIO()
  doc.save(bio)
  return bio.getvalue()


# ---------------- tela ----------------
def pagina():
  st.header("✂️ Descrições Cirúrgicas")
  if not usa_supabase():
    st.warning(
        "Banco de dados ainda não configurado: os modelos salvos agora são"
        " temporários e podem ser perdidos."
    )
  try:
    modelos = listar()
  except Exception as erro:
    st.error("Não foi possível acessar o banco de modelos.")
    st.code(detalhe(erro))
    modelos = {}

  NOVO = "➕ Nova descrição"
  escolha = st.selectbox("Modelo:", [NOVO] + sorted(modelos))
  m = modelos.get(escolha, {})
  k = escolha  # cada modelo tem seus próprios campos

  procedimento = st.text_input(
      "Procedimento realizado:", m.get("procedimento", ""), key=f"proc{k}"
  ).strip().upper()
  codigo = st.text_input("Código SUS:", m.get("codigo", ""), key=f"cod{k}").strip()
  descricao = st.text_area(
      "Tempos cirúrgicos (um passo por linha):",
      m.get("descricao", ""), height=300, key=f"desc{k}",
  )
  # Remove numeração digitada, pois o formulário já numera
  passos = [
      re.sub(r"^\s*(\d+\s*[.)\-]\s+|[•\-]\s+)", "", l).strip()
      for l in descricao.split("\n") if l.strip()
  ]
  sem_intercorrencias = st.checkbox(
      "Não houve intercorrências durante o procedimento", value=True, key=f"int{k}"
  )

  obs_texto = st.text_area(
      "Outras observações (uma por linha):",
      m.get("observacoes") or OBS_PADRAO, key=f"obs{k}",
  )
  observacoes = [l.strip() for l in obs_texto.split("\n") if l.strip()]

  st.subheader("Dados da cirurgia")
  st.caption("Estes dados vão apenas para o documento e não são salvos no banco.")
  rotulos = [
      "NOME:", "DATA DE NASCIMENTO:", "PRONTUÁRIO:", "DATA DA CIRURGIA:",
      "HORÁRIO DE INÍCIO:", "HORÁRIO DE TÉRMINO:", "PROCEDIMENTO PROGRAMADO:",
      "PROCEDIMENTO REALIZADO:", "CIRURGIÃO:", "AUXILIAR:", "AUXILIAR:",
      "INSTRUMENTADOR (A):", "CIRCULANTE:", "ENFERMEIRO:", "ANESTESISTA:",
  ]
  ficha, v = leitor.carregar("descricao")
  preenchidos = {
      0: ficha.get("nome", ""),
      1: ficha.get("nascimento", ""),
      2: ficha.get("prontuario", ""),
  }
  campos = []
  for i, rotulo in enumerate(rotulos):
    if rotulo == "PROCEDIMENTO REALIZADO:":
      campos.append((rotulo, procedimento))
      continue
    titulo = rotulo.rstrip(":").capitalize()
    if rotulo == "AUXILIAR:":
      titulo += " 1" if i == 9 else " 2"
    campos.append((rotulo, st.text_input(
        titulo, preenchidos.get(i, ""), key=f"campo{i}_{v}"
    ).strip().upper()))

  if st.button("📦 Gerar Descrição (.DOCX)", type="primary"):
    if not os.path.exists(FORMULARIO):
      st.error(f"Arquivo '{FORMULARIO}' não encontrado na pasta do app.")
    elif not passos:
      st.error("Escreva os tempos cirúrgicos.")
    else:
      st.download_button(
          "📥 Baixar Descrição",
          gerar_docx(campos, codigo, passos, sem_intercorrencias, observacoes),
          file_name="Descricao_Cirurgica.docx",
          mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      )

  with st.expander("🔒 Salvar, editar ou excluir modelo"):
    st.caption("Não inclua nomes ou dados de pacientes no texto do modelo.")
    nome = st.text_input(
        "Nome do modelo:", "" if escolha == NOVO else escolha, key=f"nome{k}"
    ).strip().upper()
    senha = st.text_input("Senha:", type="password", key="senha_modelos_input")
    c1, c2 = st.columns(2)
    gravar = c1.button("💾 Salvar modelo", use_container_width=True)
    apagar = c2.button(
        "🗑️ Excluir modelo", use_container_width=True, disabled=escolha == NOVO
    )
    if gravar or apagar:
      correta = str(segredo("senha_modelos"))
      if not correta:
        st.error("Defina 'senha_modelos' nos Secrets do Streamlit.")
      elif not hmac.compare_digest(senha.encode(), correta.encode()):
        st.error("Senha incorreta.")
      elif gravar and not (nome and passos):
        st.error("Preencha o nome do modelo e os tempos cirúrgicos.")
      else:
        try:
          if gravar:
            salvar({"nome": nome, "procedimento": procedimento,
                    "codigo": codigo, "descricao": descricao,
                    "observacoes": obs_texto})
            st.success(f"Modelo '{nome}' salvo. Ele já aparece na lista.")
          else:
            excluir(escolha)
            st.success(f"Modelo '{escolha}' excluído.")
        except Exception as erro:
          st.error("Falha ao gravar no banco de modelos.")
          st.code(detalhe(erro))
