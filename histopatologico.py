"""Formulário F.HRCM.LAB.02 - Requisição de exame histopatológico."""

import io

from docx import Document

FORMULARIO = "modelo_histopatologico.docx"


def _definir(paragrafo, texto):
  """Troca o texto mantendo a formatação do primeiro trecho."""
  runs = paragrafo.runs
  runs[0].text = texto
  for r in runs[1:]:
    r._r.getparent().remove(r._r)


def gerar_docx(d, caminho=FORMULARIO):
  doc = Document(caminho)
  linhas = doc.tables[0].rows

  def celulas(i):
    vistas, saida = [], []
    for c in linhas[i].cells:
      if not any(c._tc is v for v in vistas):
        vistas.append(c._tc)
        saida.append(c)
    return saida

  def valor(chave):
    return (d.get(chave) or "").strip()

  nome, pront = celulas(0)
  _definir(nome.paragraphs[0], f"Nome do Paciente: {valor('nome')}")
  _definir(pront.paragraphs[0], f"N°Prontuário: {valor('prontuario')}")
  _definir(
      celulas(1)[0].paragraphs[0],
      f"DN {valor('nascimento')}    Nome da mãe: {valor('mae')}",
  )
  _definir(celulas(2)[0].paragraphs[1], valor("procedimento"))
  _definir(celulas(3)[0].paragraphs[1], valor("data_hora"))
  _definir(celulas(4)[0].paragraphs[1], valor("historia"))
  _definir(celulas(5)[0].paragraphs[0], f"Hipótese diagnóstica: {valor('hipotese')}")
  _definir(celulas(6)[0].paragraphs[1], "HISTOPATOLOGICO")
  _definir(celulas(7)[0].paragraphs[0],
           f"Peça anatômica / tecido coletado: {valor('peca')}")
  loc = celulas(8)[0].paragraphs
  _definir(loc[0], f"Localização anatômica: {valor('localizacao')}")
  _definir(loc[2], f"Lateralidade: {valor('lateralidade')}")

  bio = io.BytesIO()
  doc.save(bio)
  return bio.getvalue()
