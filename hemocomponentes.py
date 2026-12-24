"""Requisição de Transfusão (FRM-IHP-002, REV. 03): preenche o PDF oficial."""

import io
import re
from datetime import date, datetime
from zoneinfo import ZoneInfo

import streamlit as st

import leitor

from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas

FORMULARIO = "modelo_hemocomponentes.pdf"
ALTURA = 841.92  # as medidas abaixo vêm do topo da página

# Linhas da tabela de hemocomponentes: (rótulo, linha base de cima para baixo)
LINHAS_HEMO = [
    ("Concentrado de hemácias", 377.5),
    ("Concentrado de plaquetas", 390.5),
    ("Plasma fresco congelado", 403.5),
    ("Crioprecipitado", 417.0),
]
# Caixas de marcar: (x esquerdo, x direito, topo, base)
CAIXAS = {
    "enfermaria": (35.7, 44.4, 209.0, 217.3),
    "hospital": (529.9, 541.6, 213.0, 223.2),
    "masculino": (448.9, 460.7, 181.0, 191.2),
    "feminino": (472.1, 483.9, 181.2, 191.4),
    "Rotina": (380.8, 392.6, 324.3, 334.5),
    "Urgência": (458.9, 470.8, 324.5, 334.7),
    "Emergência": (544.8, 556.5, 325.1, 335.3),
}


def validar_cpf(texto):
  """Devolve o CPF formatado se for válido, senão None."""
  n = re.sub(r"\D", "", texto or "")
  if len(n) != 11 or n == n[0] * 11:
    return None
  for i in (9, 10):
    soma = sum(int(n[j]) * (i + 1 - j) for j in range(i))
    if int(n[i]) != (soma * 10 % 11) % 10:
      return None
  return f"{n[:3]}.{n[3:6]}.{n[6:9]}-{n[9:]}"


def ler_data(texto):
  """Aceita dd/mm/aaaa; devolve date ou None."""
  try:
    d = datetime.strptime((texto or "").strip(), "%d/%m/%Y").date()
  except ValueError:
    return None
  return d if d <= hoje() else None


def hoje():
  return datetime.now(ZoneInfo("America/Sao_Paulo")).date()


def calcular_idade(nasc):
  """Idade em anos; para menores de 2 anos, em meses (ex.: '8 m')."""
  h = hoje()
  anos = h.year - nasc.year - ((h.month, h.day) < (nasc.month, nasc.day))
  if anos >= 2:
    return str(anos)
  meses = (h.year - nasc.year) * 12 + h.month - nasc.month - (h.day < nasc.day)
  return f"{meses} m" if meses > 0 else "0 m"


def _texto(c, x, y_topo, texto, tamanho=8, centro=False, largura=None):
  texto = (texto or "").strip()
  if not texto:
    return
  if largura:  # reduz a letra até o texto caber no espaço do campo
    while tamanho > 5 and c.stringWidth(texto, "Helvetica", tamanho) > largura:
      tamanho -= 0.5
  c.setFont("Helvetica", tamanho)
  if centro:
    c.drawCentredString(x, ALTURA - y_topo, texto)
  else:
    c.drawString(x, ALTURA - y_topo, texto)


def _marcar(c, nome):
  x0, x1, y0, y1 = CAIXAS[nome]
  c.setLineWidth(1.2)
  m = 2.2
  c.line(x0 + m, ALTURA - y0 - m, x1 - m, ALTURA - y1 + m)
  c.line(x0 + m, ALTURA - y1 + m, x1 - m, ALTURA - y0 - m)


def gerar_pdf(d, caminho=FORMULARIO):
  buf = io.BytesIO()
  c = canvas.Canvas(buf, pagesize=(595.32, ALTURA))

  # Sempre preenchidos
  _texto(c, 80, 120, "Hospital Regional de Campo Maior")
  _texto(c, 422, 120, "Campo Maior - PI")
  _texto(c, 400, 215, "SUS")
  _marcar(c, "enfermaria")
  _marcar(c, "hospital")

  _texto(c, 35, 141, d.get("sus"), largura=120)
  _texto(c, 161, 141, d.get("endereco"), largura=410)
  _texto(c, 120, 157.5, d.get("nome"), 9, largura=440)
  _texto(c, 56, 187, d.get("cpf"), largura=118)
  nasc = [p.strip() for p in (d.get("nascimento") or "").split("/")]
  if len(nasc) == 3 and all(nasc):
    _texto(c, 215, 187, nasc[0].zfill(2), centro=True)
    _texto(c, 241.5, 187, nasc[1].zfill(2), centro=True)
    _texto(c, 272, 187, nasc[2], centro=True)
  _texto(c, 328, 187, d.get("idade"), largura=26)
  _texto(c, 381, 187, d.get("cor"), largura=25)
  if d.get("sexo") == "M":
    _marcar(c, "masculino")
  elif d.get("sexo") == "F":
    _marcar(c, "feminino")
  _texto(c, 522, 187, d.get("peso"), largura=30)
  _texto(c, 95, 203, d.get("mae"), largura=480)
  _texto(c, 216, 215, d.get("leito"), largura=26)
  _texto(c, 303, 215, d.get("prontuario"), largura=45)
  if d.get("indicacao"):
    _texto(c, 156, 239, d["indicacao"].upper())
  _texto(c, 96, 255.3, d.get("diagnostico"), largura=415)
  _texto(c, 541, 254, d.get("cid"), largura=36)
  _texto(c, 90, 315, d.get("hb"))
  _texto(c, 165, 315, d.get("ht"))
  _texto(c, 253, 315, d.get("plaquetas"))

  tipo = d.get("tipo")
  if tipo in CAIXAS:
    _marcar(c, tipo)
  elif tipo == "Programada":
    data = [p.strip() for p in (d.get("prog_data") or "").split("/")]
    if len(data) == 3 and all(data):
      _texto(c, 197, 334, data[0].zfill(2), centro=True)
      _texto(c, 223, 334, data[1].zfill(2), centro=True)
      _texto(c, 250, 334, data[2], centro=True)
    _texto(c, 303, 334, d.get("prog_hora"))

  for i, (_, y) in enumerate(LINHAS_HEMO):
    _texto(c, 201.8, y, d.get(f"quant{i}"), centro=True)
    _texto(c, 240.7, y, d.get(f"vol{i}"), centro=True)

  c.showPage()
  c.save()
  buf.seek(0)

  # A página precisa pertencer ao writer antes de receber o preenchimento
  saida = PdfWriter(clone_from=caminho)
  saida.pages[0].merge_page(PdfReader(buf).pages[0])
  bio = io.BytesIO()
  saida.write(bio)
  return bio.getvalue()


def pagina():
  st.header("🩸 Requisição de Hemocomponentes")
  st.caption(
      "Já preenchidos: Hospital Regional de Campo Maior, Campo Maior - PI,"
      " Convênio SUS, Enfermaria e Hospital marcados. Campos vazios ficam em"
      " branco para preenchimento à mão."
  )

  st.subheader("1. Paciente")
  ficha, v = leitor.carregar("hemo")
  st.caption("A ficha de prescrição não traz CPF, endereço, peso nem diagnóstico.")
  nome = st.text_input(
      "Nome do paciente: *", ficha.get("nome", ""), key=f"h_nome_{v}"
  ).strip().upper()
  mae = st.text_input(
      "Nome da mãe:", ficha.get("mae", ""), key=f"h_mae_{v}"
  ).strip().upper()
  c1, c2, c3 = st.columns(3)
  nascimento = c1.text_input(
      "Data de nascimento * (Ex: 12/05/1985):", ficha.get("nascimento", ""),
      key=f"h_nasc_{v}",
  ).strip()
  data_nasc = ler_data(nascimento)
  idade = calcular_idade(data_nasc) if data_nasc else ""
  c2.text_input("Idade (automática):", value=idade, disabled=True)
  sexo = c3.selectbox(
      "Sexo: *", ["", "M", "F"],
      index=["", "M", "F"].index(ficha.get("sexo", "")), key=f"h_sexo_{v}",
  )
  c4, c5, c6 = st.columns(3)
  peso = c4.text_input("Peso (kg):").strip()
  cor = c5.text_input("Cor:", max_chars=8).strip().upper()
  cpf = c6.text_input("CPF: *").strip()
  c7, c8 = st.columns(2)
  sus = c7.text_input(
      "Nº do cartão do SUS:", ficha.get("sus", ""), key=f"h_sus_{v}"
  ).strip()
  prontuario = c8.text_input(
      "Prontuário:", ficha.get("prontuario", ""), key=f"h_pront_{v}"
  ).strip()
  endereco = st.text_input("Endereço (Rua, Nº, Bairro, CEP, Cidade/UF):").strip().upper()
  leito = st.text_input(
      "Leito:", ficha.get("leito", ""), key=f"h_leito_{v}"
  ).strip().upper()

  st.subheader("2. Indicação")
  indicacao = st.selectbox(
      "Indicação da transfusão:", ["Deixar em branco", "Reserva Cirúrgica"]
  )
  c9, c10 = st.columns([3, 1])
  diagnostico = c9.text_input("Diagnóstico:").strip().upper()
  cid = c10.text_input("CID:").strip().upper()
  c11, c12, c13 = st.columns(3)
  hb = c11.text_input("Hb (g/dL):").strip()
  ht = c12.text_input("Ht (%):").strip()
  plaquetas = c13.text_input("Plaquetas (/mm³):").strip()

  tipo = st.selectbox(
      "Tipo de transfusão:",
      ["", "Programada", "Rotina", "Urgência", "Emergência"],
  )
  prog_data = prog_hora = ""
  if tipo == "Programada":
    c14, c15 = st.columns(2)
    prog_data = c14.text_input("Data programada (Ex: 12/12/2026):").strip()
    prog_hora = c15.text_input("Hora (Ex: 08:00):").strip()

  st.subheader("3. Hemocomponentes solicitados")
  dados = dict(
      nome=nome, mae=mae, nascimento=nascimento, idade=idade, sexo=sexo,
      peso=peso, cor=cor, cpf=cpf, sus=sus, prontuario=prontuario,
      endereco=endereco, leito=leito,
      indicacao="" if indicacao == "Deixar em branco" else indicacao,
      diagnostico=diagnostico, cid=cid, hb=hb, ht=ht, plaquetas=plaquetas,
      tipo=tipo, prog_data=prog_data, prog_hora=prog_hora,
  )
  for i, (rotulo, _) in enumerate(LINHAS_HEMO):
    a, b, e = st.columns([3, 1, 1])
    a.write(rotulo)
    dados[f"quant{i}"] = b.text_input("Quant.", key=f"q{i}", label_visibility="collapsed", placeholder="Quant.").strip()
    dados[f"vol{i}"] = e.text_input("Volume", key=f"v{i}", label_visibility="collapsed", placeholder="Volume").strip()

  st.caption("Assinatura, carimbo, avaliação de risco para TACO e demais campos ficam para o médico.")
  if st.button("📦 Gerar Requisição (.PDF)", type="primary"):
    cpf_ok = validar_cpf(cpf)
    faltando = [
        t for t, ok in [
            ("Nome do paciente", bool(nome)),
            ("CPF válido (11 dígitos)", bool(cpf_ok)),
            ("Data de nascimento válida (dd/mm/aaaa)", bool(data_nasc)),
            ("Sexo", bool(sexo)),
        ] if not ok
    ]
    if faltando:
      st.error("Preencha corretamente: " + "; ".join(faltando) + ".")
    else:
      dados["cpf"] = cpf_ok
      dados["nascimento"] = data_nasc.strftime("%d/%m/%Y")
      st.success("✨ Requisição gerada com sucesso!")
      st.download_button(
          "📥 Baixar Requisição de Transfusão (.PDF)",
          gerar_pdf(dados),
          file_name=f"Requisicao_Transfusao_{nome.lower().replace(' ', '_')}.pdf",
          mime="application/pdf",
      )
