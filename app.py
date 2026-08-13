import io
import json
import os
import smtplib
from datetime import datetime
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
import streamlit as st

# ===============================================================
# CONFIGURAÇÕES DE E-MAIL E CONTROLE
# ===============================================================
EMAIL_INSTITUTO = "umnovoolharinstituto@gmail.com"
SENHA_EMAIL_APP = "hfkw hiez nnew qdwo"
ARQUIVO_CONTROLE = "numeros_usados.json"


# Funções do Controle de Numeração
def carregar_numeros_usados():
    if os.path.exists(ARQUIVO_CONTROLE):
        try:
            with open(ARQUIVO_CONTROLE, "r", encoding="utf-8") as f:
                return set(json.load(f))
        except Exception:
            return set()
    return set()


def salvar_numero_usado(numero_int):
    usados = carregar_numeros_usados()
    usados.add(numero_int)
    with open(ARQUIVO_CONTROLE, "w", encoding="utf-8") as f:
        json.dump(list(usados), f)


def obter_proximo_numero():
    usados = carregar_numeros_usados()
    for i in range(1, 1001):
        if i not in usados:
            return i
    return None


# Função para enviar cópia por E-mail
def enviar_copia_email(dados, valor_str, num_recibo_str, doc_buffer):
    try:
        msg = MIMEMultipart()
        msg["From"] = EMAIL_INSTITUTO
        msg["To"] = EMAIL_INSTITUTO
        msg["Subject"] = (
            f"Novo Termo e Recibo Emitido - Nº {num_recibo_str}/2026 -"
            f" {dados.get('nome')}"
        )

        corpo_email = f"""
Olá, Equipe do Instituto Um Novo Olhar!

Um novo Termo de Doação e Recibo foi emitido através do formulário web.

--- DETALHES DA EMISSÃO ---
• Termo/Recibo Nº: {num_recibo_str}/2026
• Doador: {dados.get('nome')}
• Documento (CPF/CNPJ): {dados.get('documento')}
• E-mail: {dados.get('email')}
• Telefone/WhatsApp: {dados.get('whatsapp')}
• Cidade/UF: {dados.get('cidade_uf')}
• Valor: {valor_str}
• Autorização Cláusula 8ª (Divulgação): {dados.get('divulgacao')}
• Data/Hora da Emissão: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}

A via em Word gerada foi anexada a este e-mail para arquivamento e registro contábil.
"""
        msg.attach(MIMEText(corpo_email, "plain"))

        nome_arquivo = (
            f"Termo_Recibo_{num_recibo_str}_2026_{dados.get('nome').replace(' ', '_')}.docx"
        )
        part = MIMEApplication(doc_buffer.getvalue(), Name=nome_arquivo)
        part["Content-Disposition"] = f'attachment; filename="{nome_arquivo}"'
        msg.attach(part)

        server = smtplib.SMTP("smtp.gmail.com", 587)
        server.starttls()
        senha_limpa = SENHA_EMAIL_APP.replace(" ", "")
        server.login(EMAIL_INSTITUTO, senha_limpa)
        server.send_message(msg)
        server.quit()
        return True
    except Exception as e:
        print(f"Erro ao enviar e-mail: {e}")
        return False


# Função para gerar o documento Word
def gerar_word(dados, valor_str, num_recibo_str):
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.4)
        section.bottom_margin = Inches(0.4)
        section.left_margin = Inches(0.4)
        section.right_margin = Inches(0.4)

    data_hoje = datetime.now().strftime("%d/%m/%Y")

    if "AUTORIZO a divulgação" in dados.get("divulgacao", ""):
        clausula_8_texto = (
            "( X ) AUTORIZO a divulgação do meu nome/razão social.\n(   ) NÃO"
            " AUTORIZO a divulgação do meu nome/razão social."
        )
    else:
        clausula_8_texto = (
            "(   ) AUTORIZO a divulgação do meu nome/razão social.\n( X ) NÃO"
            " AUTORIZO a divulgação do meu nome/razão social."
        )

    # CABEÇALHO TERMO
    p_h1 = doc.add_paragraph()
    p_h1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_h1.paragraph_format.space_after = Pt(1)
    run_h1 = p_h1.add_run(
        "===============================================================\n"
        "TERMO DE DOAÇÃO E ACEITE\n"
        f"TERMO Nº {num_recibo_str}/2026\n"
        "==============================================================="
    )
    run_h1.font.name = "Calibri"
    run_h1.font.size = Pt(9.5)
    run_h1.font.bold = True

    # CORPO TERMO
    p_termo = doc.add_paragraph()
    p_termo.paragraph_format.space_after = Pt(2)
    p_termo.paragraph_format.line_spacing = 1.0

    corpo_termo_texto = f"""Pelo presente instrumento particular, de um lado:

1. DOADOR(A):
• Nome/Razão Social: {dados.get('nome', '')}
• CPF/CNPJ: {dados.get('documento', '')}
• Cidade/UF: {dados.get('cidade_uf', '')}
• E-mail: {dados.get('email', '')} | Telefone/WhatsApp: {dados.get('whatsapp', '')}

2. INSTITUIÇÃO DONATÁRIA:
INSTITUTO UM NOVO OLHAR, CNPJ nº 44.335.570/0001-08, com sede à Rua Dr. Eduardo de Souza Aranha, 99 – Vila Conceição - São Paulo/SP, neste ato representado por Carla Góes Souza Sallet, RG nº **.911.918-*, CPF nº ***.563.135-**, doravante denominado INSTITUTO;

resolvem celebrar o presente TERMO DE DOAÇÃO E ACEITE, mediante as cláusulas seguintes:

CLÁUSULA 1ª – DO OBJETO: O(A) DOADOR(A) doa ao INSTITUTO o valor de {valor_str}, destinando-o ao desenvolvimento de suas atividades sociais.
CLÁUSULA 2ª – DA FORMA DE PAGAMENTO: A doação será via PIX/Transferência Bancária para conta de titularidade do INSTITUTO. Valor: {valor_str}. Data: {data_hoje}.
CLÁUSULA 3ª – DO ACEITE DA DOAÇÃO: O INSTITUTO aceita a doação e reconhece o recebimento após confirmação do crédito bancário, formalizado via Recibo nº {num_recibo_str}/2026.
CLÁUSULA 4ª – DA DESTINAÇÃO DOS RECURSOS: Os recursos serão aplicados em ações institucionais.
CLÁUSULA 5ª – DA GRATUIDADE: Doação realizada sem contraprestação comercial ou de serviços.
CLÁUSULA 6ª – DA LEI DE INCENTIVO À CULTURA: Doação direta via PIX, não enquadrada na Lei Rouanet (Lei nº 8.313/1991).
CLÁUSULA 7ª – DA TRANSPARÊNCIA: O INSTITUTO manterá registro contábil deste termo, comprovante e recibo.
CLÁUSULA 8ª – DA DIVULGAÇÃO DO DOADOR:
{clausula_8_texto}
CLÁUSULA 9ª – DA PRESTAÇÃO DE INFORMAÇÕES: Informações fornecidas mediante solicitação.
CLÁUSULA 10ª – DA ORIGEM DOS RECURSOS: O(A) DOADOR(A) declara origem lícita dos recursos.
CLÁUSULA 11ª – DA DOCUMENTAÇÃO: Integram este ato: Termo nº {num_recibo_str}/2026 e Recibo nº {num_recibo_str}/2026.
CLÁUSULA 12ª – DA VIGÊNCIA: Vigência a partir da data de assinatura.
CLÁUSULA 13ª – DO FORO: Foro da comarca de São Paulo/SP.

São Paulo, {data_hoje}.

________________________________________                                  ________________________________________
{dados.get('nome', 'DOADOR(A)')}                                                          INSTITUTO UM NOVO OLHAR
CNPJ/CPF: {dados.get('documento', '')}                                                  CNPJ: 44.335.570/0001-08

----------------------------------------------------------------------------------------------------------------------------------"""

    run_body = p_termo.add_run(corpo_termo_texto)
    run_body.font.name = "Calibri"
    run_body.font.size = Pt(8.5)

    # CABEÇALHO RECIBO
    p_h2 = doc.add_paragraph()
    p_h2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_h2.paragraph_format.space_before = Pt(4)
    p_h2.paragraph_format.space_after = Pt(2)
    run_h2 = p_h2.add_run(
        "===============================================================\n"
        f"RECIBO DE DOAÇÃO Nº {num_recibo_str}/2026\n"
        f"VALOR: {valor_str}\n"
        "==============================================================="
    )
    run_h2.font.name = "Calibri"
    run_h2.font.size = Pt(9.5)
    run_h2.font.bold = True

    # CORPO RECIBO
    p_recibo = doc.add_paragraph()
    p_recibo.paragraph_format.space_after = Pt(2)
    p_recibo.paragraph_format.line_spacing = 1.0

    corpo_recibo_texto = f"""O INSTITUTO UM NOVO OLHAR, CNPJ nº 44.335.570/0001-08, representado por Carla Góes Souza Sallet, declara ter recebido de {dados.get('nome', '')}, CPF/CNPJ nº {dados.get('documento', '')}, a quantia de {valor_str}, mediante transferência eletrônica em {data_hoje}.

A importância refere-se à DOAÇÃO VOLUNTÁRIA E GRATUITA vinculada ao Termo nº {num_recibo_str}/2026, sem contraprestação de bens ou serviços e sem enquadramento de incentivo fiscal da Lei Rouanet (Lei nº 8.313/1991).

São Paulo, {data_hoje}.

_____________________________________________
INSTITUTO UM NOVO OLHAR
CNPJ: 44.335.570/0001-08"""

    run_rec = p_recibo.add_run(corpo_recibo_texto)
    run_rec.font.name = "Calibri"
    run_rec.font.size = Pt(8.5)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


# ===============================================================
# INTERFACE DO USUÁRIO
# ===============================================================
st.set_page_config(
    page_title="Gerador de Termo e Recibo - Instituto Um Novo Olhar",
    layout="centered",
)

st.title("🤝 Instituto Um Novo Olhar")
st.subheader("Formulário de Doação e Controle de Documentos Contábeis")

proximo_num = obter_proximo_numero()
usados_set = carregar_numeros_usados()

st.markdown("### 🔢 Controle de Recibo / Termo")
if proximo_num is None:
    st.error("⚠️ O limite de 1.000 recibos foi atingido!")
    st.stop()

st.info(
    f"📌 Próximo número disponível para emissão: **{proximo_num:03d}/2026**"
    f" (Recibos já emitidos: {len(usados_set)}/1000)"
)

opcao_num = st.radio(
    "Modo de numeração:",
    ["Usar número sequencial automático", "Inserir número manualmente"],
    key="mod_num",
)

if opcao_num == "Usar número sequencial automático":
    numero_selecionado = proximo_num
else:
    numero_input = st.number_input(
        "Digite o número desejado (1 a 1000):",
        min_value=1,
        max_value=1000,
        value=proximo_num,
        key="num_manual",
    )
    if numero_input in usados_set:
        st.error(
            f"❌ O número {numero_input:03d} JÁ FOI UTILIZADO e não pode ser"
            " duplicado! Escolha outro número."
        )
        st.stop()
    numero_selecionado = int(numero_input)

str_numero = f"{numero_selecionado:03d}"

tipo_pessoa = st.radio(
    "Selecione o perfil do Doador:",
    ["Pessoa Física (Cadastro A)", "Pessoa Jurídica (Cadastro B)"],
    key="tipo_pess",
)

# SELEÇÃO DO VALOR (fora do form para redefinir a tela no momento da escolha)
st.markdown("### 💰 Valor da Doação")
opcoes_valores = {
    "Apoio individual - R$ 50,00": "R$ 50,00 (cinquenta reais)",
    "Amigo do Projeto - R$ 100,00": "R$ 100,00 (cem reais)",
    "Parceiro de Proteção - R$ 500,00": "R$ 500,00 (quinhentos reais)",
    "Parceiro de Educação - R$ 1.000,00": "R$ 1.000,00 (um mil reais)",
    "Parceiro de uma Escola - R$ 5.000,00": "R$ 5.000,00 (cinco mil reais)",
    "Parceiro de Impacto - R$ 10.000,00": "R$ 10.000,00 (dez mil reais)",
    "Patrocinador - R$ 25.000,00 a R$ 100.000,00": "Personalizado",
    "Patrocínio integral - R$ 199.722,60": (
        "R$ 199.722,60 (cento e noventa e nove mil, setecentos e vinte e dois"
        " reais e sessenta centavos)"
    ),
    "Outro Valor": "Outro",
}

opcao_selecionada = st.selectbox(
    "Selecione o plano de apoio:",
    list(opcoes_valores.keys()),
    key="val_select",
)

val_livre_num = ""
val_livre_extenso = ""

if (
    "Personalizado" in opcoes_valores[opcao_selecionada]
    or opcoes_valores[opcao_selecionada] == "Outro"
):
    val_livre_num = st.text_input(
        "Digite o valor desejado (ex: R$ 250,00):", key="v_inp"
    )
    val_livre_extenso = st.text_input(
        "Digite o valor por extenso (ex: doiscentos e cinquenta reais):", key="v_ext"
    )

# INÍCIO DO FORMULÁRIO DE CADASTRO
with st.form(key="formulario_doacao"):
    dados = {}

    if tipo_pessoa == "Pessoa Física (Cadastro A)":
        st.markdown("### Cadastro A – Pessoa Física")
        dados["nome"] = st.text_input("Nome Completo", key="pf_nome")
        dados["documento"] = st.text_input("CPF", key="pf_doc")
        dados["whatsapp"] = st.text_input("WhatsApp", key="pf_wsp")
        dados["email"] = st.text_input("E-mail", key="pf_eml")
        dados["cidade_uf"] = st.text_input("Cidade/Estado", key="pf_cid")
        dados["frequencia"] = st.selectbox(
            "Frequência da doação",
            ["Única", "Mensal", "Trimestral", "Anual"],
            key="pf_freq",
        )
        dados["forma_pagamento"] = st.selectbox(
            "Forma de doação",
            ["PIX", "Transferência Bancária"],
            key="pf_pag",
        )
    else:
        st.markdown("### Cadastro B – Pessoa Jurídica")
        dados["nome"] = st.text_input("Razão Social", key="pj_nome")
        dados["nome_fantasia"] = st.text_input("Nome Fantasia", key="pj_fantasia")
        dados["documento"] = st.text_input("CNPJ", key="pj_doc")
        dados["responsavel"] = st.text_input("Nome do Responsável", key="pj_resp")
        dados["cargo"] = st.text_input("Cargo", key="pj_cargo")
        dados["whatsapp"] = st.text_input("WhatsApp", key="pj_wsp")
        dados["email"] = st.text_input("E-mail Corporativo", key="pj_eml")
        dados["cidade_uf"] = st.text_input("Cidade/Estado", key="pj_cid")
        dados["segmento"] = st.text_input("Segmento da Empresa", key="pj_seg")

        st.markdown("#### Interesses de Parceria")
        dados["tipo_parceria"] = st.multiselect(
            "Tipo de Parceria / Interesse",
            [
                "Interesse em incentivo fiscal",
                "Interesse em patrocínio institucional",
                "Interesse em apoiar uma ação específica",
            ],
            key="pj_parc",
        )

    st.markdown("### 📢 Cláusula 8ª – Divulgação do Doador")
    dados["divulgacao"] = st.radio(
        "Autorização de divulgação do nome/razão social:",
        ["AUTORIZO a divulgação", "NÃO AUTORIZO a divulgação"],
        key="claus8_radio",
    )

    btn_enviar = st.form_submit_button("📄 Gerar e Emitir Termo/Recibo")

# Definição do texto final do valor
if (
    "Personalizado" in opcoes_valores[opcao_selecionada]
    or opcoes_valores[opcao_selecionada] == "Outro"
):
    if val_livre_extenso.strip():
        valor_str = f"{val_livre_num} ({val_livre_extenso})"
    else:
        valor_str = val_livre_num
else:
    valor_str = opcoes_valores[opcao_selecionada]

# Processamento pós-clique
if btn_enviar:
    nome_validar = dados.get("nome", "").strip()
    doc_validar = dados.get("documento", "").strip()

    if not nome_validar or not doc_validar:
        st.error("Por favor, preencha pelo menos o Nome/Razão Social e o CPF/CNPJ.")
    elif (
        ("Personalizado" in opcoes_valores[opcao_selecionada] or opcoes_valores[opcao_selecionada] == "Outro")
        and not val_livre_num.strip()
    ):
        st.error("Por favor, digite o valor que deseja doar.")
    else:
        file_buffer = gerar_word(dados, valor_str, str_numero)
        salvar_numero_usado(numero_selecionado)
        email_enviado = enviar_copia_email(
            dados, valor_str, str_numero, file_buffer
        )

        st.success(
            f"✅ Recibo e Termo Nº **{str_numero}/2026** gerados com sucesso!"
        )

        if email_enviado:
            st.info(
                "📧 Uma cópia em Word com os detalhes do aceite foi enviada"
                f" para {EMAIL_INSTITUTO}."
            )
        else:
            st.warning(
                "⚠️ O documento foi gerado localmente, mas não foi possível"
                " enviar o e-mail automático."
            )

        st.download_button(
            label=f"⬇️ Baixar Via do Doador - Termo e Recibo {str_numero}_2026 (.docx)",
            data=file_buffer,
            file_name=(
                f"Termo_Recibo_{str_numero}_2026_{nome_validar.replace(' ', '_')}.docx"
            ),
            mime=(
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            ),
        )