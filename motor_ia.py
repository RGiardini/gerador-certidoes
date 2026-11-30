import os
import json
import time
import smtplib
from io import BytesIO
from PIL import Image
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from google import genai
from google.genai import types

# Listas exatas do app_2.py para a IA marcar os checkboxes corretos
MOTIVOS_LIST = [
    "local fechado", "número não localizado", "ap/bloco não localizado",
    "local inabitado", "rua/av não localizada", "são insuficientes para saldar o débito",
    "guarnecem a residência amparados pela Lei 8.009/90",
    "sem condições psíquicas de entender conteúdo mandado", "impossibilidade de localizar bens"
]

RELACOES_LIST = [
    "morador", "proprietário", "inquilino", "funcionário", "vizinho", "pai", "mãe",
    "padrasto", "madrasta", "filho", "irmão", "tio", "avô(ó)", "neto", "sobrinho",
    "primo", "transeunte", "viúvo", "esposo", "companheiro", "sogro", "enteado",
    "genro", "nora", "cunhado", "concunhado", "amigo", "porteiro"
]

INFO_INFORMANTES_LIST = [
    "mudou-se", "não trabalha no local", "não conhece a pessoa", "não reside no local",
    "dificilmente fica ali", "antigo inquilino", "rotatividade de inquilinos",
    "trabalha em tempo integral", "transferido", "faliu", "aparece esporadicamente",
    "está viajando", "antigo morador", "repassado a terceiros", "encontra-se preso",
    "não exerce atividades", "utiliza endereço para correspondências", "antigo proprietário",
    "internado", "faleceu", "mesma rua outro bairro"
]

NAO_SABE_LIST = [
    "endereço completo", "o paradeiro da mesma", "o dia/horário exato para encontrá-lo(a)",
    "telefone", "dia/horário de retorno", "o presídio", "dados do óbito",
    "previsão de alta", "o paradeiro do bem procurado"
]


def comprimir_imagem(foto_bytes, max_lado=1024):
    """Reduz o peso da foto do celular para acelerar o envio à IA."""
    img = Image.open(BytesIO(foto_bytes))
    img.thumbnail((max_lado, max_lado))
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    buf = BytesIO()
    img.save(buf, format="JPEG", quality=80)
    return buf.getvalue()


def extrair_dados_ia(api_key: str, foto_bytes=None, foto_mime="image/jpeg", audio_bytes=None, audio_mime="audio/wav"):
    """
    Recebe foto do mandado, áudio do relato do Oficial ou ambos.
    Retorna um dicionário (JSON) pronto para preencher o app_2.py ou o bot do Telegram.
    """
    # Limite de 60 segundos (60000 ms) para dar folga à API em horários de pico
    client = genai.Client(
        api_key=api_key,
        http_options=types.HttpOptions(timeout=60000)
    )

    prompt = f"""
    Você é um assistente jurídico especializado em auxiliar Oficiais de Justiça do TJMG.
    Analise os arquivos enviados (pode haver uma FOTO de um mandado judicial, um ÁUDIO com o relato da diligência, ou AMBOS).
    Extraia as informações e retorne EXCLUSIVAMENTE um JSON válido com a estrutura abaixo.
    Se algum campo não for mencionado na foto nem no áudio, deixe como string vazia "" ou lista vazia [].

    Regras importantes:
    - "processo": apenas a parte inicial antes do ano (ex: se for 5001234-56.2026.8.13.0245, coloque "5001234-56").
    - "ano": apenas os 4 dígitos do ano do processo (ex: "2026").
    - "comarca": os últimos 4 dígitos do processo (ex: "0245").
    - "tipo_certidao": escolha estritamente entre "Certidão Negativa Detalhada", "Certidão Positiva", "Certidão Positiva por Hora Certa", ou "" se não houver áudio informando o desfecho.
    - "d1", "d2", "d3": formato "dd/mm". "h1", "h2", "h3": formato "HH:MM".
    - "motivos": escolha APENAS itens exatos desta lista: {MOTIVOS_LIST}
    - "relacoes": escolha APENAS itens exatos desta lista: {RELACOES_LIST}
    - "info_informante": escolha APENAS itens exatos desta lista: {INFO_INFORMANTES_LIST}
    - "nao_sabe": escolha APENAS itens exatos desta lista: {NAO_SABE_LIST}

    Formato JSON obrigatório:
    {{
        "mandado": "",
        "processo": "",
        "ano": "",
        "comarca": "",
        "endereco": "",
        "pessoa": "",
        "tipo_certidao": "",
        "d1": "", "h1": "",
        "d2": "", "h2": "",
        "d3": "", "h3": "",
        "motivos": [],
        "nome_informante": "",
        "relacoes": [],
        "info_informante": [],
        "nao_sabe": [],
        "sabe_tel": "",
        "sabe_end": "",
        "observacoes": "",
        "hc_nome_terceiro": "",
        "hc_relacao": "",
        "hc_data_retorno": "",
        "hc_hora_retorno": ""
    }}
    """

    conteudos = [prompt]
    if foto_bytes:
        foto_otimizada = comprimir_imagem(foto_bytes)
        conteudos.append(types.Part.from_bytes(data=foto_otimizada, mime_type="image/jpeg"))
    if audio_bytes:
        conteudos.append(types.Part.from_bytes(data=audio_bytes, mime_type=audio_mime))

    for tentativa in range(3):
        try:
            resposta = client.models.generate_content(
                model="gemini-3.8-flash",
                contents=conteudos,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    temperature=0.1,
                )
            )
            return json.loads(resposta.text)
        except Exception as e:
            if ("503" in str(e) or "504" in str(e)) and tentativa < 2:
                time.sleep(2)
                continue
            raise e


def enviar_email_certidao(remetente, senha_app, destinatario, nome_arquivo, arquivo_bytes):
    """Envia a certidão gerada como anexo para o e-mail do Oficial."""
    msg = MIMEMultipart()
    msg['From'] = remetente
    msg['To'] = destinatario
    msg['Subject'] = f"Certidão Gerada - {nome_arquivo}"

    corpo = "Segue em anexo a certidão gerada automaticamente pelo Sistema de Certidões."
    msg.attach(MIMEText(corpo, 'plain'))

    anexo = MIMEApplication(arquivo_bytes, Name=nome_arquivo)
    anexo['Content-Disposition'] = f'attachment; filename="{nome_arquivo}"'
    msg.attach(anexo)

    with smtplib.SMTP_SSL('smtp.gmail.com', 465) as server:
        server.login(remetente, senha_app)
        server.send_message(msg)