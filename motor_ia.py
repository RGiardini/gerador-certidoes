import os
import json
import time
import base64
import smtplib
from io import BytesIO
from PIL import Image
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
import anthropic
from groq import Groq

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


def transcrever_audio_groq(audio_bytes, audio_mime="audio/wav", groq_api_key=None):
    """Transcreve o áudio do Oficial usando Whisper via Groq."""
    chave = groq_api_key or os.environ.get("GROQ_API_KEY")
    if not chave:
        raise ValueError("Para usar áudio com o Claude, configure a variável GROQ_API_KEY no Render.")

    ext = "ogg" if "ogg" in audio_mime else "wav"
    client_groq = Groq(api_key=chave)
    transcricao = client_groq.audio.transcriptions.create(
        file=(f"relato.{ext}", audio_bytes),
        model="whisper-large-v3-turbo",
        language="pt"
    )
    return transcricao.text


def extrair_dados_ia(api_key: str, foto_bytes=None, foto_mime="image/jpeg", audio_bytes=None, audio_mime="audio/wav", groq_api_key=None):
    """
    Recebe foto do mandado, áudio do relato do Oficial ou ambos.
    Retorna um dicionário (JSON) pronto para preencher o app_2.py ou o bot do Telegram.
    """
    client = anthropic.Anthropic(api_key=api_key, timeout=60.0)

    texto_audio = ""
    if audio_bytes:
        texto_audio = transcrever_audio_groq(audio_bytes, audio_mime, groq_api_key)

    prompt = f"""
    Você é um assistente jurídico especializado em auxiliar Oficiais de Justiça do TJMG.
    Analise os dados enviados (pode haver uma FOTO de um mandado judicial, a TRANSCRIÇÃO de um áudio com o relato da diligência, ou AMBOS).
    Extraia as informações e retorne EXCLUSIVAMENTE um JSON válido (sem blocos de código markdown, sem texto antes ou depois) com a estrutura abaixo.
    Se algum campo não for mencionado, deixe como string vazia "" ou lista vazia [].

    Regras importantes:
    - "mandado": extraia EXCLUSIVAMENTE o número do mandado (geralmente um número curto como "1", "01", "2", identificado como "Mandado nº" ou "Nº do Mandado"). NUNCA utilize o campo "Nosso Número" (ex: "510726-1") como número do mandado. Se não houver número do mandado visível, deixe "".
    - "processo": apenas a parte inicial antes do ano, mantendo o hífen antes dos dois dígitos verificadores (ex: se for 5001234-56.2026.8.13.0245, coloque "5001234-56").
    - "ano": apenas os 4 dígitos do ano do processo (ex: "2026").
    - "comarca": os últimos 4 dígitos do processo (ex: "0245").
    - "endereco": coloque APENAS a Rua/Logradouro, número (e complemento como apto/bloco, se houver) e bairro. NÃO inclua cidade, estado, CEP nem pontos de referência.
    - "tipo_certidao": escolha estritamente entre "Certidão Negativa Detalhada", "Certidão Positiva", "Certidão Positiva por Hora Certa", ou "" se não houver relato informando o desfecho.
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

    if texto_audio:
        prompt += f"\n\nTRANSCRIÇÃO DO ÁUDIO DO OFICIAL:\n{texto_audio}"

    conteudo_mensagem = []
    if foto_bytes:
        foto_otimizada = comprimir_imagem(foto_bytes)
        foto_b64 = base64.standard_b64encode(foto_otimizada).decode("utf-8")
        conteudo_mensagem.append({
            "type": "image",
            "source": {
                "type": "base64",
                "media_type": "image/jpeg",
                "data": foto_b64,
            },
        })

    conteudo_mensagem.append({"type": "text", "text": prompt})

    modelos_para_tentar = ["claude-haiku-5-5", "claude-sonnet-5-5"]
    ultimo_erro = None

    for modelo in modelos_para_tentar:
        for tentativa in range(2):
            try:
                resposta = client.messages.create(
                    model=modelo,
                    max_tokens=4000,
                    messages=[{"role": "user", "content": conteudo_mensagem}],
                )
                texto_resp = ""
                for bloco in resposta.content:
                    if bloco.type == "text":
                        texto_resp = bloco.text.strip()
                        break

                if not texto_resp:
                    raise ValueError("A IA não retornou texto na resposta.")

                # Remove marcações json caso o modelo inclua
                if texto_resp.startswith(""):
                    texto_resp = texto_resp.split("```")[1]
                    if texto_resp.startswith("json"):
                        texto_resp = texto_resp[4:]
                return json.loads(texto_resp.strip())
            except Exception as e:
                ultimo_erro = e
                erro_str = str(e)
                if ("529" in erro_str or "503" in erro_str or "overloaded" in erro_str.lower()) and tentativa == 0:
                    time.sleep(2)
                    continue
                if "404" in erro_str or "529" in erro_str or "overloaded" in erro_str.lower():
                    break
                raise e

    raise ultimo_erro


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