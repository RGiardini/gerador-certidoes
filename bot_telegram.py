import os
import uuid
import datetime
from io import BytesIO
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt, Cm
from supabase import create_client
from telegram import Update
from telegram.ext import ApplicationBuilder, MessageHandler, CommandHandler, ContextTypes, filters
from motor_ia import extrair_dados_ia

# Configurações via variáveis de ambiente
TELEGRAM_TOKEN = os.environ["TELEGRAM_BOT_TOKEN"]
GEMINI_API_KEY = os.environ["GEMINI_API_KEY"]
SUPABASE_URL = os.environ["SUPABASE_URL"]
SUPABASE_KEY = os.environ["SUPABASE_KEY"]
CPF_OFICIAL = os.environ.get("CPF_OFICIAL_BOT", "05042687670") # Seu CPF cadastrado no sistema

supabase = create_client(SUPABASE_URL, SUPABASE_KEY)
fotos_pendentes = {} # Guarda a última foto enviada por chat_id


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "⚖️ Bot de Certidões pronto!\n\n"
        "1. Envie a FOTO do mandado.\n"
        "2. Em seguida, envie um ÁUDIO narrando o que ocorreu.\n\n"
        "Vou gerar o Word, te enviar aqui na hora e salvar na sua nuvem."
    )


async def receber_foto(update: Update, context: ContextTypes.DEFAULT_TYPE):
    foto = update.message.photo[-1]
    arquivo = await foto.get_file()
    foto_bytes = await arquivo.download_as_bytearray()
    fotos_pendentes[update.effective_chat.id] = bytes(foto_bytes)
    await update.message.reply_text("📸 Foto recebida! Agora envie o áudio narrando o ocorrido.")


async def receber_audio(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    await update.message.reply_text("⏳ Processando foto e áudio com IA...")

    voz = update.message.voice or update.message.audio
    arquivo_voz = await voz.get_file()
    audio_bytes = bytes(await arquivo_voz.download_as_bytearray())
    foto_bytes = fotos_pendentes.pop(chat_id, None)

    try:
        dados = extrair_dados_ia(
            api_key=GEMINI_API_KEY,
            foto_bytes=foto_bytes,
            foto_mime="image/jpeg",
            audio_bytes=audio_bytes,
            audio_mime="audio/ogg"
        )

        # Busca dados do perfil no Supabase
        res_u = supabase.table("banco_usuarios").select("*").eq("usuario", CPF_OFICIAL).execute()
        u = res_u.data[0]
        hoje = datetime.datetime.utcnow() - datetime.timedelta(hours=3)
        meses = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"]

        # Monta o documento Word padrão
        doc = Document()
        style = doc.styles['Normal']; style.font.name = 'Times New Roman'; style.font.size = Pt(12)
        style.paragraph_format.line_spacing = 1.5

        try:
            cab = supabase.storage.from_("imagens_sistema").download("cabecalho.png")
            p_cab = doc.add_paragraph(); p_cab.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cab.add_run().add_picture(BytesIO(cab), width=Cm(16))
        except Exception:
            pass

        proc = dados.get("processo", "")
        ano = dados.get("ano") or str(hoje.year)
        comarca = dados.get("comarca") or "0245"
        if proc:
            doc.add_paragraph(f"Processo: {proc}.{ano}.8.13.{comarca}")
        if dados.get("mandado"):
            doc.add_paragraph(f"Mandado nº: {dados['mandado']}")

        titulo = (dados.get("tipo_certidao") or "CERTIDÃO").upper()
        p_t = doc.add_paragraph(); r_t = p_t.add_run(titulo); r_t.bold = True; r_t.font.size = Pt(16)
        p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Texto resumido baseado na extração (você pode expandir com as mesmas regras do app_2.py)
        motivos_txt = ", ".join(dados.get("motivos", []))
        info_txt = ", ".join(dados.get("info_informante", []))
        texto = f"Certifico que, em cumprimento ao presente mandado, dirigi-me ao endereço {dados.get('endereco') or 'indicado'}, em face de {dados.get('pessoa') or 'pessoa procurada'}."
        if motivos_txt: texto += f" Motivos observados: {motivos_txt}."
        if dados.get("nome_informante") or info_txt:
            texto += f" Informações colhidas ({dados.get('nome_informante') or 'informante'}): {info_txt}."
        if dados.get("observacoes"): texto += f" {dados['observacoes']}"

        p_corpo = doc.add_paragraph(texto)
        p_corpo.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_corpo.paragraph_format.first_line_indent = Pt(35.4)

        doc.add_paragraph("Devolvo o mandado para os devidos fins. Dou fé.").alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph(f"{u['cidade']}/{u['estado']}, {hoje.day} de {meses[hoje.month-1]} de {hoje.year}.").alignment = WD_ALIGN_PARAGRAPH.CENTER

        try:
            ass = supabase.storage.from_("assinaturas_usuarios").download(f"{CPF_OFICIAL}.png")
            p_a = doc.add_paragraph(); p_a.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_a.add_run().add_picture(BytesIO(ass), width=Cm(5))
        except Exception:
            pass

        p_rod = doc.add_paragraph(); p_rod.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_n = p_rod.add_run(f"{u['nome']}\n"); r_n.bold = True; r_n.font.size = Pt(8)
        r_c = p_rod.add_run(f"{u['cargo']}\n{u['matricula']}"); r_c.font.size = Pt(8)

        buf = BytesIO(); doc.save(buf); buf.seek(0)
        docx_bytes = buf.getvalue()

        nome_arq = f"Bot_Certidao_{proc}_{hoje.strftime('%d-%m-%Y_%Hh%Mm')}_{uuid.uuid4().hex[:4]}.docx"

        # 1. Salva no Supabase (aparece em "Minhas Certidões" para baixar em ZIP)
        supabase.storage.from_("certidoes_usuarios").upload(
            file=docx_bytes,
            path=f"{CPF_OFICIAL}/{nome_arq}",
            file_options={"content-type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}
        )

        # 2. Envia o arquivo pronto no Telegram
        await update.message.reply_document(
            document=BytesIO(docx_bytes),
            filename=nome_arq,
            caption="✅ Certidão gerada e salva na nuvem (aba Minhas Certidões)!"
        )

    except Exception as e:
        await update.message.reply_text(f"❌ Erro ao gerar certidão: {e}")


if __name__ == "__main__":
    app = ApplicationBuilder().token(TELEGRAM_TOKEN).build()
    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(MessageHandler(filters.PHOTO, receber_foto))
    app.add_handler(MessageHandler(filters.VOICE | filters.AUDIO, receber_audio))
    print("Bot rodando...")
    app.run_polling()