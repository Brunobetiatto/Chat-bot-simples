import speech_recognition as sr
import openpyxl
import webbrowser
import os
from langchain_ollama import OllamaLLM
import urllib.parse
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

# === Configuração ===
FILENAME = "lista_compras.xlsx"
llm = OllamaLLM(model="llama3")  # usa LLaMA3 local pelo Ollama

# === Inicializa planilha Excel ===
def init_excel():
    if not os.path.exists(FILENAME):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Compras"
        ws.append(["Produto"])
        wb.save(FILENAME)

def add_item(item):
    wb = openpyxl.load_workbook(FILENAME)
    ws = wb.active
    ws.append([item])
    wb.save(FILENAME)
    print(f"✅ Produto '{item}' adicionado!")

def remove_item(item):
    wb = openpyxl.load_workbook(FILENAME)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, values_only=False):
        if row[0].value and row[0].value.lower() == item.lower():
            ws.delete_rows(row[0].row, 1)
            wb.save(FILENAME)
            print(f"🗑️ Produto '{item}' removido!")
            return
    print("⚠️ Produto não encontrado.")

def clear_list():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Compras"
    ws.append(["Produto"])
    wb.save(FILENAME)
    print("🧹 Lista de compras foi limpa!")


def send_whatsapp():
    wb = openpyxl.load_workbook(FILENAME)
    ws = wb.active
    produtos = [row[0].value for row in ws.iter_rows(min_row=2) if row[0].value]

    if not produtos:
        print("⚠️ Lista vazia.")
        return

    # Gera arquivo TXT (para registro)
    with open("lista.txt", "w", encoding="utf-8") as f:
        f.write("Minha lista de compras:\n")
        for p in produtos:
            f.write(f"- {p}\n")

    print("📝 Arquivo 'lista.txt' criado com sua lista.")

    # Monta e codifica mensagem
    msg = "Minha lista de compras:\n" + "\n".join(produtos)
    msg_encoded = urllib.parse.quote(msg)

    # Abre WhatsApp com mensagem pré-preenchida
    url = f"https://wa.me/?text={msg_encoded}"
    webbrowser.open(url)
    print("📲 Lista aberta no WhatsApp!")

# === Envio de e-mail ===
def send_email():
    wb = openpyxl.load_workbook(FILENAME)
    ws = wb.active
    produtos = [row[0].value for row in ws.iter_rows(min_row=2) if row[0].value]

    if not produtos:
        print("⚠️ Lista vazia. Nada para enviar por e-mail.")
        return

    # Pede o e-mail do destinatário
    destinatario = input("📧 Digite o e-mail do destinatário: ").strip()
    if not destinatario:
        print("⚠️ E-mail inválido.")
        return

    # Cria o conteúdo do e-mail
    conteudo = "Minha lista de compras:\n" + "\n".join(produtos)

    # Configuração do e-mail (exemplo usando Gmail)
    remetente = "betiattobruno@gmail.com"       # substitua pelo seu e-mail
    senha = "dxaz qbws ywms yadw"                # use senha de app se for Gmail

    msg = MIMEMultipart()
    msg["From"] = remetente
    msg["To"] = destinatario
    msg["Subject"] = "Minha Lista de Compras"
    msg.attach(MIMEText(conteudo, "plain"))

    try:
        # Conecta ao servidor SMTP do Gmail
        server = smtplib.SMTP("smtp.gmail.com", 587)
        server.starttls()
        server.login(remetente, senha)
        server.send_message(msg)
        server.quit()
        print(f"📨 Lista enviada para {destinatario} com sucesso!")
    except Exception as e:
        print("⚠️ Erro ao enviar e-mail:", e)


def list_items():
    wb = openpyxl.load_workbook(FILENAME)
    ws = wb.active
    produtos = [row[0].value for row in ws.iter_rows(min_row=2) if row[0].value]
    if produtos:
        print("🛒 Sua lista de compras:")
        for p in produtos:
            print("-", p)
    else:
        print("Lista vazia.")

def send_whatsapp():
    wb = openpyxl.load_workbook(FILENAME)
    ws = wb.active
    produtos = [row[0].value for row in ws.iter_rows(min_row=2) if row[0].value]

    if not produtos:
        print("⚠️ Lista vazia.")
        return

    # Gera arquivo TXT (opcional para relatório/execução)
    with open("lista.txt", "w", encoding="utf-8") as f:
        f.write("Minha lista de compras:\n")
        for p in produtos:
            f.write(f"- {p}\n")

    print("📝 Arquivo 'lista.txt' criado com sua lista.")

    # Prepara mensagem codificada
    msg = "Minha lista de compras:\n" + "\n".join(produtos)
    msg_encoded = msg.replace(" ", "%20").replace("\n", "%0A")

    # Abre WhatsApp com mensagem pronta
    url = f"https://wa.me/?text={msg_encoded}"
    webbrowser.open(url)
    print("📲 Lista aberta no WhatsApp!")


# === Interpretação com LLaMA3 ===
def interpretar_comando(texto):
    prompt = f"""
    Você é um agente que interpreta comandos de lista de compras.
    Comandos possíveis:
    - adicionar [produto]
    - remover [produto]
    - enviar
    - Listar
    - limpar
    - email
    - sair/parar/encerrar/fechar/terminar
    Texto: "{texto}"
    Responda apenas com o comando.
    lembre se do comando email
    """
    resposta = llm.invoke(prompt)
    return resposta.strip().lower()

# === Reconhecimento de voz ===
def ouvir_comando():
    r = sr.Recognizer()
    with sr.Microphone() as source:
        print("\n🎤 Fale o comando...")
        r.adjust_for_ambient_noise(source)
        audio = r.listen(source)
    try:
        comando = r.recognize_google(audio, language="pt-BR")
        print("🗣️ Você disse:", comando)
        return comando.lower()
    except Exception as e:
        print("⚠️ Não entendi, tente novamente.", e)
        return ""

# === Execução principal ===
if __name__ == "__main__":
    init_excel()
    print("🤖 Agente iniciado. Diga 'sair' para encerrar.")
    while True:
        comando_texto = ouvir_comando()
        if not comando_texto:
            continue

        if "sair" in comando_texto or "parar" in comando_texto or 'encerrar' in comando_texto or 'fechar' in comando_texto or 'terminar' in comando_texto:
            print("👋 Encerrando agente.")
            break

        comando = interpretar_comando(comando_texto)
        print("📌 Interpretação:", comando)

        if comando.startswith("adicionar"):
            produto = comando.replace("adicionar", "").strip()
            if produto:
                add_item(produto)
            else:
                print("⚠️ Nenhum produto identificado.")

        elif comando.startswith("enviar"):
            send_whatsapp()

        elif comando.startswith("remover"):
            produto = comando.replace("remover", "").strip()
            if produto:
                remove_item(produto)
            else:
                print("⚠️ Nenhum produto identificado.")
        elif  comando.startswith("limpar"):
            clear_list()
        elif comando.startswith("listar"):
            list_items()
        elif comando.startswith("email") or comando.startswith("email"):
            send_email()
        else:
            print("🤔 Não entendi o comando interpretado:", comando)
