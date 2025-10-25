"""
Agente Inteligente de Lista de Compras com MCP (versão atualizada)
Compatível com LangChain 1.0+ (usa .invoke em vez de .run)
Detecta automaticamente ausência do Ollama e usa modo local simples
"""

import speech_recognition as sr
import pyttsx3
from openpyxl import Workbook, load_workbook
import os
from datetime import datetime
import urllib.parse

# Tentativa de importar LangChain e Ollama (modo MCP)
try:
    from langchain_community.llms import Ollama
    from langchain.prompts import PromptTemplate
    from langchain.chains import LLMChain
    LLM_DISPONIVEL = True
except ImportError:
    LLM_DISPONIVEL = False


class MCPShoppingAgent:
    """Agente baseado em MCP: separa Client (voz), Resources (Excel) e Tools (ações)."""

    def __init__(self, arquivo_excel="lista_compras.xlsx", model="llama3"):
        self.arquivo = arquivo_excel
        self.reconhecedor = sr.Recognizer()
        self.sintetizador = pyttsx3.init()
        self.configurar_voz()

        # Inicializa LLM (modo MCP Server)
        self.llm_ativo = False
        if LLM_DISPONIVEL:
            try:
                self.llm = Ollama(model=model, temperature=0.3)
                self.prompt = PromptTemplate(
                    input_variables=["comando", "lista_atual"],
                    template=(
                        "Você é um assistente de lista de compras. "
                        "Analise o comando do usuário e responda APENAS com uma das ações:\n\n"
                        "ADICIONAR: produto1, produto2, ...\n"
                        "REMOVER: produto1, produto2, ...\n"
                        "LISTAR\nENVIAR\nSAIR\nERRO\n\n"
                        "Comando do usuário: {comando}\n"
                        "Lista atual: {lista_atual}\n\n"
                        "Resposta (apenas a ação):"
                    )
                )
                self.chain = LLMChain(llm=self.llm, prompt=self.prompt)
                self.llm_ativo = True
                print(f"✓ Modelo {model} carregado com sucesso (modo MCP ativo)")
            except Exception as e:
                print(f"⚠ Não foi possível inicializar o LLM: {e}")
                print("→ Continuando em modo local (sem LLM).")
        else:
            print("⚠ LangChain/Ollama não disponíveis — modo local ativado")

        self.inicializar_excel()

    # -------------------------------------------------------------------------
    # INTERFACE DE VOZ (CLIENT)
    # -------------------------------------------------------------------------

    def configurar_voz(self):
        self.sintetizador.setProperty('rate', 150)
        self.sintetizador.setProperty('volume', 0.9)

    def falar(self, texto):
        print(f"🤖 Agente: {texto}")
        self.sintetizador.say(texto)
        self.sintetizador.runAndWait()

    def ouvir(self):
        with sr.Microphone() as fonte:
            print("\n🎤 Ouvindo... (fale seu comando)")
            self.reconhecedor.adjust_for_ambient_noise(fonte, duration=0.5)
            try:
                audio = self.reconhecedor.listen(fonte, timeout=5, phrase_time_limit=10)
                texto = self.reconhecedor.recognize_google(audio, language='pt-BR')
                print(f"👤 Você disse: {texto}")
                return texto.lower()
            except sr.WaitTimeoutError:
                print("⏱ Tempo esgotado")
                return ""
            except sr.UnknownValueError:
                print("❌ Não entendi o áudio")
                return ""
            except sr.RequestError as e:
                print(f"❌ Erro no serviço: {e}")
                return ""

    # -------------------------------------------------------------------------
    # RECURSOS (RESOURCE) – Excel
    # -------------------------------------------------------------------------

    def inicializar_excel(self):
        if not os.path.exists(self.arquivo):
            wb = Workbook()
            ws = wb.active
            ws.title = "Lista de Compras"
            ws['A1'] = "Produto"
            ws['B1'] = "Data Adição"
            wb.save(self.arquivo)
            print(f"✓ Arquivo '{self.arquivo}' criado")
        else:
            print(f"✓ Arquivo '{self.arquivo}' carregado")

    def obter_lista_atual(self):
        wb = load_workbook(self.arquivo)
        ws = wb.active
        produtos = [row[0] for row in ws.iter_rows(min_row=2, values_only=True) if row[0]]
        wb.close()
        return produtos

    # -------------------------------------------------------------------------
    # FERRAMENTAS (TOOLS)
    # -------------------------------------------------------------------------

    def adicionar_produto(self, produtos):
        wb = load_workbook(self.arquivo)
        ws = wb.active
        data_atual = datetime.now().strftime("%d/%m/%Y %H:%M")
        adicionados = []
        for produto in produtos:
            produto = produto.strip()
            if produto:
                ws.append([produto, data_atual])
                adicionados.append(produto)
        wb.save(self.arquivo)
        wb.close()
        return adicionados

    def remover_produto(self, produtos):
        wb = load_workbook(self.arquivo)
        ws = wb.active
        removidos = []
        for produto in produtos:
            produto = produto.strip().lower()
            for row in range(2, ws.max_row + 1):
                if ws[f'A{row}'].value and produto in ws[f'A{row}'].value.lower():
                    removidos.append(ws[f'A{row}'].value)
                    ws.delete_rows(row)
                    break
        wb.save(self.arquivo)
        wb.close()
        return removidos

    def gerar_link_whatsapp(self):
        produtos = self.obter_lista_atual()
        if not produtos:
            return None
        mensagem = "🛒 *LISTA DE COMPRAS*\n\n"
        for i, produto in enumerate(produtos, 1):
            mensagem += f"{i}. {produto}\n"
        mensagem += f"\n_Gerado em {datetime.now().strftime('%d/%m/%Y às %H:%M')}_"
        link = f"https://wa.me/?text={urllib.parse.quote(mensagem)}"
        return link

    # -------------------------------------------------------------------------
    # MCP SERVER INTERACTION
    # -------------------------------------------------------------------------

    def processar_comando(self, comando):
        lista_atual = ", ".join(self.obter_lista_atual()) or "vazia"

        if self.llm_ativo:
            try:
                resposta = self.chain.invoke({"comando": comando, "lista_atual": lista_atual})
                saida = resposta.get("text", "").strip().upper()
                print(f"🧠 LLM interpretou: {saida}")
                return saida
            except Exception as e:
                print(f"⚠ Erro LLM: {e} — usando parser local")
                return self._parser_local(comando)
        else:
            return self._parser_local(comando)

    def _parser_local(self, comando):
        """Interpretação local simples (sem LLM)."""
        cmd = comando.lower()
        if "adicion" in cmd:
            itens = cmd.replace("adicionar", "").replace("adicione", "").split(" e ")
            return f"ADICIONAR: {', '.join(itens)}"
        elif "remov" in cmd or "tir" in cmd:
            itens = cmd.replace("remover", "").replace("remova", "").split(" e ")
            return f"REMOVER: {', '.join(itens)}"
        elif "list" in cmd or "mostrar" in cmd:
            return "LISTAR"
        elif "enviar" in cmd or "whatsapp" in cmd:
            return "ENVIAR"
        elif "sair" in cmd or "tchau" in cmd:
            return "SAIR"
        else:
            return "ERRO"

    # -------------------------------------------------------------------------
    # EXECUÇÃO DE AÇÕES (TOOLS EXECUTION)
    # -------------------------------------------------------------------------

    def executar_acao(self, acao):
        if acao.startswith("ADICIONAR:"):
            produtos = acao.replace("ADICIONAR:", "").split(",")
            adicionados = self.adicionar_produto(produtos)
            if adicionados:
                self.falar(f"Adicionei {len(adicionados)} produto(s): {', '.join(adicionados)}")
            else:
                self.falar("Não consegui adicionar nenhum produto")

        elif acao.startswith("REMOVER:"):
            produtos = acao.replace("REMOVER:", "").split(",")
            removidos = self.remover_produto(produtos)
            if removidos:
                self.falar(f"Removi {len(removidos)} produto(s): {', '.join(removidos)}")
            else:
                self.falar("Produto não encontrado na lista")

        elif acao == "LISTAR":
            produtos = self.obter_lista_atual()
            if produtos:
                self.falar(f"Sua lista tem {len(produtos)} itens: " + ", ".join(produtos))
            else:
                self.falar("Sua lista está vazia")

        elif acao == "ENVIAR":
            link = self.gerar_link_whatsapp()
            if link:
                print(f"\n📱 Link do WhatsApp:\n{link}\n")
                self.falar("Link gerado! Copie da tela para enviar pelo WhatsApp")
            else:
                self.falar("A lista está vazia, não há nada para enviar")

        elif acao == "SAIR":
            self.falar("Até logo! Sua lista foi salva.")
            return False

        else:
            self.falar("Desculpe, não entendi o comando. Tente novamente.")
        return True

    # -------------------------------------------------------------------------
    # LOOP PRINCIPAL (CLIENT LOOP)
    # -------------------------------------------------------------------------

    def executar(self):
        self.falar("Olá! Sou seu assistente de lista de compras. Diga um comando.")
        while True:
            comando = self.ouvir()
            if not comando:
                continue
            if "sair" in comando or "tchau" in comando:
                self.falar("Até logo! Sua lista foi salva.")
                break
            acao = self.processar_comando(comando)
            continuar = self.executar_acao(acao)
            if not continuar:
                break


# -------------------------------------------------------------------------
# FUNÇÃO PRINCIPAL
# -------------------------------------------------------------------------

def main():
    print("=" * 60)
    print("🤖 AGENTE INTELIGENTE DE LISTA DE COMPRAS COM MCP")
    print("=" * 60)
    print("\nComandos aceitos:")
    print("  • 'Adicione [produto]' - Adiciona item(s)")
    print("  • 'Remova [produto]' - Remove item")
    print("  • 'Liste os produtos' - Mostra lista")
    print("  • 'Enviar pelo WhatsApp' - Gera link")
    print("  • 'Sair' - Encerra programa")
    print("=" * 60)

    try:
        agente = MCPShoppingAgent(model="llama3")
        agente.executar()
    except KeyboardInterrupt:
        print("\n\n👋 Programa interrompido pelo usuário")
    except Exception as e:
        print(f"\n❌ Erro fatal: {e}")


if __name__ == "__main__":
    main()
