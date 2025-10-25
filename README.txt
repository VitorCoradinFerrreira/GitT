
-------------------------------------------
---------------EXECUÇÃO--------------------
-------------------------------------------
Python 3.10+  
Dependências listadas em `requirements.txt`

Para instalar todas:
    pip install -r requirements.txt

-------------------------------------------
--------------COMO EXECUTAR----------------
-------------------------------------------
1. Conecte um microfone.
2. Execute o agente:
       python agente_lista_compras.py
3. Fale ou digite os comandos, como:
   - "Adicione arroz e feijão"
   - "Remova feijão"
   - "Liste os produtos"
   - "Enviar pelo WhatsApp"
   - "Sair"

-------------------------------------------
📦 ARQUIVOS GERADOS
-------------------------------------------
- lista_compras.xlsx → planilha com os produtos e data de adição
- link do WhatsApp → exibido no terminal quando solicitado

-------------------------------------------
💬 EXEMPLOS DE INTERAÇÃO
-------------------------------------------
👤 Usuário: "Adicione leite e pão"
🤖 Agente: "Adicionei 2 produtos: leite, pão"

👤 Usuário: "Remova pão"
🤖 Agente: "Removi 1 produto: pão"

👤 Usuário: "Enviar pelo WhatsApp"
🤖 Agente: "Link gerado! Copie da tela para enviar pelo WhatsApp"

-------------------------------------------
✅ FUNCIONALIDADES
-------------------------------------------
✔ Reconhecimento de voz (SpeechRecognition)
✔ Fala automática (TTS)
✔ Interpretação de comandos com LLM local (Ollama)
✔ Persistência em Excel (openpyxl)
✔ Link para WhatsApp
✔ Fallback para digitação manual
✔ Modo offline (sem LLM)

-------------------------------------------
