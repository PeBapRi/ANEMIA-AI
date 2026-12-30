# ANEMIA-AI

Aplicação local de apoio à classificação de anemia. Esta pasta contém os ficheiros necessários para executar a aplicação:

- `anemia_app.py`: aplicação Streamlit;
- `DeTree_27.pkl`: modelo de classificação;
- `imagem (7).png`: logótipo;
- `requirements.txt`: dependências Python.

## Executar

Na raiz do projeto:

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r anemia_ai/requirements.txt
streamlit run anemia_ai/anemia_app.py
```

No Windows PowerShell, ative o ambiente com:

```powershell
.venv\Scripts\Activate.ps1
```

A aplicação abre no endereço apresentado pelo Streamlit, normalmente `http://localhost:8501`.

## Relatório Gemini (opcional)

A classificação local e a apresentação das importâncias das variáveis não requerem uma chave API. Para ativar a geração de relatório com Gemini, configure `GEMINI_API_KEY` no ambiente ou copie `.streamlit/secrets.toml.example` para `.streamlit/secrets.toml` dentro desta pasta e preencha a chave:

```toml
GEMINI_API_KEY = "a-sua-chave"
GEMINI_MODEL = "gemini-2.0-flash"
```

Os dados clínicos só são enviados ao Gemini após consentimento na interface. O número do processo não é enviado. Não inclua identificadores de pacientes se não estiver autorizado a fazê-lo.

## Modelo e interpretação

O modelo espera 11 entradas e devolve 7 saídas. A interface mostra apenas targets positivos e só mostra outras causas se Anemia também for positiva. As importâncias das variáveis são globais ao modelo: não demonstram causa-efeito, não indicam a direção do efeito nem recomendam intervenções. A previsão é apoio informativo e não substitui avaliação clínica.
