# ANEMIA-AI

A local application that supports anemia classification. This folder contains the files needed to run it:

- `anemia_app.py`: Streamlit application
- `DeTree_4.pkl`: classification model
- `imagem (7).png`: logo
- `requirements.txt`: Python dependencies

## Running the application

From the project root:

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r anemia_ai/requirements.txt
streamlit run anemia_ai/anemia_app.py
```

On Windows PowerShell, activate the environment with:

```powershell
.venv\Scripts\Activate.ps1
```

The application opens at the address shown by Streamlit, usually `http://localhost:8501`.

## Report (optional)

Local classification and feature importances do not require an API key. To enable report generation, either set the key as an environment variable, or copy `.streamlit/secrets.toml.example` to `.streamlit/secrets.toml` inside this folder and fill it in:

```toml
GEMINI_API_KEY = "your-key"
```

The environment variable is also named `GEMINI_API_KEY`.

Clinical data is sent to the external AI service only after you give consent in the interface. The case number is not sent. Do not include patient identifiers unless you are authorized to do so.

## Model and interpretation

The model expects 11 inputs and returns 7 outputs. The interface shows only positive targets, and shows other causes only if Anemia is also positive.

Feature importances are global to the model. They do not demonstrate cause and effect, do not indicate the direction of an effect, and do not recommend interventions.

The prediction is for informational support only and does not replace clinical assessment.
