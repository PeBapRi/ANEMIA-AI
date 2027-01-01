from __future__ import annotations

import base64
import html
import json
import os
import re
from pathlib import Path
from typing import Any

import docx
import joblib
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components
from docx.table import Table as DocxTable
from docx.text.paragraph import Paragraph as DocxParagraph
from sklearn.multioutput import MultiOutputClassifier
from streamlit.errors import StreamlitSecretNotFoundError
from anemia_ai_prereport_prompt import PREREPORT_PROMPT

from PIL import Image

TAB_LOGO_PATH = Path(__file__).with_name("Anemia-AI Logo.png")


# NOTE: these names must match exactly the feature names stored in the trained model.
F_AGE = "Idade (anos)"
F_SEX = "Sexo (masc 1)"
F_GFR = "TFG mL/min/1.73 m² (<60)"
F_FERRITIN = "Ferritina ng/mL (<30)"
F_TSAT = "SatT % (<20)"
F_CHR = "CHbr pg (<29.1)"
F_CRP = "CRP mg/dL (≥0.5)"
F_FOLATE = "Folato ng/mL (<4.4)"
F_B12 = "Vit B12 pg/mL (<200)"
F_HB = "Hb g/dL (<13)"

FEATURES = [F_AGE, F_SEX, F_GFR, F_FERRITIN, F_TSAT, F_CHR, F_CRP, F_FOLATE, F_B12, F_HB]

# Display labels for the model outputs (order must match the model's estimators).
OUTPUTS = [
    "Anemia",
    "Absolute iron deficiency",
    "Functional iron restriction",
    "Inflammation",
    "Folic acid deficiency",
    "Vitamin B12 deficiency",
    "Possible renal contribution",
]

OUTPUT_ICONS = {
    "Anemia": "🩸",
    "Absolute iron deficiency": "🧲",
    "Functional iron restriction": "🔒",
    "Inflammation": "🔥",
    "Folic acid deficiency": "🌿",
    "Vitamin B12 deficiency": "💊",
    "Possible renal contribution": "🫘",
}


# --------------------------------------------------------------------------- language

LANGUAGES = {"en": "English", "pt": "Português (PT)"}

# Labels of the input fields, keyed by the model feature names (which must not change).
FEATURE_LABELS = {
    "en": {
        F_AGE: "Age (years)",
        F_SEX: "Sex",
        F_GFR: "GFR mL/min/1.73 m² (<60)",
        F_FERRITIN: "Ferritin ng/mL (<30)",
        F_TSAT: "TSAT % (<20)",
        F_CHR: "CHr pg (<29.1)",
        F_CRP: "CRP mg/dL (≥0.5)",
        F_FOLATE: "Folate ng/mL (<4.4)",
        F_B12: "Vitamin B12 pg/mL (<200)",
        F_HB: "Hb g/dL (<13)",
    },
    "pt": {
        F_AGE: "Idade (anos)",
        F_SEX: "Sexo",
        F_GFR: "TFG mL/min/1,73 m² (<60)",
        F_FERRITIN: "Ferritina ng/mL (<30)",
        F_TSAT: "SatT % (<20)",
        F_CHR: "CHr pg (<29,1)",
        F_CRP: "PCR mg/dL (≥0,5)",
        F_FOLATE: "Folato ng/mL (<4,4)",
        F_B12: "Vitamina B12 pg/mL (<200)",
        F_HB: "Hb g/dL (<13)",
    },
}

# Display names of the model outputs. The English OUTPUTS names stay the internal keys
# (and are what is sent to Gemini); these are only used for display.
OUTPUT_LABELS = {
    "en": {output: output for output in OUTPUTS},
    "pt": {
        "Anemia": "Anemia",
        "Absolute iron deficiency": "Défice absoluto de ferro",
        "Functional iron restriction": "Restrição funcional de ferro",
        "Inflammation": "Inflamação",
        "Folic acid deficiency": "Défice de ácido fólico",
        "Vitamin B12 deficiency": "Défice de vitamina B12",
        "Possible renal contribution": "Possível contributo renal",
    },
}

# Appended to the Gemini system prompt. English needs nothing (the prompt is in English).
REPORT_LANGUAGE_INSTRUCTION = {
    "en": (
        "\n\nOUTPUT LANGUAGE: translate the case study text into English, keeping drug names, "
        "doses, units and thresholds unchanged; the answer 'Sim'/'Não' becomes 'Yes'/'No'."
    ),
    "pt": (
        "\n\nOUTPUT LANGUAGE (this overrides any instruction to write in English): keep the "
        "case study text exactly as written (it is already in European Portuguese, pt-PT) and "
        "write the row labels in Portuguese: 'Anemia', "
        "'Causa', 'Tratamento', 'Orientações'. If there is no match write: 'Sem caso de "
        "estudo correspondente para esta combinação de achados.'"
    ),
}

TRANSLATIONS = {
    "en": {
        'eyebrow': 'Biosignal Group · Clinical decision support',
        'hero_text': 'Enter the laboratory and demographic values to classify anemia and its likely contributing conditions in seconds.',
        'step_1': '1 · Input',
        'step_2': '2 · Result',
        'step_3': '3 · Report',
        'sec_1': 'Clinical parameters',
        'sec_2': 'Model result',
        'sec_3': 'Clinical support report',
        'grp_patient': 'Patient',
        'grp_kidney': 'Kidney function',
        'grp_iron': 'Iron status',
        'grp_other': 'Inflammation, vitamins and hemoglobin',
        'patient_name': 'Patient name',
        'ph_name': 'Included in the report',
        'case_number': 'Case number',
        'ph_case': 'Identifies the report',
        'help_case': 'Appears in the local report and is not sent to the AI service.',
        'male': 'Male',
        'female': 'Female',
        'help_gfr': 'Glomerular filtration rate',
        'help_hb': 'Hemoglobin measured at the consultation',
        'run': 'Run classification',
        'fill_all': 'Fill in all fields before running the classification.',
        'invalid_values': 'Check these fields: {fields}. Use numbers only, without thousands separators (e.g. 1500 or 5.5), with at most 2 decimals. Age is a whole number from 0 to 120.',
        'cls_unable': 'Unable to run the classification: {error}',
        'cls_failed': 'Could not run the classification: {error}',
        'verdict_anemia': 'Anemia identified',
        'verdict_sub_one': '{n} associated finding flagged by the model',
        'verdict_sub_many': '{n} associated findings flagged by the model',
        'no_anemia': 'No anemia identified',
        'no_anemia_sub': 'Associated findings are not evaluated when anemia is negative',
        'identified': 'Identified',
        'note_pred': 'Predictions reflect the loaded model and do not replace clinical assessment or decision-making.',
        'no_eligible': 'The report is only available when there is at least one eligible positive target.',
        'gen_btn': 'Generate report',
        'add_key': 'The report service is not configured (missing API key).',
        'spinner': 'Generating clinical report...',
        'err_contact': 'Could not contact the report service. Check the connection and the service configuration.',
        'err_format': 'The report service response was not in the expected format. Please try again.',
        'err_maxtokens': 'The report reached the length limit and was interrupted. Generate it again to try to obtain a complete response.',
        'err_empty': 'The report service returned an empty report.',
        'err_cases': 'Case studies file not found or invalid (CaseStudies.docx).',
        'html_lang': 'en',
        'doc_subtitle': 'Clinical decision-support report',
        'doc_patient': 'Patient',
        'doc_case': 'Case number',
        'not_provided': 'Not provided',
        'print_btn': 'Print / Save as PDF',
        'sig': "Clinician's signature",
        'sig_name': 'Name and professional license number:',
        'sig_date': 'Date:',
        'doc_caption': 'report generated by AI',
    },
    "pt": {
        'eyebrow': 'Biosignal Group · Apoio à decisão clínica',
        'hero_text': 'Introduza os valores laboratoriais e demográficos para classificar a anemia e as condições que provavelmente contribuem para ela, em segundos.',
        'step_1': '1 · Dados',
        'step_2': '2 · Resultado',
        'step_3': '3 · Relatório',
        'sec_1': 'Parâmetros clínicos',
        'sec_2': 'Resultado do modelo',
        'sec_3': 'Relatório de apoio clínico',
        'grp_patient': 'Doente',
        'grp_kidney': 'Função renal',
        'grp_iron': 'Estado do ferro',
        'grp_other': 'Inflamação, vitaminas e hemoglobina',
        'patient_name': 'Nome do doente',
        'ph_name': 'Incluído no relatório',
        'case_number': 'Número do processo',
        'ph_case': 'Identifica o relatório',
        'help_case': 'Aparece no relatório local e não é enviado para o serviço de IA.',
        'male': 'Masculino',
        'female': 'Feminino',
        'help_gfr': 'Taxa de filtração glomerular',
        'help_hb': 'Hemoglobina medida na consulta',
        'run': 'Executar classificação',
        'fill_all': 'Preencha todos os campos antes de executar a classificação.',
        'invalid_values': 'Verifique estes campos: {fields}. Use apenas números, sem separador de milhares (ex.: 1500 ou 5,5), com 2 casas decimais no máximo. A idade é um número inteiro de 0 a 120.',
        'cls_unable': 'Não foi possível executar a classificação: {error}',
        'cls_failed': 'Não foi possível executar a classificação: {error}',
        'verdict_anemia': 'Anemia identificada',
        'verdict_sub_one': '{n} achado associado assinalado pelo modelo',
        'verdict_sub_many': '{n} achados associados assinalados pelo modelo',
        'no_anemia': 'Sem anemia identificada',
        'no_anemia_sub': 'Os achados associados não são avaliados quando a anemia é negativa',
        'identified': 'Identificado',
        'note_pred': 'As previsões refletem o modelo carregado e não substituem a avaliação nem a decisão clínica.',
        'no_eligible': 'O relatório só está disponível quando existe pelo menos um resultado positivo elegível.',
        'gen_btn': 'Gerar relatório',
        'add_key': 'O serviço de relatórios não está configurado (falta a chave da API).',
        'spinner': 'A gerar o relatório clínico...',
        'err_contact': 'Não foi possível contactar o serviço de relatórios. Verifique a ligação e a configuração do serviço.',
        'err_format': 'A resposta do serviço de relatórios não estava no formato esperado. Tente novamente.',
        'err_maxtokens': 'O relatório atingiu o limite de tamanho e foi interrompido. Gere-o novamente para tentar obter uma resposta completa.',
        'err_empty': 'O serviço de relatórios devolveu um relatório vazio.',
        'err_cases': 'Ficheiro de casos de estudo não encontrado ou inválido (CaseStudies.docx).',
        'html_lang': 'pt-PT',
        'doc_subtitle': 'Relatório de apoio à decisão clínica',
        'doc_patient': 'Doente',
        'doc_case': 'Número do processo',
        'not_provided': 'Não indicado',
        'print_btn': 'Imprimir / Guardar como PDF',
        'sig': 'Assinatura do clínico',
        'sig_name': 'Nome e número da cédula profissional:',
        'sig_date': 'Data:',
        'doc_caption': 'Relatório gerado por IA. ',
    },
}


def current_language() -> str:
    code = st.session_state.get("lang", "en")
    return code if code in LANGUAGES else "en"


def t(key: str, **values: Any) -> str:
    text = TRANSLATIONS[current_language()][key]
    return text.format(**values) if values else text


def flabel(feature: str) -> str:
    return FEATURE_LABELS[current_language()][feature]


def olabel(output: str) -> str:
    return OUTPUT_LABELS[current_language()].get(output, output)


# One stable widget key per input, so typed values survive a language switch.
FEATURE_KEYS = {name: f"input_{index}" for index, name in enumerate(FEATURES)}


# --------------------------------------------------------------------------- decimals

NUMERIC_FEATURES = [name for name in FEATURES if name != F_SEX]
DECIMAL_SEPARATOR = {"en": ".", "pt": ","}


def parse_number(feature: str, text: str) -> float | int | None:
    """Accept '.' or ',' as decimal separator. Return None if the text is not valid.

    At most 2 decimals are allowed, so thousands separators such as '1.500' or
    '1,500' are rejected instead of being silently read as 1.5.
    """
    text = text.strip()
    if feature == F_AGE:
        if re.fullmatch(r"[0-9]{1,3}", text) and int(text) <= 120:
            return int(text)
        return None
    if re.fullmatch(r"[0-9]+([.,][0-9]{0,2})?|[.,][0-9]{1,2}", text):
        return float(text.replace(",", "."))
    return None


def localize_input(feature: str) -> None:
    """Rewrite a valid typed value with the separator of the selected language."""
    key = FEATURE_KEYS[feature]
    text = st.session_state.get(key, "").strip()
    if parse_number(feature, text) is not None:
        text = text.replace(",", ".").rstrip(".")
        if text.startswith("."):
            text = "0" + text
        text = text.replace(".", DECIMAL_SEPARATOR[current_language()])
    st.session_state[key] = text


def clear_results() -> None:
    """Drop results that no longer match the values on screen."""
    for key in (
        "classification_result",
        "classification_error",
        "clinical_report",
        "clinical_report_error",
    ):
        st.session_state.pop(key, None)


def on_value_change(feature: str) -> None:
    localize_input(feature)
    clear_results()


MODEL_PATH = Path(__file__).with_name("DeTree_4.pkl")
LOGO_PATH = Path(__file__).with_name("imagem (7).png")
CASE_STUDIES_PATH = Path(__file__).with_name("CaseStudies.docx")

st.set_page_config(
    page_title="ANEMIA-AI | Decision support",
    page_icon=Image.open(TAB_LOGO_PATH) if TAB_LOGO_PATH.is_file() else "🩸",
    layout="centered",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Manrope:wght@600;700;800&display=swap');
    :root {
        --ink: #14232b;
        --muted: #5f7179;
        --line: #e3eaea;
        --canvas: #f4f8f7;
        --paper: #ffffff;
        --teal: #0a8f87;
        --teal-dark: #066b66;
        --rose: #e5484d;
        --rose-soft: #fdecec;
        --amber: #d98a0b;
        --amber-soft: #fff4de;
    }
    html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; color: var(--ink); }
    .stApp {
        background:
            radial-gradient(900px 400px at 100% -10%, rgba(10,143,135,.13), transparent 60%),
            radial-gradient(700px 380px at -10% 0%, rgba(229,72,77,.08), transparent 55%),
            var(--canvas);
    }
    [data-testid="stHeader"] { background: transparent; }
    [data-testid="stMainBlockContainer"] { max-width: 860px; padding-top: 1.5rem; padding-bottom: 4rem; }
    h1, h2, h3 { font-family: 'Manrope', sans-serif; color: var(--ink) !important; letter-spacing: -.01em; }
    p, label, [data-testid="stCaptionContainer"] { color: var(--muted) !important; }

    /* Hero */
    .hero {
        background: linear-gradient(135deg, #064e4a 0%, #0a8f87 55%, #3bb8a6 100%);
        border-radius: 20px; padding: 2rem 2rem 1.6rem; color: #fff; position: relative; overflow: hidden;
        box-shadow: 0 18px 40px -18px rgba(6,78,74,.55);
    }
    .hero::after {
        content: ""; position: absolute; right: -60px; top: -60px; width: 240px; height: 240px;
        border-radius: 50%; background: radial-gradient(circle, rgba(255,255,255,.22), transparent 70%);
    }
    .hero .eyebrow { font-size: .72rem; font-weight: 700; letter-spacing: .12em; text-transform: uppercase; opacity: .8; color: #fff !important; }
    .hero h1 { color: #fff !important; font-size: 2.4rem !important; font-weight: 800 !important; margin: .3rem 0 .4rem !important; padding: 0; }
    .hero p { color: rgba(255,255,255,.88) !important; max-width: 34rem; line-height: 1.55; margin: 0; }
    .steps { display: flex; gap: .5rem; margin-top: 1.2rem; flex-wrap: wrap; }
    .step { font-size: .78rem; font-weight: 600; padding: .3rem .8rem; border-radius: 999px; background: rgba(255,255,255,.16); color: #fff; border: 1px solid rgba(255,255,255,.25); }
    .step.on { background: #fff; color: var(--teal-dark); border-color: #fff; }

    /* Section headings */
    .sec { display: flex; align-items: center; gap: .6rem; margin: 2rem 0 .8rem; }
    .sec .num { width: 28px; height: 28px; border-radius: 50%; background: var(--teal); color: #fff; font: 800 .8rem 'Manrope', sans-serif; display: grid; place-items: center; }
    .sec .ttl { font: 800 1.15rem 'Manrope', sans-serif; color: var(--ink); }
    .group { font-size: .72rem; font-weight: 800; letter-spacing: .1em; text-transform: uppercase; color: var(--teal); margin: .2rem 0 .4rem; }

    /* Cards (bordered containers) */
    [data-testid="stVerticalBlockBorderWrapper"] { background: var(--paper); border-radius: 16px !important; border: 1px solid var(--line) !important; box-shadow: 0 6px 18px -14px rgba(20,35,43,.35); }
    [data-testid="stForm"] { border: none !important; padding: 0 !important; }
    [data-testid="stNumberInput"] input, [data-testid="stTextInput"] input { border-radius: 10px; }

    /* Buttons */
    [data-testid="stBaseButton-primary"], [data-testid="stBaseButton-primaryFormSubmit"] {
        background: linear-gradient(135deg, var(--teal), var(--teal-dark)) !important; border: none !important;
        color: #fff !important; border-radius: 12px !important; font-weight: 700 !important; min-height: 3rem;
        box-shadow: 0 10px 22px -12px rgba(6,107,102,.8);
    }
    [data-testid="stBaseButton-primary"] *, [data-testid="stBaseButton-primaryFormSubmit"] * { color: #fff !important; }
    [data-testid="stBaseButton-primary"]:disabled { opacity: .45; box-shadow: none; }

    /* Verdict banner */
    .verdict { border-radius: 16px; padding: 1.1rem 1.3rem; display: flex; align-items: center; gap: 1rem; margin-bottom: 1rem; }
    .verdict.ok { background: #e6f6f3; border: 1px solid #bfe6df; }
    .verdict.alert { background: var(--rose-soft); border: 1px solid #f6c9ca; }
    .verdict .big { font: 800 2rem 'Manrope', sans-serif; line-height: 1; }
    .verdict.ok .big { color: var(--teal-dark); }
    .verdict.alert .big { color: var(--rose); }
    .verdict .txt { color: var(--ink); font-weight: 600; }
    .verdict .sub { color: var(--muted); font-size: .85rem; font-weight: 400; }

    /* Result tiles */
    .tiles { display: grid; grid-template-columns: repeat(auto-fill, minmax(190px, 1fr)); gap: .7rem; }
    .tile { background: var(--paper); border: 1px solid var(--line); border-radius: 14px; padding: .9rem 1rem; position: relative; }
    .tile .ico { font-size: 1.3rem; }
    .tile .nm { font-weight: 700; font-size: .9rem; margin: .35rem 0 .5rem; color: var(--ink); min-height: 2.3em; }
    .tile .st { display: inline-block; font-size: .72rem; font-weight: 700; padding: .2rem .6rem; border-radius: 999px; }
    .tile.neg .st { background: #eef3f3; color: var(--muted); }
    .tile.neg { opacity: .8; }
    .tile.na { opacity: .5; border-style: dashed; }
    .tile.na .st { background: #f1f1f1; color: #8a8a8a; }
    .tile.pos { background: var(--amber-soft); border-color: #f2d9a3; }
    .tile.pos .st { background: var(--amber); color: #fff; }
    .tile.pos.main { background: var(--rose-soft); border-color: #f6c9ca; }
    .tile.pos.main .st { background: var(--rose); }

    .note { font-size: .8rem; color: var(--muted); margin-top: .7rem; }
    @media (max-width: 700px) {
        [data-testid="stMainBlockContainer"] { padding: 1rem .8rem 3rem; }
        .hero { padding: 1.4rem 1.2rem; }
        .hero h1 { font-size: 1.8rem !important; }
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# --------------------------------------------------------------------------- model


@st.cache_resource(show_spinner=False)
def load_model(model_path: str, modified_time_ns: int) -> Any:
    """Load the local scikit-learn model and cache it until the file changes."""
    return joblib.load(model_path)


def validate_model(model: Any) -> None:
    if not isinstance(model, MultiOutputClassifier):
        raise ValueError("The file does not contain a compatible MultiOutputClassifier.")

    feature_count = getattr(model, "n_features_in_", None)
    if feature_count != len(FEATURES):
        raise ValueError(
            f"The model expects {feature_count} inputs; this application sends {len(FEATURES)}."
        )

    feature_names = getattr(model, "feature_names_in_", None)
    if feature_names is not None and list(feature_names) != FEATURES:
        raise ValueError("The order or names of the inputs do not match those stored in the model.")

    estimator_count = len(getattr(model, "estimators_", []))
    if estimator_count != len(OUTPUTS):
        raise ValueError(
            f"The model has {estimator_count} outputs; this application expects {len(OUTPUTS)}."
        )


def is_positive_result(result: Any) -> bool:
    return result in (1, True, "1", "sim", "Sim", "SIM", "yes", "Yes", "YES")


def positive_classifications(classification: list[Any]) -> dict[str, str]:
    """Positive targets eligible for reporting (anemia itself, or any target if anemia is positive)."""
    anemia_positive = bool(classification and is_positive_result(classification[0]))
    return {
        output: "Identified"
        for output, result in zip(OUTPUTS, classification)
        if is_positive_result(result) and (output == "Anemia" or anemia_positive)
    }


def configured_value(name: str, default: str = "") -> str:
    """Read a setting from the environment or local Streamlit secrets."""
    environment_value = os.getenv(name)
    if environment_value:
        return environment_value
    try:
        return st.secrets.get(name, default)
    except StreamlitSecretNotFoundError:
        return default


# --------------------------------------------------------------------------- Gemini report


# How the case study descriptions (Portuguese) map to the model outputs.
DESCRIPTION_TO_OUTPUT = {
    "défice absoluto de ferro": "Absolute iron deficiency",
    "défice funcional de ferro": "Functional iron restriction",
    "défice de vitamina b12": "Vitamin B12 deficiency",
    "défice de ácido fólico": "Folic acid deficiency",
    "possível componente inflamatório": "Inflammation",
    "inflamação associada": "Inflammation",
    "possível contribuição renal": "Possible renal contribution",
    "doença renal associada": "Possible renal contribution",
    "causa não identificada": None,
}


def description_key(description: str) -> tuple[bool, frozenset[str]]:
    """'Com anemia — A + B' -> (True, {outputs of A and B})."""
    head, _, rest = description.partition("—")
    findings = {
        DESCRIPTION_TO_OUTPUT[token.strip().lower()]
        for token in rest.split("+")
        if token.strip()
    } - {None}
    return head.strip().lower() == "com anemia", frozenset(findings)


def read_case_studies(path: Path) -> list[dict[str, Any]]:
    """Parse CaseStudies.docx: 'Case study N' title, description, observations and a
    Anemia/Causa/Tratamento/Orientações table per case."""
    document = docx.Document(str(path))
    cases: list[dict[str, Any]] = []
    current: dict[str, Any] | None = None
    for element in document.element.body.iterchildren():
        kind = element.tag.rsplit("}", 1)[-1]
        if kind == "p":
            text = DocxParagraph(element, document).text.strip()
            if not text:
                continue
            title = re.fullmatch(r"Case study (\d+)", text)
            if title:
                current = {
                    "case_study": int(title.group(1)),
                    "description": None,
                    "observations": "",
                    "plan": [],
                }
                cases.append(current)
            elif current is not None:
                if current["description"] is None:
                    current["description"] = text
                elif text.startswith("Observações"):
                    current["observations"] = text
        elif kind == "tbl" and current is not None:
            table = DocxTable(element, document)
            header = [cell.text.strip() for cell in table.rows[0].cells]
            for row in table.rows[1:]:
                values = dict(zip(header, (cell.text.strip() for cell in row.cells)))
                current["plan"].append(
                    {
                        "anemia": values.get("Anemia"),
                        "cause": values.get("Causa"),
                        "treatment": values.get("Tratamento"),
                        "guidance": values.get("Orientações"),
                    }
                )
    return cases


@st.cache_data(show_spinner=False)
def load_case_study_index(modified_time_ns: int) -> dict[tuple[bool, frozenset[str]], dict]:
    try:
        cases = read_case_studies(CASE_STUDIES_PATH)
        return {description_key(case["description"]): case for case in cases}
    except Exception:
        raise ValueError(t("err_cases")) from None


def find_case_study(classification: list[Any]) -> dict | None:
    """Exact match on anemia status and on the set of positive findings (no approximation)."""
    index = load_case_study_index(CASE_STUDIES_PATH.stat().st_mtime_ns)
    flags = {output: is_positive_result(result) for output, result in zip(OUTPUTS, classification)}
    key = (flags["Anemia"], frozenset(o for o in OUTPUTS[1:] if flags[o]))
    return index.get(key)


def matched_case_for_report(classification: list[Any]) -> dict | None:
    case = find_case_study(classification)
    if case is None:
        return None
    return {key: case[key] for key in ("case_study", "description", "plan")}


def generate_clinical_report(
    api_key: str,
    model_id: str,
    classification: list[Any],
    language: str = "en",
) -> str:
    """Ask Gemini to write the report from the case study that matches the model findings."""
    anemia_positive = is_positive_result(classification[0])
    payload = {
        "anemia": anemia_positive,
        "findings": {
            output: is_positive_result(result)
            for output, result in zip(OUTPUTS[1:], classification[1:])
        },
        "matched_case_study": matched_case_for_report(classification),
    }
    system_prompt = PREREPORT_PROMPT + REPORT_LANGUAGE_INSTRUCTION.get(language, "")
    response = requests.post(
        f"https://generativelanguage.googleapis.com/v1beta/models/{model_id}:generateContent",
        params={"key": api_key},
        json={
            "systemInstruction": {"parts": [{"text": system_prompt}]},
            "contents": [{"parts": [{"text": json.dumps(payload, ensure_ascii=False)}]}],
            "generationConfig": {"temperature": 0.2, "maxOutputTokens": 8192},
        },
        timeout=60,
    )
    response.raise_for_status()
    result = response.json()
    candidate = result["candidates"][0]
    if candidate.get("finishReason") == "MAX_TOKENS":
        raise ValueError(t("err_maxtokens"))
    report = "".join(part.get("text", "") for part in candidate["content"]["parts"]).strip()
    if not report:
        raise ValueError(t("err_empty"))
    return report


def report_markdown_to_html(report: str) -> str:
    """Render common report Markdown constructs as escaped HTML for printing."""
    rendered: list[str] = []
    open_list: str | None = None
    in_table = False

    def close_list() -> None:
        nonlocal open_list
        if open_list:
            rendered.append(f"</{open_list}>")
            open_list = None

    def inline_markup(text: str) -> str:
        escaped = html.escape(text)
        escaped = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", escaped)
        return re.sub(r"&lt;br\s*/?&gt;", "<br>", escaped)

    def table_cells(line: str) -> list[str]:
        return [cell.strip() for cell in line.strip().strip("|").split("|")]

    for line in report.splitlines():
        stripped = line.strip()
        if not stripped:
            close_list()
            if in_table:
                rendered.append("</table>")
                in_table = False
            continue
        if stripped.startswith("|"):
            close_list()
            if re.fullmatch(r"\|?[\s:|-]+\|?", stripped):
                continue
            row = table_cells(stripped)
            if not in_table:
                rendered.append("<table>")
                in_table = True
                if not any(row):  # empty markdown header row
                    continue
            cells = "".join(
                f"<{'th' if i == 0 else 'td'}>{inline_markup(c)}</{'th' if i == 0 else 'td'}>"
                for i, c in enumerate(row)
            )
            rendered.append(f"<tr>{cells}</tr>")
            continue
        if in_table:
            rendered.append("</table>")
            in_table = False
        heading = re.match(r"^(#{1,3})\s+(.+)$", stripped)
        if heading:
            close_list()
            level = len(heading.group(1))
            rendered.append(f"<h{level + 1}>{inline_markup(heading.group(2))}</h{level + 1}>")
            continue
        bullet = re.match(r"^[-*]\s+(.+)$", stripped)
        numbered = re.match(r"^\d+[.)]\s+(.+)$", stripped)
        if bullet or numbered:
            list_type = "ul" if bullet else "ol"
            if open_list != list_type:
                close_list()
                rendered.append(f"<{list_type}>")
                open_list = list_type
            rendered.append(f"<li>{inline_markup((bullet or numbered).group(1))}</li>")
            continue
        close_list()
        rendered.append(f"<p>{inline_markup(stripped)}</p>")

    close_list()
    if in_table:
        rendered.append("</table>")
    return "\n".join(rendered)



# --------------------------------------------------------------------------- UI helpers


def section(number: str, title: str) -> None:
    st.markdown(
        f'<div class="sec"><div class="num">{number}</div><div class="ttl">{html.escape(title)}</div></div>',
        unsafe_allow_html=True,
    )


def group_label(text: str) -> None:
    st.markdown(f'<div class="group">{html.escape(text)}</div>', unsafe_allow_html=True)


def render_hero(stage: int) -> None:
    labels = [t("step_1"), t("step_2"), t("step_3")]
    pills = "".join(
        f'<span class="step{" on" if i + 1 == stage else ""}">{html.escape(label)}</span>'
        for i, label in enumerate(labels)
    )
    st.markdown(
        f"""
        <div class="hero">
            <div class="eyebrow">{html.escape(t("eyebrow"))}</div>
            <h1>ANEMIA-AI</h1>
            <p>{html.escape(t("hero_text"))}</p>
            <div class="steps">{pills}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_results(classification: list[Any]) -> None:
    anemia_positive = is_positive_result(classification[0])
    positives = positive_classifications(classification)
    extra = len(positives) - (1 if anemia_positive else 0)

    if anemia_positive:
        sub = t("verdict_sub_one", n=extra) if extra == 1 else t("verdict_sub_many", n=extra)
        st.markdown(
            f"""
            <div class="verdict alert">
                <div class="txt">{html.escape(t("verdict_anemia"))}
                    <div class="sub">{html.escape(sub)}</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    else:
        st.markdown(
            f"""
            <div class="verdict ok">
                <div class="big">✓</div>
                <div class="txt">{html.escape(t("no_anemia"))}
                    <div class="sub">{html.escape(t("no_anemia_sub"))}</div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    tiles = [
        f'<div class="tile pos{" main" if output == "Anemia" else ""}">'
        f'<div class="nm">{html.escape(olabel(output))}</div>'
        f'<span class="st">{html.escape(t("identified"))}</span></div>'
        for output in positives
        if output != "Anemia"  # already stated in the banner
    ]
    if tiles:
        st.markdown(f'<div class="tiles">{"".join(tiles)}</div>', unsafe_allow_html=True)
    st.markdown(
        f'<div class="note">{html.escape(t("note_pred"))}</div>',
        unsafe_allow_html=True,
    )


def number_field(
    container: Any, feature: str, help: str | None = None
) -> str:
    return container.text_input(
        flabel(feature),
        key=FEATURE_KEYS[feature],
        help=help,
        on_change=on_value_change,
        args=(feature,),
    )


def render_form() -> None:
    values: dict[str, Any] = {}
    with st.container(border=True):
        group_label(t("grp_patient"))
        id_cols = st.columns(2)
        patient_name = id_cols[0].text_input(
            t("patient_name"), placeholder=t("ph_name"), key="w_patient_name", on_change=clear_results
        )
        process_number = id_cols[1].text_input(
            t("case_number"),
            placeholder=t("ph_case"),
            help=t("help_case"),
            key="w_case_number",
            on_change=clear_results,
        )
        demo = st.columns(2)
        values[F_AGE] = number_field(
            demo[0], F_AGE)
        # The widget key includes the language so the selectbox is rebuilt (and its
        # displayed option translated) when the language changes; the chosen value is
        # kept separately and used as the default.
        sex_options = [1, 0]
        values[F_SEX] = demo[1].selectbox(
            flabel(F_SEX),
            options=sex_options,
            index=sex_options.index(st.session_state.get("sex_code", 1)),
            format_func=lambda code: t("male") if code == 1 else t("female"),
            key=f"{FEATURE_KEYS[F_SEX]}_{current_language()}",
            on_change=clear_results,
        )
        st.session_state["sex_code"] = values[F_SEX]

    with st.container(border=True):
        group_label(t("grp_kidney"))
        values[F_GFR] = number_field(
            st, F_GFR, help=t("help_gfr"))

    with st.container(border=True):
        group_label(t("grp_iron"))
        cols = st.columns(3)
        values[F_FERRITIN] = number_field(cols[0], F_FERRITIN)
        values[F_TSAT] = number_field(cols[1], F_TSAT)
        values[F_CHR] = number_field(
            cols[2], F_CHR)

    with st.container(border=True):
        group_label(t("grp_other"))
        cols = st.columns(2)
        values[F_CRP] = number_field(
            cols[0], F_CRP)
        values[F_HB] = number_field(
            cols[1], F_HB, help=t("help_hb"))
        values[F_FOLATE] = number_field(
            cols[0], F_FOLATE)
        values[F_B12] = number_field(cols[1], F_B12)

    submitted = st.button(t("run"), type="primary", use_container_width=True)

    if submitted:
        st.session_state["patient_name"] = patient_name.strip()
        st.session_state["process_number"] = process_number.strip()
        clear_results()
        st.session_state["classification_requested"] = False

        numbers = {
            name: parse_number(name, values[name]) for name in NUMERIC_FEATURES
        }
        if any(not values[name].strip() for name in NUMERIC_FEATURES):
            st.session_state["classification_error"] = ("fill_all", {})
        elif any(number is None for number in numbers.values()):
            invalid = [flabel(name) for name, number in numbers.items() if number is None]
            st.session_state["classification_error"] = (
                "invalid_values",
                {"fields": "; ".join(invalid)},
            )
        else:
            st.session_state["classification_input"] = {**values, **numbers}
            st.session_state["classification_requested"] = True


def diagnosis_html(classification: list[Any]) -> str:
    """Colourful diagnosis block (same look as the on-screen result) for the report document."""
    positives = positive_classifications(classification)
    anemia_positive = is_positive_result(classification[0])
    extra = len(positives) - (1 if anemia_positive else 0)
    if anemia_positive:
        sub = t("verdict_sub_one", n=extra) if extra == 1 else t("verdict_sub_many", n=extra)
        banner = (
            '<div class="verdict alert"><div class="txt">{title}'
            '<div class="sub">{sub}</div></div></div>'
        ).format(title=html.escape(t("verdict_anemia")), sub=html.escape(sub))
    else:
        banner = (
            '<div class="verdict ok"><div class="big">✓</div><div class="txt">{title}'
            '<div class="sub">{sub}</div></div></div>'
        ).format(title=html.escape(t("no_anemia")), sub=html.escape(t("no_anemia_sub")))
    tiles = "".join(
        f'<div class="tile{" main" if output == "Anemia" else ""}">'
        f'<div class="nm">{html.escape(olabel(output))}</div>'
        f'<span class="st">{html.escape(t("identified"))}</span></div>'
        for output in positives
        if output != "Anemia"  # already stated in the banner
    )
    return f'<section class="diagnosis">{banner}<div class="tiles">{tiles}</div></section>'


def render_report_document() -> None:
    report_html = report_markdown_to_html(st.session_state["clinical_report"])
    diagnosis = diagnosis_html(st.session_state["classification_result"])
    patient_name_html = html.escape(st.session_state.get("patient_name", "") or t("not_provided"))
    process_number_html = html.escape(st.session_state.get("process_number", "") or t("not_provided"))
    logo_html = ""
    if LOGO_PATH.is_file():
        logo_base64 = base64.b64encode(LOGO_PATH.read_bytes()).decode("ascii")
        logo_html = (
            f'<img class="brand-logo" src="data:image/png;base64,{logo_base64}" '
            'alt="Biosignals Group" />'
        )
    components.html(
        f"""
        <!doctype html>
        <html lang="{t("html_lang")}">
            <head>
                <meta charset="utf-8">
                <style>
                    @page {{ size: A4 landscape; margin: 12mm 15mm; }}
                    body {{ margin: 0; background: #fff; color: #000; font: 15px/1.6 Arial, sans-serif; }}
                    header {{ display: flex; align-items: center; gap: 24px; padding-bottom: 14px; border-bottom: 1px solid #888; }}
                    .brand-logo {{ width: 270px; max-height: 64px; object-fit: contain; }}
                    .brand-title {{ margin: 0; color: #000; font-size: 22px; }}
                    .brand-subtitle {{ margin: 2px 0 0; color: #000; font-size: 13px; }}
                    .patient {{ margin: 20px 0; color: #000; }}
                    h2, h3, h4 {{ margin: 1.1em 0 .35em; color: #000; }}
                    p {{ margin: .45em 0; color: #000; }}
                    li, strong {{ color: #000; }}
                    ul, ol {{ padding-left: 1.5em; }}
                    table {{ width: 100%; border-collapse: collapse; margin: .8em 0; table-layout: fixed; }}
                    th, td {{ border: 1px solid #444; padding: 8px; vertical-align: top; text-align: left; font-size: 13px; word-wrap: break-word; }}
                    th {{ background: #eee; width: 22%; }}
                    th:nth-child(1) {{ width: 8%; }}
                    th:nth-child(2) {{ width: 18%; }}
                    th:nth-child(3) {{ width: 40%; }}
                    th:nth-child(4) {{ width: 34%; }}
                    * {{ -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
                    .diagnosis {{ margin: 18px 0 8px; }}
                    .verdict {{ border-radius: 14px; padding: 14px 18px; display: flex; align-items: center; gap: 16px; margin-bottom: 12px; }}
                    .verdict.alert {{ background: #fdecec; border: 1px solid #f6c9ca; }}
                    .verdict.ok {{ background: #e6f6f3; border: 1px solid #bfe6df; }}
                    .verdict .big {{ font: 800 32px/1 Arial, sans-serif; }}
                    .verdict.alert .big {{ color: #e5484d; }}
                    .verdict.ok .big {{ color: #066b66; }}
                    .verdict .txt {{ font-weight: 700; font-size: 16px; }}
                    .verdict .sub {{ color: #5f7179; font-size: 13px; font-weight: 400; margin-top: 2px; }}
                    .tiles {{ display: flex; flex-wrap: wrap; gap: 10px; }}
                    .tile {{ flex: 1 1 150px; background: #fff4de; border: 1px solid #f2d9a3; border-radius: 12px; padding: 10px 14px; min-width: 0; }}
                    .tile.main {{ background: #fdecec; border-color: #f6c9ca; }}
                    .tile .nm {{ font-weight: 700; font-size: 14px; margin-bottom: 8px; }}
                    .tile .st {{ display: inline-block; font-size: 11px; font-weight: 700; padding: 3px 10px; border-radius: 999px; background: #d98a0b; color: #fff; }}
                    .tile.main .st {{ background: #e5484d; }}
                    .signature {{ margin-top: 56px; page-break-inside: avoid; break-inside: avoid; }}
                    .signature-line {{ width: 320px; max-width: 100%; margin-top: 48px; border-top: 1px solid #000; }}
                    .signature p {{ margin: 4px 0; }}
                    button {{ margin: 0 0 1rem; padding: .55rem .9rem; border: 1px solid #444; border-radius: 4px; background: #fff; color: #000; font: inherit; cursor: pointer; }}
                    @media print {{ button {{ display: none; }} }}
                </style>
            </head>
            <body>
                <button type="button" onclick="window.print()">{html.escape(t("print_btn"))}</button>
                <header>
                    {logo_html}
                    <div>
                        <h1 class="brand-title">ANEMIA-AI</h1>
                        <p class="brand-subtitle">{html.escape(t("doc_subtitle"))}</p>
                    </div>
                </header>
                <p class="patient"><strong>{html.escape(t("doc_patient"))}:</strong> {patient_name_html}</p>
                <p class="patient"><strong>{html.escape(t("doc_case"))}:</strong> {process_number_html}</p>
                {diagnosis}
                <main>{report_html}</main>
                <footer class="signature">
                    <div class="signature-line"></div>
                    <p>{html.escape(t("sig"))}</p>
                    <p>{html.escape(t("sig_name"))} __________________________________</p>
                    <p>{html.escape(t("sig_date"))} ____ / ____ / ________</p>
                </footer>
            </body>
        </html>
        """,
        height=760,
        scrolling=True,
    )
    #st.caption(t("doc_caption"))


# --------------------------------------------------------------------------- page


def on_language_change() -> None:
    # A generated report is in one language only: drop it so it can be regenerated.
    for key in ("clinical_report", "clinical_report_error"):
        st.session_state.pop(key, None)
    # The invalid-fields message contains translated labels, so drop it too.
    st.session_state.pop("classification_error", None)
    # Convert what is already typed, and keep it when the labels are translated.
    for feature in NUMERIC_FEATURES:
        localize_input(feature)
    for key in ("w_patient_name", "w_case_number"):
        st.session_state[key] = st.session_state.get(key, "")


st.session_state.setdefault("lang", "en")
lang_cols = st.columns([3, 2])
with lang_cols[1]:
    st.radio(
        "Language / Idioma",
        options=list(LANGUAGES),
        format_func=LANGUAGES.get,
        key="lang",
        horizontal=True,
        label_visibility="collapsed",
        on_change=on_language_change,
    )

classifier: Any | None = None
model_error: str | None = None
try:
    classifier = load_model(str(MODEL_PATH), MODEL_PATH.stat().st_mtime_ns)
    validate_model(classifier)
except Exception as error:
    model_error = str(error)

if LOGO_PATH.is_file():
    st.image(str(LOGO_PATH), width=300)

stage_placeholder = st.empty()

section("1", t("sec_1"))
render_form()

if st.session_state.get("classification_requested"):
    if classifier is None:
        st.session_state["classification_error"] = ("cls_unable", {"error": model_error})
    else:
        try:
            input_frame = pd.DataFrame(
                [[st.session_state["classification_input"][name] for name in FEATURES]],
                columns=FEATURES,
            )
            prediction = classifier.predict(input_frame)
            if prediction.shape != (1, len(OUTPUTS)):
                raise ValueError(
                    f"The model returned shape {prediction.shape}; expected (1, {len(OUTPUTS)})."
                )
            st.session_state["classification_result"] = prediction[0].tolist()
            st.session_state.pop("classification_error", None)
        except Exception as error:
            st.session_state["classification_error"] = ("cls_failed", {"error": str(error)})
    st.session_state["classification_requested"] = False

if st.session_state.get("classification_error"):
    error_key, error_values = st.session_state["classification_error"]
    st.error(t(error_key, **error_values) if error_values else t(error_key))

has_result = "classification_result" in st.session_state
has_report = bool(st.session_state.get("clinical_report"))

if has_result:
    result_values = st.session_state["classification_result"]
    positive_findings = positive_classifications(result_values)

    section("2", t("sec_2"))
    render_results(result_values)

    section("3", t("sec_3"))
    # Gemini credentials/model come from the environment or .streamlit/secrets.toml
    # (GEMINI_API_KEY, GEMINI_MODEL); they are not shown in the interface.
    gemini_api_key = configured_value("GEMINI_API_KEY").strip()
    gemini_model = configured_value("GEMINI_MODEL", "gemini-2.5-flash-lite").strip()

    generate_report = st.button(
        t("gen_btn"),
        type="primary",
        use_container_width=True,
        disabled=not (gemini_api_key and gemini_model and positive_findings),
    )
    # Shown only when the button is disabled, to explain why.
    if not positive_findings:
        st.caption(t("no_eligible"))
    elif not gemini_api_key:
        st.caption(t("add_key"))

    if generate_report:
        try:
            with st.spinner(t("spinner")):
                st.session_state["clinical_report"] = generate_clinical_report(
                    gemini_api_key,
                    gemini_model,
                    result_values,
                    current_language(),
                )
            st.session_state.pop("clinical_report_error", None)
            has_report = True
        except requests.RequestException:
            st.session_state["clinical_report_error"] = t("err_contact")
        except ValueError as error:
            st.session_state["clinical_report_error"] = str(error)
        except (KeyError, IndexError, TypeError):
            st.session_state["clinical_report_error"] = t("err_format")

    if st.session_state.get("clinical_report_error"):
        st.error(st.session_state["clinical_report_error"])
    if st.session_state.get("clinical_report"):
        has_report = True
        render_report_document()

with stage_placeholder.container():
    render_hero(3 if has_report else 2 if has_result else 1)
