"""
Application Streamlit SDK — regroupe 3 outils :
  1. Saisie Facture   : extraction de factures fournisseurs (BL) depuis PDF/ZIP
  2. Saisie Situation : extraction des factures de situation clients (PDF)
                        (Génération automatique ou mise à jour gérée en arrière-plan)
  3. Suivi MO         : récap des jours travaillés par chantier (Excel "Suivi heures")
                        + récap multi-mois par chantier (à partir des récaps mensuels)
"""

import io
import zipfile
import tempfile
from pathlib import Path

import openpyxl
import streamlit as st

from core import saisie_facture, saisie_situation, suivi_mo

st.set_page_config(page_title="Outils SDK", layout="wide")

st.title("Outils SDK")

tab1, tab2, tab3 = st.tabs(["Saisie Facture", "Saisie Situation", "Suivi MO"])


def get_api_key() -> str:
    key = st.secrets.get("ANTHROPIC_API_KEY", "")
    if not key:
        st.error("Clé API Anthropic manquante. Configurez ANTHROPIC_API_KEY dans les secrets.")
    return key


@st.cache_data(show_spinner=False)
def _read_first_sheet_title(file_bytes: bytes) -> str:
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), read_only=True)
        title = wb.sheetnames[0] if wb.sheetnames else ""
        wb.close()
        return title
    except Exception:
        return ""


# ─────────────────────────────────────────────────────────────────────────────
# TAB 1 : SAISIE FACTURE
# ─────────────────────────────────────────────────────────────────────────────
with tab1:
    st.header("Saisie Facture (fournisseurs)")
    st.write("Envoyez un ou plusieurs PDF, ou un fichier ZIP contenant des PDF.")

    uploaded_files = st.file_uploader(
        "PDF ou ZIP",
        type=["pdf", "zip"],
        accept_multiple_files=True,
        key="facture_upload",
    )

    if st.button("Lancer l'extraction", key="facture_run"):
        # un nouveau lancement efface l'ancien résultat (sinon un échec laisserait l'ancien fichier téléchargeable)
        st.session_state.pop("facture_xlsx", None)
        st.session_state.pop("facture_echecs", None)
        api_key = get_api_key()

        if not uploaded_files:
            st.warning("Aucun fichier envoyé.")
        elif api_key:
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_path = Path(tmpdir)
                pdf_paths = []

                for f in uploaded_files:
                    if f.name.lower().endswith(".zip"):
                        with zipfile.ZipFile(io.BytesIO(f.read())) as zf:
                            for member in zf.namelist():
                                if member.endswith("/") or "__MACOSX" in member:
                                    continue
                                if not member.lower().endswith(".pdf"):
                                    continue
                                target = tmp_path / Path(member).name
                                with zf.open(member) as src, open(target, "wb") as dst:
                                    dst.write(src.read())
                                pdf_paths.append(target)
                    else:
                        target = tmp_path / f.name
                        with open(target, "wb") as dst:
                            dst.write(f.read())
                        pdf_paths.append(target)

                if not pdf_paths:
                    st.warning("Aucun PDF trouvé dans les fichiers envoyés.")
                else:
                    st.info(f"{len(pdf_paths)} PDF à traiter...")
                    log_area = st.empty()
                    logs = []

                    def log(msg):
                        logs.append(str(msg))
                        log_area.text("\n".join(logs[-30:]))

                    with st.spinner("Extraction en cours..."):
                        try:
                            xlsx, echecs = saisie_facture.traiter(pdf_paths, api_key, log=log)
                            st.session_state["facture_xlsx"] = xlsx
                            st.session_state["facture_echecs"] = echecs
                            if echecs:
                                st.warning(
                                    f"Extraction terminée avec des problèmes sur {len(echecs)} fichier(s) — voir ci-dessous."
                                )
                            else:
                                st.success("Extraction terminée.")
                        except Exception as e:
                            st.error(f"Erreur : {e}")

    for echec in st.session_state.get("facture_echecs", []):
        st.warning(f"**{echec['fichier']}** : " + " ; ".join(echec["erreurs"]))

    if "facture_xlsx" in st.session_state:
        st.download_button(
            "Télécharger le fichier Excel",
            data=st.session_state["facture_xlsx"],
            file_name="saisie_facture.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="facture_download",
            on_click="ignore",
        )


# ─────────────────────────────────────────────────────────────────────────────
# TAB 2 : SAISIE SITUATION
# ─────────────────────────────────────────────────────────────────────────────
with tab2:
    st.header("Saisie Situation (factures clients)")
    st.write("Envoyez le PDF de facturation mensuelle pour générer ou mettre à jour le suivi.")

    pdf_situation = st.file_uploader("PDF de facturation", type=["pdf"], key="situation_pdf")

    if st.button("Lancer l'extraction", key="situation_run"):
        st.session_state.pop("situation_xlsx", None)
        st.session_state.pop("situation_erreurs", None)
        api_key = get_api_key()

        if not pdf_situation:
            st.warning("Merci d'envoyer le PDF.")
        elif api_key:
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_path = Path(tmpdir)

                pdf_path = tmp_path / pdf_situation.name
                with open(pdf_path, "wb") as f:
                    f.write(pdf_situation.read())

                log_area = st.empty()
                logs = []

                def log(msg):
                    logs.append(str(msg))
                    log_area.text("\n".join(logs[-30:]))

                with st.spinner("Extraction en cours..."):
                    try:
                        xlsx, erreurs = saisie_situation.traiter(str(pdf_path), api_key, log=log)
                        st.session_state["situation_xlsx"] = xlsx
                        st.session_state["situation_erreurs"] = erreurs
                        if erreurs:
                            st.warning("Extraction terminée avec des problèmes — voir ci-dessous.")
                        else:
                            st.success("Extraction terminée.")
                    except Exception as e:
                        st.error(f"Erreur : {e}")

    for erreur in st.session_state.get("situation_erreurs", []):
        st.warning(erreur)

    if "situation_xlsx" in st.session_state:
        st.download_button(
            "Télécharger le fichier Excel mis à jour",
            data=st.session_state["situation_xlsx"],
            file_name="suivi_facturation.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="situation_download",
            on_click="ignore",
        )


# ─────────────────────────────────────────────────────────────────────────────
# TAB 3 : SUIVI MO
# ─────────────────────────────────────────────────────────────────────────────
with tab3:
    st.header("Suivi MO")
    st.write("Envoyez le fichier Excel source.")

    mo_xlsx = st.file_uploader("Fichier Excel source", type=["xlsx"], key="mo_upload")
    mois_label = st.text_input("Libellé du mois (optionnel)", value="", key="mo_mois")

    if st.button("Générer le récap", key="mo_run"):
        if not mo_xlsx:
            st.warning("Merci d'envoyer un fichier Excel.")
        else:
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_path = Path(tmpdir) / mo_xlsx.name
                with open(tmp_path, "wb") as f:
                    f.write(mo_xlsx.read())

                with st.spinner("Génération en cours..."):
                    try:
                        st.session_state["mo_recap_xlsx"] = suivi_mo.traiter(
                            str(tmp_path), mois_label=mois_label, log=st.write
                        )
                        st.success("Récap généré.")
                    except Exception as e:
                        st.error(f"Erreur : {e}")

    if "mo_recap_xlsx" in st.session_state:
        st.download_button(
            "Télécharger le récap",
            data=st.session_state["mo_recap_xlsx"],
            file_name="recap_chantiers.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="mo_recap_download",
            on_click="ignore",
        )

    st.divider()

    # ─────────────────────────────────────────────────────────────────────
    # SOUS-SECTION : RÉCAP PAR CHANTIER (MULTI-MOIS)
    # ─────────────────────────────────────────────────────────────────────
    st.subheader("Récap par chantier (tous les mois)")
    st.write(
        "Envoyez plusieurs fichiers *récap mensuel* générés ci-dessus. "
        "Le fichier produit contiendra **un onglet par chantier**, "
        "récapitulant les jours travaillés mois par mois."
    )

    mo_multi_files = st.file_uploader(
        "Fichiers récap mensuels",
        type=["xlsx"],
        accept_multiple_files=True,
        key="mo_multi_upload",
    )

    if mo_multi_files:
        st.write("Vérifiez / ajustez le libellé de chaque mois (utilisé comme nom de colonne) :")
        mois_labels_input = {}
        for f in mo_multi_files:
            sheet_title = _read_first_sheet_title(f.getvalue())
            guess = suivi_mo.guess_month_label(f.name, sheet_title)
            mois_labels_input[f.name] = st.text_input(
                f"Libellé pour « {f.name} »", value=guess, key=f"mo_multi_label_{f.name}"
            )

        if st.button("Générer le récap par chantier", key="mo_multi_run"):
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_path = Path(tmpdir)
                fichiers = []
                for f in mo_multi_files:
                    target = tmp_path / f.name
                    with open(target, "wb") as dst:
                        dst.write(f.getvalue())
                    fichiers.append((mois_labels_input[f.name], str(target)))

                with st.spinner("Génération en cours..."):
                    try:
                        st.session_state["mo_multi_xlsx"] = suivi_mo.traiter_multi(
                            fichiers, log=st.write
                        )
                        st.success("Récap par chantier généré.")
                    except Exception as e:
                        st.error(f"Erreur : {e}")

    if "mo_multi_xlsx" in st.session_state:
        st.download_button(
            "Télécharger le récap par chantier",
            data=st.session_state["mo_multi_xlsx"],
            file_name="recap_par_chantier.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="mo_multi_download",
            on_click="ignore",
        )
