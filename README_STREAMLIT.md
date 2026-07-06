# WEB_APP_03_07 - Deploy Streamlit

## File da caricare su GitHub

Caricare nella repository:

- WEB_APP_03_07.py
- requirements.txt
- packages.txt
- .streamlit/config.toml
- .gitignore

Non caricare `.env` e non caricare `.streamlit/secrets.toml` con chiavi reali.

## Avvio locale

```bash
pip install -r requirements.txt
streamlit run WEB_APP_03_07.py
```

## Deploy su Streamlit Community Cloud

1. Crea una repository GitHub, ad esempio `WEB_APP_03_07`.
2. Carica i file indicati sopra.
3. Entra in Streamlit Community Cloud.
4. Clicca `Create app`.
5. Seleziona repository, branch `main` e file principale `WEB_APP_03_07.py`.
6. In `Advanced settings > Secrets`, inserisci eventuali chiavi, ad esempio:

```toml
OPENAI_API_KEY="sk-..."
```

7. Clicca `Deploy`.

## Nota importante

Gli account email IMAP su Streamlit Cloud funzionano solo se il provider consente accesso IMAP da server cloud e se usi password app/autorizzazioni corrette. Per Gmail/Outlook spesso serve una password per app o configurazione specifica.
