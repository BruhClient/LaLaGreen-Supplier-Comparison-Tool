"""
secrets_reader.py — Read .streamlit/secrets.toml for CLI scripts.
Handles UTF-8 BOM (added by some editors / Windows PowerShell).
The Streamlit app uses st.secrets directly and doesn't need this.
"""
import os
import tomllib


def read_secrets() -> dict:
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".streamlit", "secrets.toml")
    with open(path, "rb") as f:
        content = f.read()
    if content.startswith(b"\xef\xbb\xbf"):  # strip UTF-8 BOM
        content = content[3:]
    return tomllib.loads(content.decode("utf-8"))


def get_api_key() -> str | None:
    key = os.environ.get("ANTHROPIC_API_KEY")
    if key:
        return key
    try:
        return read_secrets().get("anthropic_api_key")
    except Exception as e:
        print(f"Warning: could not read secrets.toml: {e}")
        return None
