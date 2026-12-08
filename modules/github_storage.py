import base64
import requests
import streamlit as st
from urllib.parse import quote


def get_github_config():
    """Obtiene las credenciales desde Streamlit Secrets."""

    try:
        token = st.secrets["GITHUB_TOKEN"]
        repo = st.secrets["GITHUB_REPO"]
        branch = st.secrets.get("GITHUB_BRANCH", "main")

        if not token or not repo:
            raise ValueError("Falta configurar el token o repositorio.")

        return token, repo, branch

    except Exception as e:
        raise RuntimeError(
            f"Error leyendo GitHub Secrets: {e}"
        )


def github_headers():
    token, _, _ = get_github_config()

    return {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28"
    }


def github_api_url(path=""):
    _, repo, _ = get_github_config()

    encoded_path = quote(path.strip("/"), safe="/")

    url = f"https://api.github.com/repos/{repo}/contents"

    if encoded_path:
        url += f"/{encoded_path}"

    return url


def github_upload_file(file_path, file_content, commit_message):
    """
    Guarda un archivo en GitHub.
    Si ya existe, actualiza su contenido.
    """

    token, repo, branch = get_github_config()

    url = github_api_url(file_path)
    headers = github_headers()

    # Comprobar si el archivo ya existe
    response = requests.get(
        url,
        headers=headers,
        params={"ref": branch},
        timeout=30
    )

    sha = None

    if response.status_code == 200:
        sha = response.json().get("sha")

    elif response.status_code != 404:
        raise RuntimeError(
            f"No se pudo consultar GitHub: {response.text}"
        )

    # Preparar contenido
    encoded_content = base64.b64encode(
        file_content
    ).decode("utf-8")

    payload = {
        "message": commit_message,
        "content": encoded_content,
        "branch": branch
    }

    if sha:
        payload["sha"] = sha

    # Subir archivo
    response = requests.put(
        url,
        headers=headers,
        json=payload,
        timeout=60
    )

    if response.status_code not in (200, 201):
        raise RuntimeError(
            f"Error guardando archivo en GitHub: {response.text}"
        )

    return response.json()


def github_download_file(file_path):
    """Descarga un archivo almacenado en GitHub."""

    _, _, branch = get_github_config()

    response = requests.get(
        github_api_url(file_path),
        headers={
            **github_headers(),
            "Accept": "application/vnd.github.raw"
        },
        params={"ref": branch},
        timeout=60
    )

    if response.status_code == 404:
        return None

    if response.status_code != 200:
        raise RuntimeError(
            f"Error descargando archivo: {response.text}"
        )

    return response.content


def github_file_exists(file_path):
    """Comprueba si existe un archivo en GitHub."""

    _, _, branch = get_github_config()

    response = requests.get(
        github_api_url(file_path),
        headers=github_headers(),
        params={"ref": branch},
        timeout=30
    )

    if response.status_code == 404:
        return False

    if response.status_code != 200:
        raise RuntimeError(
            f"Error comprobando archivo: {response.text}"
        )

    return True

