import base64
import requests
import streamlit as st
from urllib.parse import quote


# =====================================================
# 1. CONFIGURACIÓN DE GITHUB
# =====================================================

def get_github_config():
    try:
        token = st.secrets["GITHUB_TOKEN"]
        repo = st.secrets["GITHUB_REPO"]
        branch = st.secrets.get("GITHUB_BRANCH", "main")

        if not token or not repo:
            raise ValueError(
                "Falta configurar GITHUB_TOKEN o GITHUB_REPO."
            )

        return (
            str(token).strip(),
            str(repo).strip().strip("/"),
            str(branch).strip()
        )

    except Exception as e:
        raise RuntimeError(
            f"No se pudo leer la configuración de GitHub: {e}"
        )


# =====================================================
# 2. ENCABEZADOS
# =====================================================

def github_headers(raw=False):
    token, _, _ = get_github_config()

    return {
        "Authorization": f"Bearer {token}",
        "Accept": (
            "application/vnd.github.raw"
            if raw
            else "application/vnd.github+json"
        ),
        "X-GitHub-Api-Version": "2022-11-28"
    }


# =====================================================
# 3. CONSTRUIR URL
# =====================================================

def github_api_url(path=""):
    _, repo, _ = get_github_config()

    encoded_path = quote(
        str(path).strip("/"),
        safe="/"
    )

    url = (
        f"https://api.github.com/repos/"
        f"{repo}/contents"
    )

    if encoded_path:
        url += f"/{encoded_path}"

    return url


# =====================================================
# 4. VERIFICAR CONEXIÓN Y RAMA
# =====================================================

def github_check_connection():
    _, repo, branch = get_github_config()

    base_url = f"https://api.github.com/repos/{repo}"

    response = requests.get(
        base_url,
        headers=github_headers(),
        timeout=30
    )

    if response.status_code != 200:
        raise RuntimeError(
            f"No se pudo acceder al repositorio. "
            f"Código {response.status_code}: {response.text}"
        )

    datos_repo = response.json()

    branch_url = (
        f"https://api.github.com/repos/"
        f"{repo}/branches/{quote(branch, safe='')}"
    )

    response_branch = requests.get(
        branch_url,
        headers=github_headers(),
        timeout=30
    )

    if response_branch.status_code != 200:
        raise RuntimeError(
            f"No se encontró la rama '{branch}'. "
            f"Comprueba GITHUB_BRANCH. "
            f"Detalle: {response_branch.text}"
        )

    return {
        "repository": repo,
        "branch": branch,
        "default_branch": datos_repo.get("default_branch")
    }


# =====================================================
# 5. GUARDAR ARCHIVO
# =====================================================

def github_upload_file(
    file_path,
    file_content,
    commit_message
):
    """Crea o reemplaza un archivo en GitHub."""

    _, _, branch = get_github_config()

    if not isinstance(file_content, bytes):
        file_content = bytes(file_content)

    if not file_content:
        raise ValueError("El archivo está vacío.")

    path = str(file_path).strip("/")

    if not path:
        raise ValueError("La ruta del archivo está vacía.")

    url = github_api_url(path)
    headers = github_headers()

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
            f"Error consultando el archivo en GitHub. "
            f"Código {response.status_code}: {response.text}"
        )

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

    response = requests.put(
        url,
        headers=headers,
        json=payload,
        timeout=90
    )

    if response.status_code not in (200, 201):
        raise RuntimeError(
            f"GitHub rechazó la carga. "
            f"Código {response.status_code}: {response.text}"
        )

    resultado = response.json()

    nuevo_sha = resultado.get(
        "content", {}
    ).get("sha")

    if not nuevo_sha:
        raise RuntimeError(
            "GitHub respondió, pero no devolvió el SHA del archivo."
        )

    verificacion = requests.get(
        url,
        headers=github_headers(),
        params={"ref": branch},
        timeout=30
    )

    if verificacion.status_code != 200:
        raise RuntimeError(
            "El archivo se envió, pero no se pudo verificar "
            "su existencia en GitHub."
        )

    if verificacion.json().get("sha") != nuevo_sha:
        raise RuntimeError(
            "La verificación SHA no coincide. "
            "No se puede confirmar la actualización."
        )

    return resultado


# =====================================================
# 6. DESCARGAR ARCHIVO
# =====================================================

def github_download_file(file_path):
    _, _, branch = get_github_config()

    response = requests.get(
        github_api_url(file_path),
        headers=github_headers(raw=True),
        params={"ref": branch},
        timeout=90
    )

    if response.status_code == 404:
        return None

    if response.status_code != 200:
        raise RuntimeError(
            f"Error descargando archivo de GitHub. "
            f"Código {response.status_code}: {response.text}"
        )

    return response.content


# =====================================================
# 7. COMPROBAR EXISTENCIA
# =====================================================

def github_file_exists(file_path):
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


# =====================================================
# 8. INFORMACIÓN DEL ARCHIVO
# =====================================================

def github_file_info(file_path):
    _, _, branch = get_github_config()

    response = requests.get(
        github_api_url(file_path),
        headers=github_headers(),
        params={"ref": branch},
        timeout=30
    )

    if response.status_code == 404:
        return None

    if response.status_code != 200:
        raise RuntimeError(
            f"Error consultando información: {response.text}"
        )

    datos = response.json()

    return {
        "name": datos.get("name"),
        "path": datos.get("path"),
        "sha": datos.get("sha"),
        "size": datos.get("size"),
        "html_url": datos.get("html_url")
    }


# =====================================================
# 9. ALIAS DE COMPATIBILIDAD
# =====================================================

def descargar_archivo_github(file_path):
    """
    Mantiene compatibilidad con páginas que utilizan
    el nombre descargar_archivo_github.
    """
    return github_download_file(file_path)
    
