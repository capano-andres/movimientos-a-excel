"""Base de proveedores dados de alta en Addisyc.

Es sólo una lista de CUIT (11 dígitos, uno por línea, sin nombres) en
data/proveedores_cuits.txt, común a todas las empresas como la tabla de
proveedores de Addisyc. Sirve para mostrar, antes de importar retenciones, qué
agentes de retención falta dar de alta.

El archivo vive en el repositorio de GitHub: Streamlit Cloud lo trae en cada
reinicio. La carga inicial salió del PDF "Listado de Proveedores" de Mendez
(02/12/2026); después sólo crece cuando la app agrega los CUIT nuevos al generar un
.zip: con token configurado los commitea directo en GitHub con la API de
contenidos, así no se pierden al reiniciar. Sin módulos de Streamlit: la app
maneja secrets, caché y mensajes.
"""
import base64
import re
from pathlib import Path

import requests

CUITS_PATH = Path(__file__).parent / 'data' / 'proveedores_cuits.txt'
GITHUB_API = 'https://api.github.com'


class GitHubError(Exception):
    pass


def normalizar_cuits(valores) -> set:
    """Set de CUIT de 11 dígitos (acepta '30-12345678-9', números, etc.)."""
    return {c for c in (re.sub(r'\D', '', str(v)) for v in valores)
            if len(c) == 11 and c != '00000000000'}


def serializar(cuits) -> str:
    return '\n'.join(sorted(cuits)) + '\n'


def cargar_local() -> set:
    if not CUITS_PATH.exists():
        return set()
    return normalizar_cuits(CUITS_PATH.read_text(encoding='utf-8').split())


def guardar_local(cuits):
    CUITS_PATH.parent.mkdir(parents=True, exist_ok=True)
    tmp = CUITS_PATH.with_suffix('.tmp')
    tmp.write_text(serializar(cuits), encoding='utf-8', newline='\n')
    tmp.replace(CUITS_PATH)


class RepoGitHub:
    """Lee y actualiza el archivo de CUIT en GitHub (API de contenidos)."""

    def __init__(self, token, repo, branch='main', path='data/proveedores_cuits.txt'):
        self.repo, self.branch, self.path = repo, branch, path
        self._headers = {
            'Authorization': f'Bearer {token}',
            'Accept': 'application/vnd.github+json',
            'X-GitHub-Api-Version': '2022-11-28',
        }
        self._url = f'{GITHUB_API}/repos/{repo}/contents/{path}'

    def _error(self, r):
        try:
            msg = r.json().get('message', '')
        except ValueError:
            msg = r.text[:200]
        if r.status_code in (401, 403):
            msg = f'token sin permiso o vencido ({msg})'
        return GitHubError(f'GitHub respondió {r.status_code}: {msg}')

    def leer(self):
        """(set de CUIT, sha del archivo) — sha None si el archivo no existe."""
        try:
            r = requests.get(self._url, params={'ref': self.branch}, headers=self._headers, timeout=20)
        except requests.RequestException as e:
            raise GitHubError(f'sin conexión con GitHub ({e})')
        if r.status_code == 404:
            return set(), None
        if not r.ok:
            raise self._error(r)
        j = r.json()
        texto = base64.b64decode(j.get('content') or '').decode('utf-8')
        return normalizar_cuits(texto.split()), j['sha']

    def agregar(self, nuevos, motivo=''):
        """Suma CUIT al archivo en GitHub (unión con lo que ya hay) en un commit.
        Reintenta si otro cambio lo modificó en el medio. Devuelve
        (cantidad agregada, set completo)."""
        nuevos = normalizar_cuits(nuevos)
        for _ in range(3):
            remoto, sha = self.leer()
            faltan = nuevos - remoto
            if not faltan:
                return 0, remoto
            todos = remoto | nuevos
            body = {
                'message': f'Proveedores Addisyc: +{len(faltan)} CUIT' + (f' ({motivo})' if motivo else ''),
                'content': base64.b64encode(serializar(todos).encode('utf-8')).decode('ascii'),
                'branch': self.branch,
            }
            if sha:
                body['sha'] = sha
            try:
                r = requests.put(self._url, json=body, headers=self._headers, timeout=30)
            except requests.RequestException as e:
                raise GitHubError(f'sin conexión con GitHub ({e})')
            if r.status_code in (200, 201):
                return len(faltan), todos
            if r.status_code != 409:  # 409 = el archivo cambió en el medio: reintentar
                raise self._error(r)
        raise GitHubError('el archivo cambió varias veces mientras se guardaba; probá de nuevo.')
