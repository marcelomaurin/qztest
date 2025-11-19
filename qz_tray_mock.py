import configparser
import os
import json
from datetime import datetime
from typing import Any, Dict, Tuple, Optional

from fastapi import FastAPI, Request
from fastapi.responses import JSONResponse

try:
    import win32print
except ImportError:
    win32print = None  # Será tratado no send_to_printer

# -------------------------------------------------------------------
# Carrega configuração
# -------------------------------------------------------------------

CONFIG_PATH = os.path.join(os.getcwd(), "setup.cfg")

print(f"[QZMock] Procurando config em: {CONFIG_PATH}")

config = configparser.ConfigParser()
if not os.path.exists(CONFIG_PATH):
    print("[QZMock] setup.cfg NÃO encontrado, usando defaults.")
    config.add_section("qzmock")
    config.set("qzmock", "host", "0.0.0.0")
    config.set("qzmock", "secure_port", "8181")
    config.set("qzmock", "insecure_port", "8282")
    config.set("qzmock", "printer_name", "default")
else:
    config.read(CONFIG_PATH)

host = config.get("qzmock", "host", fallback="0.0.0.0")
secure_port = config.getint("qzmock", "secure_port", fallback=8181)
insecure_port = config.getint("qzmock", "insecure_port", fallback=8282)
printer_name_cfg = config.get("qzmock", "printer_name", fallback="default")


def resolve_printer_name(cfg_name: str) -> Optional[str]:
    """Resolve o nome real da impressora no Windows."""
    if win32print is None:
        print("[QZMock] pywin32 não encontrado, impressão REAL desabilitada.")
        return None

    cfg_name = (cfg_name or "").strip()

    try:
        if not cfg_name or cfg_name.lower() == "default":
            name = win32print.GetDefaultPrinter()
            print(f"[QZMock] Usando impressora padrão do Windows: {name}")
            return name

        # Procura por nome exato (case-insensitive)
        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        printers = win32print.EnumPrinters(flags)
        for _flags, _desc, name, _comment in printers:
            if name.lower() == cfg_name.lower():
                print(f"[QZMock] Impressora encontrada: {name}")
                return name

        # Não achou, cai na padrão
        default_name = win32print.GetDefaultPrinter()
        print(
            f"[QZMock] Impressora '{cfg_name}' não encontrada. "
            f"Caindo na impressora padrão: {default_name}"
        )
        return default_name
    except Exception as e:
        print(f"[QZMock] Erro ao resolver impressora: {e}")
        return None


resolved_printer_name = resolve_printer_name(printer_name_cfg)

print("[QZMock] Config carregada:")
print(f"         host          = {host}")
print(f"         secure_port   = {secure_port}")
print(f"         insecure_port = {insecure_port}")
print(f"         printer_name  = {printer_name_cfg} (resolvida: {resolved_printer_name})")
print(f"[QZMock] Usando config: {CONFIG_PATH}")

# -------------------------------------------------------------------
# Estado global
# -------------------------------------------------------------------


class QZMockState:
    def __init__(self) -> None:
        self.version: str = "2.1.0-4"
        self.debug: bool = False

        # websocket mock
        self.ws_active: bool = False
        self.ws_host: str = host
        self.ws_port: int = insecure_port
        self.ws_socket_desc: str = "mock-socket"
        self.ws_last_options: Dict[str, Any] = {}
        self.ws_closed_callbacks: Any = None
        self.ws_error_callbacks: Any = None

        # tipos de função
        self.promise_type: Optional[str] = None
        self.sha256_type: Optional[str] = None
        self.websocket_type: Optional[str] = None

    # ----------------- Versão -----------------

    def get_version(self) -> str:
        return self.version

    @staticmethod
    def _parse_version_str(v: str) -> Tuple[int, int, int, int]:
        # "2.1.0-4" -> (2,1,0,4)
        build = 0
        if "-" in v:
            base, build_str = v.split("-", 1)
            try:
                build = int(build_str)
            except ValueError:
                build = 0
        else:
            base = v
        parts = base.split(".")
        nums = []
        for p in parts:
            try:
                nums.append(int(p))
            except ValueError:
                nums.append(0)
        while len(nums) < 3:
            nums.append(0)
        return nums[0], nums[1], nums[2], build

    @staticmethod
    def _build_tuple(
        major: Any,
        minor: Any = None,
        patch: Any = None,
        build: Any = None,
    ) -> Tuple[int, int, int, int]:
        def conv(x: Any) -> int:
            if x is None:
                return 0
            try:
                return int(x)
            except (ValueError, TypeError):
                return 0

        return conv(major), conv(minor), conv(patch), conv(build)

    def is_version(self, major, minor=None, patch=None, build=None) -> bool:
        current = self._parse_version_str(self.version)
        target = self._build_tuple(major, minor, patch, build)
        return current == target

    def is_version_greater(self, major, minor=None, patch=None, build=None) -> bool:
        current = self._parse_version_str(self.version)
        target = self._build_tuple(major, minor, patch, build)
        return current > target

    def is_version_less(self, major, minor=None, patch=None, build=None) -> bool:
        current = self._parse_version_str(self.version)
        target = self._build_tuple(major, minor, patch, build)
        return current < target


state = QZMockState()

# -------------------------------------------------------------------
# Função de impressão
# -------------------------------------------------------------------


def send_to_printer(text: str) -> None:
    """Envia texto bruto para a impressora configurada."""
    if resolved_printer_name is None or win32print is None:
        print("[QZMock] Impressão REAL desabilitada (sem pywin32 ou impressora).")
        print("--------- CONTEÚDO QUE SERIA IMPRESSO ---------")
        print(text)
        print("------------------------------------------------")
        return

    try:
        hprinter = win32print.OpenPrinter(resolved_printer_name)
        try:
            # RAW para impressoras térmicas / Zebra
            job_info = ("QZMock Job", None, "RAW")
            win32print.StartDocPrinter(hprinter, 1, job_info)
            win32print.StartPagePrinter(hprinter)
            # encoding simples
            data_bytes = text.encode("cp1252", errors="replace")
            win32print.WritePrinter(hprinter, data_bytes)
            win32print.EndPagePrinter(hprinter)
            win32print.EndDocPrinter(hprinter)
        finally:
            win32print.ClosePrinter(hprinter)
        print(f"[QZMock] Enviado para impressora: {resolved_printer_name}")
    except Exception as e:
        print(f"[QZMock] ERRO ao imprimir: {e}")
        print("--------- CONTEÚDO QUE NÃO FOI IMPRESSO ---------")
        print(text)
        print("--------------------------------------------------")


def build_receipt_from_request(
    request: Request, body_bytes: bytes
) -> str:
    """Monta um texto com caminho e parâmetros para impressão em QUALQUER requisição."""
    try:
        body_text = body_bytes.decode("utf-8", errors="replace")
    except Exception:
        body_text = repr(body_bytes)

    lines = []
    lines.append("=== QZMock Request ===")
    lines.append(f"Data/Hora: {datetime.now().isoformat(sep=' ', timespec='seconds')}")
    lines.append(f"Método:    {request.method}")
    lines.append(f"Caminho:   {request.url.path}")
    lines.append(f"Query:     {request.url.query}")
    lines.append("")
    lines.append("--- Cabeçalhos ---")
    for k, v in request.headers.items():
        lines.append(f"{k}: {v}")
    lines.append("")
    lines.append("--- Corpo ---")
    lines.append(body_text)
    lines.append("====================")
    return "\n".join(lines)


# -------------------------------------------------------------------
# App FastAPI + middleware para logar/imprimir TUDO
# -------------------------------------------------------------------

app = FastAPI(title="QZ Tray Mock", version="1.0.0")


@app.middleware("http")
async def log_and_print_middleware(request: Request, call_next):
    body = await request.body()

    print("\n[QZMock] Requisição recebida:")
    print(f"  {request.method} {request.url}")
    try:
        as_json = json.loads(body.decode("utf-8"))
        print("  Corpo JSON:", json.dumps(as_json, indent=2, ensure_ascii=False))
    except Exception:
        print("  Corpo (texto):", body.decode("utf-8", errors="replace"))

    # imprime sempre um "comprovante" da chamada
    receipt_text = build_receipt_from_request(request, body)
    send_to_printer(receipt_text)

    response = await call_next(request)
    return response


# -------------------------------------------------------------------
# qz.api (compatibilidade)
# -------------------------------------------------------------------

@app.get("/api/getVersion")
async def api_get_version():
    """Simula qz.api.getVersion()"""
    return {"version": state.get_version()}


@app.post("/api/isVersion")
async def api_is_version(payload: Dict[str, Any]):
    major = payload.get("major")
    minor = payload.get("minor")
    patch = payload.get("patch")
    build = payload.get("build")
    result = state.is_version(major, minor, patch, build)
    return {"result": result}


@app.post("/api/isVersionGreater")
async def api_is_version_greater(payload: Dict[str, Any]):
    major = payload.get("major")
    minor = payload.get("minor")
    patch = payload.get("patch")
    build = payload.get("build")
    result = state.is_version_greater(major, minor, patch, build)
    return {"result": result}


@app.post("/api/isVersionLess")
async def api_is_version_less(payload: Dict[str, Any]):
    major = payload.get("major")
    minor = payload.get("minor")
    patch = payload.get("patch")
    build = payload.get("build")
    result = state.is_version_less(major, minor, patch, build)
    return {"result": result}


@app.post("/api/showDebug")
async def api_show_debug(payload: Dict[str, Any]):
    show = bool(payload.get("show", False))
    state.debug = show
    print(f"[QZMock] Debug = {state.debug}")
    return {"debug": state.debug}


@app.post("/api/setPromiseType")
async def api_set_promise_type(payload: Dict[str, Any]):
    state.promise_type = str(payload.get("promiser", "unset"))
    print(f"[QZMock] setPromiseType = {state.promise_type}")
    return {"status": "ok", "promiseType": state.promise_type}


@app.post("/api/setSha256Type")
async def api_set_sha256_type(payload: Dict[str, Any]):
    state.sha256_type = str(payload.get("hasher", "unset"))
    print(f"[QZMock] setSha256Type = {state.sha256_type}")
    return {"status": "ok", "sha256Type": state.sha256_type}


@app.post("/api/setWebSocketType")
async def api_set_websocket_type(payload: Dict[str, Any]):
    state.websocket_type = str(payload.get("ws", "unset"))
    print(f"[QZMock] setWebSocketType = {state.websocket_type}")
    return {"status": "ok", "websocketType": state.websocket_type}


# -------------------------------------------------------------------
# qz.websocket (simulado via HTTP)
# -------------------------------------------------------------------

@app.post("/websocket/connect")
async def ws_connect(payload: Dict[str, Any] = None):
    payload = payload or {}
    state.ws_active = True
    state.ws_last_options = payload
    # host/port usados para "mockar" a conexão
    info = {
        "socket": state.ws_socket_desc,
        "host": state.ws_host,
        "port": state.ws_port,
        "options": payload,
    }
    print(f"[QZMock] websocket.connect -> {info}")
    return {"status": "connected", "info": info}


@app.post("/websocket/disconnect")
async def ws_disconnect():
    state.ws_active = False
    print("[QZMock] websocket.disconnect chamado")
    return {"status": "disconnected"}


@app.get("/websocket/isActive")
async def ws_is_active():
    return {"active": state.ws_active}


@app.get("/websocket/getConnectionInfo")
async def ws_get_connection_info():
    info = {
        "socket": state.ws_socket_desc,
        "host": state.ws_host,
        "port": state.ws_port,
    }
    return info


@app.get("/websocket/getNetworkInfo")
async def ws_get_network_info():
    # Deprecated no QZ real; aqui devolve algo simples
    return {
        "deprecated": True,
        "message": "Use qz.networking.device() (mock).",
        "host": state.ws_host,
        "port": state.ws_port,
    }


@app.post("/websocket/setClosedCallbacks")
async def ws_set_closed_callbacks(payload: Dict[str, Any]):
    state.ws_closed_callbacks = payload
    print(f"[QZMock] websocket.setClosedCallbacks = {payload}")
    return {"status": "ok"}


@app.post("/websocket/setErrorCallbacks")
async def ws_set_error_callbacks(payload: Dict[str, Any]):
    state.ws_error_callbacks = payload
    print(f"[QZMock] websocket.setErrorCallbacks = {payload}")
    return {"status": "ok"}


# -------------------------------------------------------------------
# qz.print (HTTP)
# -------------------------------------------------------------------

def extract_print_data_from_payload(payload: Any) -> str:
    """
    Tenta extrair conteúdo de impressão do payload
    no formato do qz.print. Se não conseguir, devolve o JSON bruto.
    """
    if isinstance(payload, dict) and payload.get("call") == "print":
        params = payload.get("params", {})
        data_block = params.get("data", [])
    elif isinstance(payload, dict) and "data" in payload:
        data_block = payload.get("data", [])
    else:
        # não reconheceu, imprime o JSON inteiro
        return json.dumps(payload, ensure_ascii=False, indent=2)

    lines = []
    lines.append("=== QZMock PRINT DATA ===")
    lines.append("Fonte: payload.data")
    lines.append("")

    def handle_item(item):
        if isinstance(item, str):
            lines.append(item)
        elif isinstance(item, dict):
            # tenta pegar campo 'data'
            d = item.get("data")
            if isinstance(d, str):
                lines.append(d)
            else:
                lines.append(json.dumps(item, ensure_ascii=False))
        else:
            lines.append(repr(item))

    # pode ser lista de listas
    if isinstance(data_block, list) and len(data_block) > 0 and isinstance(
        data_block[0], list
    ):
        for sublist in data_block:
            for item in sublist:
                handle_item(item)
            lines.append("---")
    else:
        for item in data_block:
            handle_item(item)

    lines.append("=== FIM PRINT DATA ===")
    return "\n".join(lines)


@app.post("/qz/print")
async def qz_print(request: Request):
    """
    Implementa qz.print via HTTP.
    Qualquer payload é aceito; tenta extrair 'data' no formato QZ,
    mas se não der, imprime o JSON inteiro.
    """
    body = await request.body()
    try:
        payload = json.loads(body.decode("utf-8"))
    except Exception:
        payload = {"raw_body": body.decode("utf-8", errors="replace")}

    print("[QZMock] qz.print chamado com payload:")
    print(json.dumps(payload, indent=2, ensure_ascii=False))

    text_to_print = extract_print_data_from_payload(payload)
    send_to_printer(text_to_print)

    return {"status": "printed"}


# -------------------------------------------------------------------
# Catch-all para outros namespaces (api/configs/file/hid/...)
# -------------------------------------------------------------------

@app.api_route("/{namespace}/{method}", methods=["GET", "POST", "PUT", "DELETE", "PATCH"])
async def generic_namespace(namespace: str, method: str, request: Request):
    """
    Handler genérico para qualquer outro namespace:
    configs, file, hid, networking, printers, security,
    serial, socket, usb, websocket (métodos não específicos), etc.
    Tudo que chegar aqui já foi impresso pelo middleware.
    """
    body = await request.body()
    try:
        payload = json.loads(body.decode("utf-8"))
    except Exception:
        payload = body.decode("utf-8", errors="replace")

    print(f"[QZMock] Generic handler: /{namespace}/{method}")
    return JSONResponse(
        {
            "namespace": namespace,
            "method": method,
            "info": "generic handler (mock)",
            "payload": payload,
        }
    )


@app.get("/")
async def root():
    return {"message": "QZ Tray Mock em execução"}


# -------------------------------------------------------------------
# main
# -------------------------------------------------------------------

if __name__ == "__main__":
    import uvicorn

    print(f"[QZMock] Servidor em http://{host}:{insecure_port}")
    uvicorn.run(app, host=host, port=insecure_port, reload=False)

