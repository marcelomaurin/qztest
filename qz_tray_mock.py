import base64
import configparser
import sys
from pathlib import Path

from fastapi import FastAPI, HTTPException
from pydantic import BaseModel
from typing import Optional, Any, Tuple

# --------- Dependências Windows ---------
# pip install pywin32 fastapi uvicorn
try:
    import win32print
except ImportError:
    print("ERRO: pywin32 não instalado. Rode: pip install pywin32")
    sys.exit(1)

# -------------------------
# Leitura do setup.cfg
# -------------------------

CONFIG_FILE = Path(__file__).with_name("setup.cfg")
config = configparser.ConfigParser()

if not CONFIG_FILE.exists():
    print(f"ERRO: Arquivo de configuração '{CONFIG_FILE}' não encontrado.")
    sys.exit(1)

config.read(CONFIG_FILE, encoding="utf-8")

PRINTER_NAME_CFG = config.get("printer", "name", fallback="DEFAULT").strip()
SERVER_HOST = config.get("server", "host", fallback="0.0.0.0")
SERVER_PORT_INSECURE = config.getint("server", "port_insecure", fallback=8182)
SERVER_PORT_SECURE = config.getint("server", "port_secure", fallback=8181)
DEBUG_ENABLED = config.getboolean("debug", "enabled", fallback=False)


# -------------------------
# Utilitários de versão (como qz.api)
# -------------------------

class QZApiState:
    def __init__(self) -> None:
        self.current_version: str = "2.1.0-4"
        self.debug: bool = DEBUG_ENABLED

    @staticmethod
    def _parse_version(v: str) -> Tuple[int, int, int, int]:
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

        major, minor, patch = nums[:3]
        return major, minor, patch, build

    @staticmethod
    def _build_tuple(
        major: str | int,
        minor: Optional[str | int] = None,
        patch: Optional[str | int] = None,
        build: Optional[str | int] = None,
    ) -> Tuple[int, int, int, int]:
        def _c(v: str | int | None) -> int:
            if v is None:
                return 0
            try:
                return int(v)
            except ValueError:
                return 0

        return _c(major), _c(minor), _c(patch), _c(build)

    def get_version(self) -> str:
        return self.current_version

    def is_version(
        self,
        major: str | int,
        minor: Optional[str | int] = None,
        patch: Optional[str | int] = None,
        build: Optional[str | int] = None,
    ) -> bool:
        target = self._build_tuple(major, minor, patch, build)
        current = self._parse_version(self.current_version)
        return current == target

    def is_version_greater(
        self,
        major: str | int,
        minor: Optional[str | int] = None,
        patch: Optional[str | int] = None,
        build: Optional[str | int] = None,
    ) -> bool:
        target = self._build_tuple(major, minor, patch, build)
        current = self._parse_version(self.current_version)
        return current > target

    def is_version_less(
        self,
        major: str | int,
        minor: Optional[str | int] = None,
        patch: Optional[str | int] = None,
        build: Optional[str | int] = None,
    ) -> bool:
        target = self._build_tuple(major, minor, patch, build)
        current = self._parse_version(self.current_version)
        return current < target

    def show_debug(self, show: bool) -> bool:
        self.debug = bool(show)
        return self.debug


qz_state = QZApiState()


# -------------------------
# Impressão no Windows
# -------------------------

def get_configured_printer_name() -> str:
    """Retorna o nome da impressora a usar (cfg ou padrão do Windows)."""
    if PRINTER_NAME_CFG and PRINTER_NAME_CFG.upper() != "DEFAULT":
        return PRINTER_NAME_CFG

    # Usa a impressora padrão do Windows
    try:
        default_printer = win32print.GetDefaultPrinter()
        return default_printer
    except Exception as e:
        raise RuntimeError(f"Erro ao obter impressora padrão do Windows: {e}")


def raw_print(printer_name: str, raw_bytes: bytes) -> None:
    """Envia dados RAW direto para a impressora Windows."""
    if qz_state.debug:
        print(f"[DEBUG] Imprimindo em '{printer_name}', {len(raw_bytes)} bytes")

    hPrinter = win32print.OpenPrinter(printer_name)
    try:
        job_name = "QZ Mock Print"
        # Level 1: (DocName, OutputFile, DataType)
        hJob = win32print.StartDocPrinter(hPrinter, 1, (job_name, None, "RAW"))
        win32print.StartPagePrinter(hPrinter)
        win32print.WritePrinter(hPrinter, raw_bytes)
        win32print.EndPagePrinter(hPrinter)
        win32print.EndDocPrinter(hPrinter)
    finally:
        win32print.ClosePrinter(hPrinter)


# -------------------------
# Modelos de entrada/saída (Pydantic)
# -------------------------

class VersionSpec(BaseModel):
    major: int | str
    minor: Optional[int | str] = None
    patch: Optional[int | str] = None
    build: Optional[int | str] = None


class DebugRequest(BaseModel):
    show: bool


# Estrutura simplificada do payload de impressão no estilo QZ:
# {
#   "call":"print",
#   "params":{
#      "printer":{"name":"ZEBRA"},
#      "data":[{"type":"raw","format":"command","flavor":"base64","data":"..."}]
#   }
# }

class QZPrinterSpec(BaseModel):
    name: Optional[str] = None


class QZDataItem(BaseModel):
    type: str
    format: Optional[str] = None
    flavor: Optional[str] = None
    data: str


class QZPrintParams(BaseModel):
    printer: Optional[QZPrinterSpec] = None
    data: list[QZDataItem]


class QZPrintPayload(BaseModel):
    call: str
    params: QZPrintParams


# -------------------------
# FastAPI app
# -------------------------

app = FastAPI(
    title="QZ Tray Mock API (com impressão real)",
    version="1.0.0",
    description="Simula parte da API do QZ Tray e imprime via driver do Windows",
)


@app.get("/api/getVersion")
async def api_get_version():
    return {"version": qz_state.get_version()}


@app.post("/api/isVersion")
async def api_is_version(spec: VersionSpec):
    result = qz_state.is_version(
        spec.major, spec.minor, spec.patch, spec.build
    )
    return {"result": result}


@app.post("/api/isVersionGreater")
async def api_is_version_greater(spec: VersionSpec):
    result = qz_state.is_version_greater(
        spec.major, spec.minor, spec.patch, spec.build
    )
    return {"result": result}


@app.post("/api/isVersionLess")
async def api_is_version_less(spec: VersionSpec):
    result = qz_state.is_version_less(
        spec.major, spec.minor, spec.patch, spec.build
    )
    return {"result": result}


@app.post("/api/showDebug")
async def api_show_debug(req: DebugRequest):
    debug_value = qz_state.show_debug(req.show)
    return {"debug": debug_value}


@app.post("/api/print")
async def api_print(payload: QZPrintPayload):
    """
    Recebe um payload no formato QZ e imprime via impressora do Windows.
    - Usa printer.name se vier.
    - Se não vier, usa o que está em setup.cfg, ou a default do Windows.
    """
    if payload.call.lower() != "print":
        raise HTTPException(status_code=400, detail="call deve ser 'print'")

    # Determina a impressora
    printer_name = None
    if payload.params.printer and payload.params.printer.name:
        printer_name = payload.params.printer.name.strip()

    if not printer_name:
        printer_name = get_configured_printer_name()

    try:
        for item in payload.params.data:
            if item.type.lower() == "raw" and (item.flavor or "").lower() == "base64":
                raw_bytes = base64.b64decode(item.data)
                raw_print(printer_name, raw_bytes)
            else:
                # Se quiser ignorar outros tipos, apenas continue
                if qz_state.debug:
                    print(f"[DEBUG] Tipo de dado não suportado: {item}")
        return {"status": "ok", "printer": printer_name}
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Erro na impressão: {e}")


# Endpoint auxiliar para ver qual impressora será usada
@app.get("/api/printer")
async def api_printer():
    try:
        name = get_configured_printer_name()
        return {"printer": name}
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


if __name__ == "__main__":
    import uvicorn

    print(f"Serviço iniciando em http://{SERVER_HOST}:{SERVER_PORT_INSECURE}")
    print(f"Porta insecure (WS style): {SERVER_PORT_INSECURE}")
    print(f"Porta secure (WSS style, reservada): {SERVER_PORT_SECURE} (não usada aqui)")
    uvicorn.run("qz_tray_mock:app", host=SERVER_HOST, port=SERVER_PORT_INSECURE, reload=True)
