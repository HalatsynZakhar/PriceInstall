from __future__ import annotations

import asyncio
import base64
import logging
import secrets
import sys
import threading
from decimal import Decimal
from pathlib import Path
from typing import Any

from fastapi import Depends, FastAPI, HTTPException, Request, Response, status
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.security import HTTPBasic, HTTPBasicCredentials

from horoshop_prices import (
    ArticleMappings, CatalogIndex, Credentials, FieldChange, HoroshopClient, HoroshopPricesError, PricePlan, PriceRow, Settings, WholesaleChange,
    build_excel_template, build_failed_excel, build_mappings_excel, build_report_excel, import_results, load_article_mappings, load_settings, normalize, parse_article_mappings,
    parse_decimal, parse_excel_prices, parse_price_type, parse_threshold, plan_prices, save_article_mappings,
)


PROJECT_DIR = Path(__file__).resolve().parent
CONFIG_FILE = PROJECT_DIR / "config.json"
MAX_UPLOAD_BYTES = 20 * 1024 * 1024
MAPPINGS_FILE = PROJECT_DIR / "data" / "article_mappings.json"
settings: Settings | None = None
logger = logging.getLogger(__name__)
mapping_lock = threading.Lock()
security = HTTPBasic(auto_error=False)


def verify_auth(credentials: HTTPBasicCredentials | None = Depends(security)) -> None:
    runtime_settings = get_settings()
    if not runtime_settings.auth_password:
        return
    if credentials is None:
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Необхідна авторизація.",
            headers={"WWW-Authenticate": 'Basic realm="PriceInstall"'},
        )
    user_ok = secrets.compare_digest(credentials.username.encode("utf-8"), runtime_settings.auth_username.encode("utf-8"))
    pass_ok = secrets.compare_digest(credentials.password.encode("utf-8"), runtime_settings.auth_password.encode("utf-8"))
    if not (user_ok and pass_ok):
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Невірний логін або пароль.",
            headers={"WWW-Authenticate": 'Basic realm="PriceInstall"'},
        )


class PublicLogStream:
    def __init__(self, primary: Path, fallback: Path) -> None:
        self.primary, self.fallback, self.encoding = primary, fallback, "utf-8"

    def write(self, message: str) -> int:
        for path in (self.primary, self.fallback):
            try:
                path.parent.mkdir(parents=True, exist_ok=True)
                with path.open("a", encoding=self.encoding) as file:
                    file.write(message)
                break
            except OSError:
                continue
        return len(message)

    def flush(self) -> None: pass
    def isatty(self) -> bool: return False


def get_settings() -> Settings:
    global settings
    if settings is None:
        if not CONFIG_FILE.exists():
            raise RuntimeError(f"Configuration file was not found: {CONFIG_FILE}. Create config.json from config.example.json.")
        settings = load_settings(CONFIG_FILE)
    return settings


def configure_service_output(runtime_settings: Settings) -> None:
    selected = runtime_settings.public_log_file
    fallback = PROJECT_DIR / "logs" / "horoshop_prices.log"
    try:
        selected.parent.mkdir(parents=True, exist_ok=True)
        selected.touch(exist_ok=True)
    except OSError:
        selected = fallback
        selected.parent.mkdir(parents=True, exist_ok=True)
        selected.touch(exist_ok=True)
    stream = PublicLogStream(selected, fallback)
    sys.stdout = stream
    sys.stderr = stream
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s", stream=stream, force=True)
    logger.info("Price service output is writing to %s", selected)


def credentials_from(data: dict[str, Any]) -> Credentials:
    runtime_settings = get_settings()
    login = normalize(data.get("login")) or runtime_settings.default_login
    password = normalize(data.get("password")) or runtime_settings.default_password
    token = normalize(data.get("token")) or runtime_settings.default_token
    credentials = Credentials(login, password, token)
    if not credentials.token and (not credentials.login or not credentials.password):
        raise HoroshopPricesError("Вкажіть логін і пароль API або чинний токен.")
    return credentials


def catalog_for(credentials: Credentials) -> tuple[CatalogIndex, HoroshopClient, int]:
    runtime_settings = get_settings()
    client = HoroshopClient(runtime_settings, credentials)
    mono_level_id = client.resolve_mono_price_level_id()
    return CatalogIndex.from_raw(client.export_catalog(), mono_price_level_id=mono_level_id), client, mono_level_id


def serialise(plan: PricePlan, status: str | None = None, message: str = "") -> dict[str, Any]:
    row = plan.rows[0]
    changes: list[str] = []
    if row.current.value is not None:
        changes.append(f"Поточна ціна: {row.current.value}")
    elif "price" in plan.payload and row.current_percent_of_old is None and not row.move_old_to_current:
        changes.append(f"Поточна ціна: {plan.payload['price']} (синхронізовано з РРЦ)")
    if row.current_percent_of_old is not None:
        changes.append(f"Поточна ціна: {row.current_percent_of_old}% від РРЦ")
    if row.old.value is not None:
        changes.append(f"РРЦ: {row.old.value}")
    elif row.old.delete:
        changes.append("РРЦ: видалити")
    if row.move_current_to_old:
        changes.append("Поточну ціну перенести в РРЦ")
    if row.move_old_to_current:
        changes.append("РРЦ перенести в поточну ціну")
    if row.mono.value is not None:
        changes.append(f"МОНО: {row.mono.value}")
    elif row.mono.delete:
        changes.append("МОНО: видалити")
    if row.move_current_to_mono:
        changes.append("Поточну ціну перенести в МОНО")
    if row.move_old_to_mono:
        changes.append("РРЦ перенести в МОНО")
    for wholesale in row.wholesale:
        label = f"Опт {wholesale.tier}" + (f" від {wholesale.threshold} шт." if wholesale.threshold else "")
        changes.append(label + (": видалити" if wholesale.change.delete else f": {wholesale.change.value}"))
    return {
        "article": plan.display_article,
        "internal_article": plan.article,
        "row_number": row.row_number,
        "changes": changes,
        "status": status or ("ready" if plan.ready else "invalid"),
        "message": message or plan.error or "; ".join(plan.warnings),
    }


def with_failed_excel(result: dict[str, Any], failures: list[tuple[PricePlan, str, str]]) -> dict[str, Any]:
    if failures:
        result["failed_excel"] = base64.b64encode(build_failed_excel(failures)).decode("ascii")
        result["failed_excel_name"] = "horoshop_prices_failed.xlsx"
    return result


def with_report_excel(result: dict[str, Any], plans: list[PricePlan], filename: str = "horoshop_prices_report.xlsx", mono_level_id: int | None = None) -> dict[str, Any]:
    if plans:
        try:
            mono_id = mono_level_id if mono_level_id is not None else get_settings().mono_price_level_id
        except Exception:
            mono_id = 4
        result["report_excel"] = base64.b64encode(build_report_excel(plans, mono_level_id=mono_id)).decode("ascii")
        result["report_excel_name"] = filename
    return result


def preview_rows(rows: list[PriceRow], credentials: Credentials, normalize_articles: bool, mappings: ArticleMappings, skip_hidden: bool = True) -> dict[str, Any]:
    catalog, _, mono_level_id = catalog_for(credentials)
    plans = plan_prices(rows, catalog, get_settings(), normalize_articles, mappings, mono_price_level_id=mono_level_id, skip_hidden=skip_hidden)
    items = [serialise(plan) for plan in plans]
    failures = [(plan, "Помилка", item["message"]) for plan, item in zip(plans, items) if not plan.ready]
    ready_plans = [plan for plan in plans if plan.ready]
    result = {"items": items, "ready": len(ready_plans), "errors": len(failures)}
    result = with_failed_excel(result, failures)
    result = with_report_excel(result, ready_plans, "horoshop_prices_preview.xlsx", mono_level_id=mono_level_id)
    return result


def execute_rows(rows: list[PriceRow], credentials: Credentials, normalize_articles: bool = True, mappings: ArticleMappings | None = None, skip_hidden: bool = True) -> dict[str, Any]:
    catalog, client, mono_level_id = catalog_for(credentials)
    plans = plan_prices(rows, catalog, get_settings(), normalize_articles, mappings or ArticleMappings.empty(), mono_price_level_id=mono_level_id, skip_hidden=skip_hidden)
    payload = [plan.payload for plan in plans if plan.ready]
    api_results: dict[str, tuple[bool, str]] = {}
    for start in range(0, len(payload), get_settings().batch_size):
        api_results.update(import_results(client.import_products(payload[start:start + get_settings().batch_size])))
    items: list[dict[str, Any]] = []
    failures: list[tuple[PricePlan, str, str]] = []
    successful_plans: list[PricePlan] = []
    for plan in plans:
        if not plan.ready:
            item = serialise(plan, "invalid")
            items.append(item)
            failures.append((plan, "Помилка перевірки", item["message"]))
            continue
        success, message = api_results.get(plan.article, (False, "API не повернуло результат для товару."))
        joined = "; ".join(item for item in ("; ".join(plan.warnings), message) if item)
        item = serialise(plan, "synced" if success else "error", joined)
        items.append(item)
        if success:
            successful_plans.append(plan)
        else:
            failures.append((plan, "Помилка API", item["message"]))
    result = {"items": items, "imported": sum(item["status"] == "synced" for item in items), "errors": sum(item["status"] in {"error", "invalid"} for item in items)}
    result = with_failed_excel(result, failures)
    result = with_report_excel(result, successful_plans, "horoshop_prices_report.xlsx", mono_level_id=mono_level_id)
    return result


def parse_bool(value: Any, default: bool = False) -> bool:
    text = normalize(value).casefold()
    if not text:
        return default
    return text not in {"0", "false", "ні", "нет", "no", "off"}


def stored_mappings() -> ArticleMappings:
    with mapping_lock:
        return load_article_mappings(MAPPINGS_FILE)


def add_to_stored_mappings(uploaded_mappings: ArticleMappings) -> ArticleMappings:
    with mapping_lock:
        combined = load_article_mappings(MAPPINGS_FILE).merged_with(uploaded_mappings)
        save_article_mappings(MAPPINGS_FILE, combined)
        return combined


async def uploaded_mappings(form: Any) -> ArticleMappings | None:
    mapping_file = form.get("mapping_file")
    if mapping_file is None or not hasattr(mapping_file, "read") or not normalize(getattr(mapping_file, "filename", "")):
        return None
    if not str(getattr(mapping_file, "filename", "")).lower().endswith((".xlsx", ".xlsm")):
        raise HoroshopPricesError("Файл сопоставлень має бути .xlsx або .xlsm.")
    mapping_contents = await mapping_file.read()
    if not mapping_contents or len(mapping_contents) > MAX_UPLOAD_BYTES:
        raise HoroshopPricesError("Файл сопоставлень порожній або перевищує 20 МБ.")
    return await asyncio.to_thread(parse_article_mappings, mapping_contents)


async def uploaded_rows(request: Request) -> tuple[list[PriceRow], Credentials, bool, ArticleMappings, bool]:
    form = await request.form()
    uploaded = form.get("file")
    if uploaded is None or not hasattr(uploaded, "read"):
        raise HoroshopPricesError("Оберіть Excel-файл .xlsx або .xlsm.")
    if not str(getattr(uploaded, "filename", "")).lower().endswith((".xlsx", ".xlsm")):
        raise HoroshopPricesError("Підтримуються лише Excel-файли .xlsx та .xlsm.")
    contents = await uploaded.read()
    if not contents or len(contents) > MAX_UPLOAD_BYTES:
        raise HoroshopPricesError("Excel-файл порожній або перевищує 20 МБ.")
    mappings = stored_mappings()
    additional_mappings = await uploaded_mappings(form)
    if additional_mappings is not None:
        mappings = await asyncio.to_thread(add_to_stored_mappings, additional_mappings)
    return parse_excel_prices(contents), credentials_from(dict(form)), parse_bool(form.get("normalize_articles"), True), mappings, parse_bool(form.get("skip_hidden"), True)


app = FastAPI(title="Ціни Хорошоп", dependencies=[Depends(verify_auth)])


@app.exception_handler(Exception)
async def unexpected_error(_: Request, error: Exception) -> Response:
    if isinstance(error, HTTPException):
        return JSONResponse(status_code=error.status_code, content={"detail": error.detail}, headers=error.headers)
    logger.exception("Unhandled web request error", exc_info=error)
    return JSONResponse(status_code=500, content={"detail": "Внутрішня помилка сервера. Перевірте публічний лог."})


@app.get("/api/info")
def server_info() -> dict[str, Any]:
    runtime_settings = get_settings()
    has_defaults = bool(runtime_settings.default_token or (runtime_settings.default_login and runtime_settings.default_password))
    return {
        "has_default_credentials": has_defaults,
        "default_login": runtime_settings.default_login,
        "has_auth": bool(runtime_settings.auth_password),
    }


@app.get("/", response_class=HTMLResponse)
def index() -> HTMLResponse:
    return HTMLResponse((PROJECT_DIR / "web_ui.html").read_text(encoding="utf-8"), headers={"Cache-Control": "no-store"})


@app.get("/api/template")
def template() -> Response:
    return Response(build_excel_template(), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition": 'attachment; filename="horoshop_prices_template.xlsx"', "Cache-Control": "no-store"})


@app.get("/api/mappings/info")
def mappings_info() -> dict[str, int]:
    mappings = stored_mappings()
    return {"sources": len(mappings.entries), "rules": sum(len(targets) for targets in mappings.entries.values())}


@app.get("/api/mappings/export")
def export_mappings() -> Response:
    content = build_mappings_excel(stored_mappings())
    return Response(
        content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="horoshop_article_mappings.xlsx"', "Cache-Control": "no-store"},
    )


@app.post("/api/mappings/clear")
async def clear_mappings() -> dict[str, Any]:
    with mapping_lock:
        backup_name = ""
        if MAPPINGS_FILE.exists():
            import datetime
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_file = MAPPINGS_FILE.with_name(f"article_mappings_{timestamp}.json.bak")
            latest_bak = MAPPINGS_FILE.with_suffix(".json.bak")
            try:
                content = MAPPINGS_FILE.read_text(encoding="utf-8")
                backup_file.write_text(content, encoding="utf-8")
                latest_bak.write_text(content, encoding="utf-8")
                backup_name = backup_file.name
            except OSError as error:
                logger.warning("Could not backup mappings file: %s", error)
        save_article_mappings(MAPPINGS_FILE, ArticleMappings.empty())
        return {"status": "cleared", "backup": backup_name}


@app.post("/api/server/restart")
async def restart_service() -> dict[str, str]:
    def do_exit() -> None:
        import time, os
        time.sleep(0.5)
        os._exit(0)
    threading.Thread(target=do_exit, daemon=True).start()
    return {"status": "restarting"}


@app.post("/api/mappings")
async def upload_mappings(request: Request) -> dict[str, int]:
    try:
        mappings = await uploaded_mappings(await request.form())
        if mappings is None:
            raise HoroshopPricesError("Оберіть Excel-файл сопоставлень.")
        stored = await asyncio.to_thread(add_to_stored_mappings, mappings)
        return {"sources": len(stored.entries), "rules": sum(len(targets) for targets in stored.entries.values())}
    except (HoroshopPricesError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/preview")
async def preview(request: Request) -> dict[str, Any]:
    try:
        rows, credentials, normalize_articles, mappings, skip_hidden = await uploaded_rows(request)
        return await asyncio.to_thread(preview_rows, rows, credentials, normalize_articles, mappings, skip_hidden)
    except (HoroshopPricesError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/import")
async def import_prices(request: Request) -> dict[str, Any]:
    try:
        rows, credentials, normalize_articles, mappings, skip_hidden = await uploaded_rows(request)
        return await asyncio.to_thread(execute_rows, rows, credentials, normalize_articles, mappings, skip_hidden)
    except (HoroshopPricesError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/price")
async def one_price(request: Request) -> dict[str, Any]:
    try:
        data = await request.json()
        price_type = parse_price_type(data.get("price_type"))
        raw_value = normalize(data.get("value"))
        raw_percent = normalize(data.get("percent"))
        if raw_value and raw_percent:
            raise ValueError("Вкажіть суму в грн або відсоток від РРЦ, але не обидва значення.")
        delete = raw_value.casefold() in {"видалити", "delete"}
        if delete and price_type == "price":
            raise ValueError("Поточну ціну не можна видалити. Вкажіть нове значення.")
        if price_type in ("move_current_to_mono", "move_old_to_mono"):
            value = None
            percent = None
            delete = False
        else:
            value = parse_decimal(raw_value, whole=price_type.startswith("wholesale_")) if raw_value and not delete else None
            percent = parse_decimal(raw_percent, "Відсоток від РРЦ") if raw_percent else None
            if percent is not None and not Decimal("1") <= percent <= Decimal("100"):
                raise ValueError("Відсоток від РРЦ має бути від 1 до 100.")
            if value is None and percent is None and not delete:
                raise ValueError("Вкажіть суму в грн, відсоток від РРЦ або «Видалити».")
            if percent is not None and price_type != "price":
                raise ValueError("Відсоток від РРЦ доступний лише для поточної ціни.")
        threshold = parse_threshold(data.get("threshold"))
        current = FieldChange(value=value) if price_type == "price" else FieldChange()
        old = FieldChange(value=value, delete=delete) if price_type == "price_old" else FieldChange()
        mono = FieldChange(value=value, delete=delete) if price_type == "mono" else FieldChange()
        move_to_mono = price_type == "move_current_to_mono"
        move_old_to_mono = price_type == "move_old_to_mono"
        wholesale = () if not price_type.startswith("wholesale_") else (WholesaleChange(int(price_type.rsplit("_", 1)[1]), FieldChange(value=value, delete=delete), threshold),)
        row = PriceRow(
            normalize(data.get("article")), current, percent, old, False, False, wholesale, 1,
            mono=mono, move_current_to_mono=move_to_mono, move_old_to_mono=move_old_to_mono,
        )
        return await asyncio.to_thread(execute_rows, [row], credentials_from(data), parse_bool(data.get("normalize_articles"), True), stored_mappings(), parse_bool(data.get("skip_hidden"), True))
    except (HoroshopPricesError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


def run_server() -> None:
    import uvicorn
    runtime_settings = get_settings()
    configure_service_output(runtime_settings)
    uvicorn.run(app, host=runtime_settings.host, port=runtime_settings.port)


if __name__ == "__main__":
    run_server()
