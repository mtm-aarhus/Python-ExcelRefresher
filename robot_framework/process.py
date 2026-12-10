"""This module contains the main process of the robot."""

from OpenOrchestrator.orchestrator_connection.connection import OrchestratorConnection
from OpenOrchestrator.database.queues import QueueElement
import os
import gc
import hashlib
import win32com.client
import pythoncom
from office365.runtime.client_request_exception import ClientRequestException
from office365.sharepoint.client_context import ClientContext
from office365.sharepoint.utilities.move_copy_util import MoveCopyUtil
import time
import json
import datetime
import locale
from pebble import concurrent
import subprocess
import smtplib
import shutil
import tempfile
from email.message import EmailMessage
from types import SimpleNamespace
from uuid import uuid4
from zipfile import BadZipFile, ZipFile
from zlib import error as ZlibError

SHAREPOINT_UPLOAD_CHUNK_SIZE = 10 * 1024 * 1024


def process(orchestrator_connection: OrchestratorConnection, queue_element: QueueElement | None = None) -> None:
    """Do the primary process of the robot."""
    orchestrator_connection.log_trace("Running process.")
    data = json.loads(queue_element.data)
     # Assign each field to a named variable
    sharepoint_site = data.get("SharePointSite")
    folder_path = data.get("FolderPath")
    custom_function = data.get("CustomFunction")
    certification = orchestrator_connection.get_credential("SharePointCert")
    api = orchestrator_connection.get_credential("SharePointAPI")
    
    tenant = api.username
    client_id = api.password
    thumbprint = certification.username
    cert_path = certification.password
    
    certification = orchestrator_connection.get_credential("SharePointCert")
    api = orchestrator_connection.get_credential("SharePointAPI")

    client = sharepoint_client(tenant, client_id, thumbprint, cert_path, sharepoint_site, orchestrator_connection)

    with tempfile.TemporaryDirectory(prefix="excel-refresh-", ignore_cleanup_errors=True) as work_dir:
        try:
            local_file_path = download_file_from_sharepoint(client, folder_path, work_dir, orchestrator_connection)
            try:
                refresh_excel_file(local_file_path).result()
            except Exception as e:
                orchestrator_connection.log_error(f"An error occurred during refresh_excel_file execution: {e}")
                raise RuntimeError(f"Error in refresh_excel_file: {e}") from e
            _validate_workbook(local_file_path, "Excel refresh output")
            orchestrator_connection.log_info(f"[Ok] Excel file at {local_file_path} has been refreshed and saved.")

            upload_file_to_sharepoint(client, folder_path, local_file_path, custom_function, orchestrator_connection)
        except Exception as e:
            gc.collect()
            subprocess.call("taskkill /im excel.exe /f >nul 2>&1", shell=True)
            time.sleep(2)
            orchestrator_connection.log_error(str(e))
            raise

def sharepoint_client(tenant: str, client_id: str, thumbprint: str, cert_path: str, sharepoint_site_url: str, orchestrator_connection: OrchestratorConnection) -> ClientContext:
    """
    Creates and returns a SharePoint client context.
    """
    # Authenticate to SharePoint
    cert_credentials = {
        "tenant": tenant,
        "client_id": client_id,
        "thumbprint": thumbprint,
        "cert_path": cert_path
    }
    ctx = ClientContext(sharepoint_site_url).with_client_certificate(**cert_credentials)

    # Load and verify connection
    web = ctx.web
    ctx.load(web)
    ctx.execute_query()

    orchestrator_connection.log_info(f"Authenticated successfully. Site Title: {web.properties['Title']}")
    return ctx

def download_file_from_sharepoint(
    client: ClientContext, sharepoint_file_url: str, work_dir: str, orchestrator_connection: OrchestratorConnection
) -> str:
    """Download a workbook and validate it before passing it to Excel."""
    file_name = sharepoint_file_url.rsplit("/", 1)[-1]
    download_path = os.path.join(work_dir, file_name)
    remote_file = client.web.get_file_by_server_relative_path(sharepoint_file_url)
    client.load(remote_file, ["Length", "ServerRelativePath"]).execute_query()
    expected_size = remote_file.length
    if expected_size == 0:
        raise ValueError(f"SharePoint reports 0 bytes for '{sharepoint_file_url}'. Check its version history.")
    with open(download_path, "wb") as local_file:
        remote_file.download_session(local_file).execute_query()
    _check_size(os.path.getsize(download_path), expected_size, f"SharePoint download '{sharepoint_file_url}'")
    _validate_workbook(download_path, "SharePoint download")
    orchestrator_connection.log_info(f"[Ok] Downloaded and validated {expected_size} bytes into {download_path}")
    return download_path


def _check_size(actual_size: int, expected_size: int, description: str) -> None:
    if actual_size != expected_size:
        raise ValueError(f"{description} has {actual_size} bytes, expected {expected_size}.")


def _validate_workbook(file_path: str, source: str) -> None:
    file_name = os.path.basename(file_path)
    if os.path.getsize(file_path) == 0:
        raise ValueError(f"{source} '{file_name}' is empty.")

    extension = os.path.splitext(file_name)[1].lower()
    if extension not in {".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm", ".xlam"}:
        return
    workbook_part = "xl/workbook.bin" if extension == ".xlsb" else "xl/workbook.xml"
    try:
        with ZipFile(file_path) as workbook:
            if not {"[Content_Types].xml", workbook_part}.issubset(workbook.namelist()):
                raise BadZipFile("Missing Excel workbook parts.")
            damaged_part = workbook.testzip()
            if damaged_part is not None:
                raise BadZipFile(f"Damaged workbook part: {damaged_part}")
    except (BadZipFile, ZlibError, EOFError) as error:
        raise ValueError(f"{source} '{file_name}' is corrupt or has an invalid Excel format: {error}") from error

def _wait_for_connections(workbook, timeout=120, poll_interval=0.5):
    """
    Pumper COM-beskeder og venter til ingen forbindelser rapporterer Refreshing=True.
    CalculateUntilAsyncQueriesDone() alene er upålideligt for Power Query-forbindelser
    i headless automation, fordi der ikke kører nogen beskedløkke (message pump) til
    at levere Excels asynkrone fuldførelses-signaler - i modsætning til når man selv
    trykker "Opdater alle" i Excels UI, hvor UI-tråden løbende pumper beskeder.
    """
    connections = workbook.Connections
    deadline = time.time() + timeout
    while time.time() < deadline:
        pythoncom.PumpWaitingMessages()
        still_refreshing = False
        for i in range(1, connections.Count + 1):
            connection = connections.Item(i)
            try:
                if connection.OLEDBConnection.Refreshing:
                    still_refreshing = True
            except Exception:
                pass
            try:
                if connection.ODBCConnection.Refreshing:
                    still_refreshing = True
            except Exception:
                pass
        if not still_refreshing:
            return
        time.sleep(poll_interval)


@concurrent.process(timeout=3600)  # Timeout after 60 minutes (3600 seconds)
def refresh_excel_file(file_path: str):
    """
    Refreshes an Excel file at the specified file path.
    """

    # Open an Instance of Application
    xlapp = win32com.client.DispatchEx("Excel.Application")

    # Optional, e.g., if you want to debug
    xlapp.Visible = False

    # Open File
    Workbook = xlapp.Workbooks.Open(file_path)

    # Refresh all  
    Workbook.RefreshAll()

    # Wait until Refresh is complete
    xlapp.CalculateUntilAsyncQueriesDone()

    # Save File  
    Workbook.Save()
    Workbook.Close(SaveChanges=True)

    # Quit Instance of Application
    xlapp.Quit()

    # Delete Instance of Application
    del Workbook
    del xlapp

def upload_file_to_sharepoint(client: ClientContext, sharepoint_file_url: str, local_file_path: str, custom_function, orchestrator_connection: OrchestratorConnection):
    """
    Uploads the specified local file back to SharePoint at the given URL.
    Uses the folder path directly to upload files.
    """
    folder_path, file_name = sharepoint_file_url.rsplit("/", 1)
    target_folder = client.web.get_folder_by_server_relative_path(folder_path)

    # Upload the file to the correct folder in SharePoint
    uploaded_path = _upload_file_to_sharepoint_folder(
        target_folder,
        local_file_path,
        file_name,
        orchestrator_connection,
    )

    orchestrator_connection.log_info(f"[Ok] Uploaded and verified '{uploaded_path}' on SharePoint")

    if custom_function == "MonthlyFolder":
        orchestrator_connection.log_info(f"Custom function: {custom_function}")

        library = client.web.lists.get_by_title("Dokumenter")
        client.load(library).execute_query()

        parent_folder = library.root_folder.folders.get_by_url("Historik")
        client.load(parent_folder).execute_query()
    
        locale.setlocale(locale.LC_TIME, "da_DK")
        current_month = datetime.datetime.now().strftime("%B").capitalize()
        current_year = str(datetime.datetime.now().year)
        year_folder = parent_folder.folders.add(current_year).execute_query()
        month_folder = year_folder.folders.add(current_month).execute_query()

        archive_file_name = f'DKPlan_{current_month}_{current_year}.xlsx'
        uploaded_path = _upload_file_to_sharepoint_folder(
            month_folder,
            local_file_path,
            archive_file_name,
            orchestrator_connection,
        )
        orchestrator_connection.log_info(f"[Ok] Uploaded and verified '{uploaded_path}' on SharePoint")
        
    if custom_function == "VeryRefreshed":
        orchestrator_connection.log_info(f"Custom function: {custom_function}")
        send_faktura_mail(local_file_path, file_name, orchestrator_connection)


def _upload_file_to_sharepoint_folder(
    target_folder,
    local_file_path: str,
    file_name: str,
    orchestrator_connection: OrchestratorConnection,
) -> str:
    client = target_folder.context
    if not target_folder.is_property_available("ServerRelativePath"):
        client.load(target_folder, ["ServerRelativePath"]).execute_query()
    folder_path = str(target_folder.server_relative_path).rstrip("/")
    target_path = f"{folder_path}/{file_name}"
    file_size = os.path.getsize(local_file_path)
    if file_size == 0:
        raise ValueError(f"Cannot upload empty workbook '{file_name}'.")
    with open(local_file_path, "rb") as file_content:
        expected_digest = hashlib.file_digest(file_content, "sha256").digest()
        file_content.seek(0)
        if file_size <= SHAREPOINT_UPLOAD_CHUNK_SIZE:
            target_folder.files.add(file_name, file_content.read(), overwrite=True).execute_query()
        else:
            target_file = client.web.get_file_by_server_relative_path(target_path)
            try:
                client.load(target_file, ["Exists"]).execute_query()
            except ClientRequestException as error:
                if error.response.status_code != 404:
                    raise
            if target_file.exists:
                _upload_chunks(target_file, file_content, file_size, target_path, orchestrator_connection)
            else:
                _upload_new_chunked_file(
                    target_folder, folder_path, target_path, file_content, file_size, orchestrator_connection
                )

    published_file = client.web.get_file_by_server_relative_path(target_path)
    client.load(published_file, ["Length", "ServerRelativePath"]).execute_query()
    _check_size(published_file.length, file_size, f"Published SharePoint file '{target_path}'")
    remote_digest = hashlib.sha256()
    published_file.download_session(SimpleNamespace(write=remote_digest.update)).execute_query()
    if remote_digest.digest() != expected_digest:
        raise ValueError(f"Published SharePoint file '{target_path}' differs from the refreshed workbook (SHA-256 mismatch).")
    return target_path


def _upload_chunks(target_file, file_content, file_size, target_path, orchestrator_connection):
    """Write chunks to an existing SharePoint file and commit only with FinishUpload."""
    upload_id = str(uuid4())
    try:
        first_chunk = file_content.read(SHAREPOINT_UPLOAD_CHUNK_SIZE)
        confirmed_offset = target_file.start_upload(upload_id, first_chunk).execute_query().value
        while True:
            sent_bytes = file_content.tell()
            _check_size(int(confirmed_offset), sent_bytes, f"SharePoint upload offset for '{target_path}'")
            orchestrator_connection.log_info(f"Uploaded {sent_bytes} of {file_size} bytes for '{target_path}'")

            chunk = file_content.read(SHAREPOINT_UPLOAD_CHUNK_SIZE)
            next_offset = file_content.tell()
            if not chunk or next_offset > file_size:
                raise ValueError(f"Local workbook size changed during upload of '{target_path}'.")
            if next_offset == file_size:
                target_file.finish_upload(upload_id, sent_bytes, chunk).execute_query()
                return
            confirmed_offset = target_file.continue_upload(upload_id, sent_bytes, chunk).execute_query().value
    except Exception:
        # A reset during FinishUpload can leave the result unknown. Cancel only this session.
        try:
            target_file.cancel_upload(upload_id).execute_query()
        except Exception as error:
            orchestrator_connection.log_info(f"Could not cancel SharePoint upload {upload_id} for '{target_path}': {error}")
        raise


def _upload_new_chunked_file(
    target_folder, folder_path, target_path, file_content, file_size, orchestrator_connection
):
    """Stage a new large archive so its final name never points to an empty placeholder."""
    client = target_folder.context
    stage_name = f"excel-refresh-{uuid4().hex}{os.path.splitext(target_path)[1]}"
    stage_path = f"{folder_path}/{stage_name}"
    stage_file = client.web.get_file_by_server_relative_path(stage_path)
    try:
        target_folder.files.add(stage_name, b"", overwrite=False).execute_query()
        _upload_chunks(stage_file, file_content, file_size, stage_path, orchestrator_connection)
        client.load(stage_file, ["Length"]).execute_query()
        _check_size(stage_file.length, file_size, f"Staged SharePoint file '{stage_path}'")
        MoveCopyUtil.copy_file_by_path(client, stage_path, target_path, overwrite=False).execute_query()
    finally:
        try:
            stage_file.delete_object()
            client.execute_query()
        except ClientRequestException as error:
            if error.response.status_code != 404:
                orchestrator_connection.log_info(f"Could not remove temporary SharePoint file '{stage_path}': {error}")
        except Exception as error:
            orchestrator_connection.log_info(f"Could not remove temporary SharePoint file '{stage_path}': {error}")

def send_faktura_mail(local_file_path: str, file_name: str, orchestrator_connection: OrchestratorConnection):
    """Sender det opdaterede regneark som vedhæftning til faktura-modtagerne."""
    smtp_server = "smtp.adm.aarhuskommune.dk"
    smtp_port = 25
    sender = "robotinfo@aarhus.dk"

    recipients = orchestrator_connection.get_constant("EmailExcelRefreshLukkedeBrugere").value
    # recipients = orchestrator_connection.get_constant('balas').value

    subject = "Genstart af fakturaer ved lukkede brugere"
    html_body = """
    <html>
      <body>
        <p>Hej Rikke og Lenette,</p>
        <p>Hermed et regneark med fakturaer ved lukkede brugere. De kan ses i det vedhæftede regneark. Bemærk at jeg ikke har genstartet dem, så det tænker jeg, I skal gøre.</p>
        <p>Mvh,<br>Torben</p>
      </body>
    </html>
    """

    # Kopiér til temp så en tilbageværende Excel-lås ikke blokerer vedhæftningen
    base = os.path.basename(local_file_path)
    tmp_path = os.path.join(tempfile.gettempdir(), f"mail_{int(time.time() * 1000)}_{base}")
    delay = 0.3
    for attempt in range(1, 6):
        try:
            shutil.copyfile(local_file_path, tmp_path)
            break
        except PermissionError:
            if attempt == 5:
                raise
            time.sleep(delay)
            delay *= 1.7

    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = recipients
    # msg["To"] = orchestrator_connection.get_constant('SapFakturaHenterHRMail').value.rsplit(',')[1]
    msg["Cc"] = orchestrator_connection.get_constant('SapFakturaHenterHRMail').value.rsplit(',')[1]
    # msg["Cc"] = orchestrator_connection.get_constant('balas').value
    msg["Subject"] = subject
    msg.set_content("Aktiver HTML for at se denne besked.")
    msg.add_alternative(html_body, subtype="html")

    try:
        with open(tmp_path, "rb") as f:
            msg.add_attachment(
                f.read(),
                maintype="application",
                subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                filename=file_name,
            )
        with smtplib.SMTP(smtp_server, smtp_port, timeout=30) as smtp:
            smtp.send_message(msg)
        orchestrator_connection.log_info(f"[Ok] Faktura-mail sendt til {recipients}")
    finally:
        try:
            os.remove(tmp_path)
        except OSError:
            pass
