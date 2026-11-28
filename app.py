import base64
import html
import mimetypes
import shutil
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory

import streamlit as st


TEXT_EXTENSIONS = {
    ".cfg",
    ".conf",
    ".csv",
    ".css",
    ".env",
    ".html",
    ".ini",
    ".js",
    ".json",
    ".log",
    ".md",
    ".py",
    ".sh",
    ".sql",
    ".toml",
    ".ts",
    ".txt",
    ".xml",
    ".yaml",
    ".yml",
}
DOCUMENT_EXTENSIONS = {".docx", ".pdf", ".xls", ".xlsm", ".xlsx"}
OFFICE_EXTENSIONS = {".docx", ".xls", ".xlsm", ".xlsx"}
VIDEO_EXTENSIONS = {
    ".avi",
    ".m4v",
    ".mkv",
    ".mov",
    ".mp4",
    ".mpeg",
    ".mpg",
    ".webm",
    ".wmv",
}
TEXT_MIME_TYPES = {
    "application/json",
    "application/javascript",
    "application/xml",
    "application/x-yaml",
}


class OfficeConversionError(Exception):
    pass


def is_text_file(name: str, mime_type: str) -> bool:
    extension = Path(name).suffix.lower()
    return (
        extension in TEXT_EXTENSIONS
        or mime_type.startswith("text/")
        or mime_type in TEXT_MIME_TYPES
    )


def is_video_file(name: str, mime_type: str) -> bool:
    return Path(name).suffix.lower() in VIDEO_EXTENSIONS or mime_type.startswith(
        "video/"
    )


def convert_office_document_to_pdf(name: str, content: bytes) -> bytes:
    extension = Path(name).suffix.lower()
    if sys.platform == "win32":
        return convert_with_microsoft_office(extension, content)
    return convert_with_libreoffice(extension, content)


def convert_with_microsoft_office(extension: str, content: bytes) -> bytes:
    try:
        import pythoncom
        import pywintypes
        import win32com.client
    except ImportError as error:
        raise OfficeConversionError(
            "Install the Windows dependency with `py -m pip install -r requirements.txt`."
        ) from error

    with TemporaryDirectory() as directory:
        source_path = Path(directory) / f"uploaded{extension}"
        pdf_path = Path(directory) / "preview.pdf"
        source_path.write_bytes(content)

        pythoncom.CoInitialize()
        application = None
        document = None
        try:
            try:
                if extension == ".docx":
                    application = win32com.client.DispatchEx("Word.Application")
                    application.Visible = False
                    application.DisplayAlerts = 0
                    application.AutomationSecurity = 3
                    document = application.Documents.Open(
                        str(source_path.resolve()),
                        ReadOnly=True,
                        AddToRecentFiles=False,
                        ConfirmConversions=False,
                    )
                    document.ExportAsFixedFormat(str(pdf_path.resolve()), 17)
                elif extension in {".xls", ".xlsm", ".xlsx"}:
                    application = win32com.client.DispatchEx("Excel.Application")
                    application.Visible = False
                    application.DisplayAlerts = False
                    application.AutomationSecurity = 3
                    application.EnableEvents = False
                    document = application.Workbooks.Open(
                        str(source_path.resolve()),
                        UpdateLinks=0,
                        ReadOnly=True,
                        IgnoreReadOnlyRecommended=True,
                        AddToMru=False,
                    )
                    document.ExportAsFixedFormat(0, str(pdf_path.resolve()))
                else:
                    raise ValueError(
                        f"Unsupported office document extension: {extension}"
                    )
            except pywintypes.com_error as error:
                raise OfficeConversionError(
                    f"Microsoft Office could not render this {extension} file. "
                    "Check that the file is valid and that Office is installed. "
                    f"Office error: {error}"
                ) from error
        finally:
            try:
                if document is not None:
                    document.Close(False)
            finally:
                try:
                    if application is not None:
                        application.Quit()
                finally:
                    pythoncom.CoUninitialize()

        if not pdf_path.is_file():
            raise OfficeConversionError(
                f"Microsoft Office did not create a PDF preview for this {extension} file."
            )
        return pdf_path.read_bytes()


def convert_with_libreoffice(extension: str, content: bytes) -> bytes:
    converter = shutil.which("libreoffice") or shutil.which("soffice")
    if converter is None:
        raise OfficeConversionError(
            "LibreOffice is not installed. For Streamlit Community Cloud, add "
            "`libreoffice-writer` and `libreoffice-calc` to packages.txt, then "
            "reboot the app."
        )

    with TemporaryDirectory() as directory:
        source_path = Path(directory) / f"uploaded{extension}"
        pdf_path = Path(directory) / "uploaded.pdf"
        profile_path = Path(directory) / "libreoffice-profile"
        source_path.write_bytes(content)

        try:
            conversion_result = subprocess.run(
                [
                    converter,
                    "--headless",
                    f"-env:UserInstallation={profile_path.as_uri()}",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    directory,
                    str(source_path),
                ],
                check=True,
                capture_output=True,
                text=True,
                timeout=120,
            )
        except subprocess.TimeoutExpired as error:
            raise OfficeConversionError(
                f"LibreOffice timed out while rendering this {extension} file."
            ) from error
        except subprocess.CalledProcessError as error:
            details = (error.stderr or error.stdout or "").strip()
            message = f"LibreOffice could not render this {extension} file."
            if details:
                message = f"{message} {details}"
            raise OfficeConversionError(message) from error

        if not pdf_path.is_file():
            generated_pdfs = [
                path
                for path in Path(directory).iterdir()
                if path.is_file() and path.suffix.lower() == ".pdf"
            ]
            if len(generated_pdfs) == 1:
                pdf_path = generated_pdfs[0]

        if not pdf_path.is_file():
            details = (
                conversion_result.stderr or conversion_result.stdout or ""
            ).strip()
            message = (
                f"LibreOffice did not create a PDF preview for this {extension} file."
            )
            if details:
                message = f"{message} LibreOffice output: {details}"
            raise OfficeConversionError(
                message
            )
        return pdf_path.read_bytes()


def render_text_preview(content: str) -> None:
    safe_content = html.escape(content)
    preview = f"""<!doctype html>
<div id="file-preview">
  <style>
    #file-preview {{ color: #1f2937; font-family: sans-serif; }}
    #file-preview button {{ padding: 0.55rem 0.9rem; margin-bottom: 0.75rem; cursor: pointer; }}
    #file-preview pre {{ box-sizing: border-box; white-space: pre-wrap; overflow-wrap: anywhere;
                         border: 1px solid #d1d5db; border-radius: 0.5rem; padding: 1rem;
                         max-height: 32rem; overflow: auto; margin: 0;
                         font: 0.9rem/1.5 ui-monospace, monospace; }}
  </style>
  <button type="button" id="print-file">Print file</button>
  <pre id="file-content">{safe_content}</pre>
  <script>
    document.getElementById("print-file").addEventListener("click", () => {{
      const printWindow = window.open("", "_blank");
      if (!printWindow) {{
        window.alert("Allow pop-ups to print this file.");
        return;
      }}
      const printDocument = printWindow.document;
      const printableText = printDocument.createElement("pre");
      printableText.textContent = document.getElementById("file-content").textContent;
      printableText.style.whiteSpace = "pre-wrap";
      printableText.style.overflowWrap = "anywhere";
      printDocument.body.append(printableText);
      printWindow.focus();
      printWindow.print();
      printWindow.close();
    }});
  </script>
</div>"""
    st.html(preview, unsafe_allow_javascript=True)


def render_document_print_button(content: bytes) -> None:
    encoded_pdf = base64.b64encode(content).decode("ascii")
    button_html = f"""<button type="button" id="print-document">Print document</button>
<script>
  (() => {{
    const binary = atob("{encoded_pdf}");
    const bytes = new Uint8Array(binary.length);
    for (let index = 0; index < binary.length; index += 1) {{
      bytes[index] = binary.charCodeAt(index);
    }}
    const pdfUrl = URL.createObjectURL(new Blob([bytes], {{ type: "application/pdf" }}));
    document.getElementById("print-document").addEventListener("click", () => {{
      const printFrame = document.createElement("iframe");
      printFrame.title = "Document print preview";
      printFrame.setAttribute("aria-hidden", "true");
      printFrame.style.cssText =
        "position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0";
      const cleanup = () => {{
        URL.revokeObjectURL(pdfUrl);
        printFrame.remove();
      }};
      printFrame.addEventListener("load", () => {{
        const printWindow = printFrame.contentWindow;
        if (!printWindow) {{
          cleanup();
          return;
        }}
        printWindow.addEventListener("afterprint", cleanup, {{ once: true }});
        printWindow.focus();
        printWindow.print();
      }}, {{ once: true }});
      printFrame.src = pdfUrl;
      document.body.append(printFrame);
    }});
  }})();
</script>"""
    st.html(button_html, unsafe_allow_javascript=True)


def render_document_preview(content: bytes) -> None:
    from streamlit.components.v2.get_bidi_component_manager import (
        get_bidi_component_manager,
    )

    component_manager = get_bidi_component_manager()
    component_name = "streamlit-pdf.pdf_viewer"
    if component_manager.get_component_asset_root(component_name) is None:
        component_manager.discover_and_register_components(
            start_file_watching=False
        )
    if component_manager.get_component_asset_root(component_name) is None:
        raise RuntimeError(
            "The PDF viewer component is not registered. Reinstall dependencies "
            "with `py -m pip install -r requirements.txt` and restart Streamlit."
        )
    st.pdf(content, height=800)


st.set_page_config(page_title="Local File Viewer", page_icon="📄")
st.title("Local File Viewer")
st.write(
    "Upload a text file to read and print it, a document to preview its original layout, "
    "or a video to play and download it."
)

uploaded_file = st.file_uploader("Choose a file from your device")

if uploaded_file is None:
    st.info("Choose a file to get started.")
else:
    filename = uploaded_file.name
    mime_type = uploaded_file.type or mimetypes.guess_type(filename)[0] or ""
    st.subheader(filename)

    if is_video_file(filename, mime_type):
        video_bytes = uploaded_file.getvalue()
        video_mime_type = mime_type or "video/mp4"
        st.video(video_bytes, format=video_mime_type)
        st.download_button(
            "Download video",
            data=video_bytes,
            file_name=filename,
            mime=video_mime_type,
        )
    elif Path(filename).suffix.lower() in DOCUMENT_EXTENSIONS:
        document_bytes = uploaded_file.getvalue()
        if Path(filename).suffix.lower() in OFFICE_EXTENSIONS:
            with st.spinner("Rendering document preview..."):
                try:
                    document_bytes = convert_office_document_to_pdf(
                        filename, document_bytes
                    )
                except OfficeConversionError as error:
                    st.error(str(error))
                    st.stop()
        render_document_print_button(document_bytes)
        render_document_preview(document_bytes)
    elif is_text_file(filename, mime_type):
        try:
            text = uploaded_file.getvalue().decode("utf-8-sig")
        except UnicodeDecodeError:
            st.error("This text file is not encoded as UTF-8 and cannot be displayed.")
        else:
            render_text_preview(text)
    else:
        st.warning(
            "This file type is not supported. Upload a text file or a video file."
        )
