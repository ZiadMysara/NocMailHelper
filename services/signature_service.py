import logging
import os
import re
import urllib.parse
import uuid
from config import Config

logger = logging.getLogger(__name__)


class SignatureService:
    @staticmethod
    def _resolve_signatures_folder() -> str:
        if os.path.isdir(Config.SIGNATURES_DIR):
            return Config.SIGNATURES_DIR
        appdata = os.environ.get("APPDATA", "")
        outlook_sig_dir = os.path.join(appdata, "Microsoft", "Signatures")
        if appdata and os.path.isdir(outlook_sig_dir):
            return outlook_sig_dir
        return ""

    @staticmethod
    def get_signature_with_images(reply_mail, signature_name: str) -> str:
        if not signature_name:
            return ""

        signatures_folder = SignatureService._resolve_signatures_folder()
        if not signatures_folder:
            logger.warning("No signatures folder found.")
            return ""

        target_name_clean = signature_name.lower().replace("(", "").replace(")", "").strip()
        exact_file = None

        for file in os.listdir(signatures_folder):
            if file.endswith((".htm", ".html")):
                stem = os.path.splitext(file)[0]
                file_name_clean = stem.lower().replace("(", "").replace(")", "").strip()
                if target_name_clean == file_name_clean:
                    exact_file = os.path.join(signatures_folder, file)
                    break

        if not exact_file:
            logger.warning(f"Signature template '{signature_name}' not found in {signatures_folder}.")
            return ""

        sig_folder = os.path.dirname(exact_file)

        html = ""
        for enc in ["utf-8", "cp1256", "windows-1252", "latin1"]:
            try:
                with open(exact_file, "r", encoding=enc) as f:
                    html = f.read()
                break
            except UnicodeDecodeError:
                continue

        if not html:
            return ""

        html = re.sub(r"(?i)<html.*?>", "", html)
        html = re.sub(r"(?i)</html>", "", html)
        html = re.sub(r"(?i)<head.*?>.*?</head>", "", html, flags=re.DOTALL)
        html = re.sub(r"(?i)<body.*?>", "", html)
        html = re.sub(r"(?i)</body>", "", html)

        img_pattern = re.compile(r'<img[^>]+src=["\']([^"\']+)["\']', re.IGNORECASE)
        for match in img_pattern.finditer(html):
            original_src = match.group(1)
            if original_src.lower().startswith("http"):
                continue
            decoded_src = urllib.parse.unquote(original_src)
            img_path = os.path.join(sig_folder, decoded_src)

            if os.path.exists(img_path) and reply_mail is not None:
                cid = str(uuid.uuid4())
                attachment = reply_mail.Attachments.Add(img_path, 1, 0)
                pa = attachment.PropertyAccessor
                pa.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001E", cid)
                html = html.replace(original_src, f"cid:{cid}")

        return html.strip()
