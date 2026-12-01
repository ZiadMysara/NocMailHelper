from abc import ABC, abstractmethod
from datetime import datetime, timezone
import json
import logging
import os
import re
from typing import Any, Dict, List, Optional
from config import Config
from models import EmailContext, Rule

logger = logging.getLogger(__name__)


def extract_latest_message_body(full_body: str) -> str:
    """Strip quoted reply chains (English and Arabic headers) to isolate the latest message."""
    if not full_body:
        return ""

    body_parts = re.split(r"_{10,}", full_body)
    full_body = body_parts[0]

    if "-----Original Message-----" in full_body:
        full_body = full_body.split("-----Original Message-----")[0]

    lines = full_body.split("\n")
    for i, line in enumerate(lines):
        line_lower = line.strip().lower()

        is_sent_line = any(
            kw in line_lower
            for kw in ["sent:", "الإرسال:", "أرسل في:", "أُرسل في:", "date:", "التاريخ:", "sent on:"]
        )

        if is_sent_line and i > 0:
            found_from = False
            cut_index = i
            for j in range(max(0, i - 3), i):
                if any(
                    kw in lines[j].strip().lower()
                    for kw in ["from:", "من:", "المرسل:", "مرسل:"]
                ):
                    found_from = True
                    cut_index = j
                    break

            if found_from:
                while cut_index > 0 and not lines[cut_index - 1].strip():
                    cut_index -= 1

                if cut_index > 0:
                    return "\n".join(lines[:cut_index]).strip()

    return full_body.strip()


class BaseEmailProvider(ABC):
    @abstractmethod
    def find_latest_email(self, request_id: str) -> Optional[EmailContext]:
        """Locate the latest email in the conversation matching `request_id`."""

    @abstractmethod
    def prepare_signature_target(self, context: EmailContext, is_forward: bool) -> Any:
        """Prepare an optional provider-specific draft/mail object for inline signature attachment."""

    @abstractmethod
    def dispatch_email(
        self,
        context: EmailContext,
        to_addrs: List[str],
        cc_addrs: List[str],
        bcc_addrs: List[str],
        body_html: str,
        is_forward: bool,
        rule: Rule,
        mode: str,
    ) -> None:
        """Send or save the composed email according to `mode` ('draft' or 'production')."""


class MockEmailProvider(BaseEmailProvider):
    """Local JSON-backed email provider for self-contained demos and testing."""

    def __init__(self, inbox_file: Optional[str] = None, output_dir: Optional[str] = None):
        self.inbox_file = inbox_file or Config.MOCK_INBOX_FILE
        self.output_dir = output_dir or Config.OUTPUT_DIR
        self._pending_mail: Optional[Dict[str, Any]] = None
        self.dispatched_emails: List[Dict[str, Any]] = []

    def _load_messages(self) -> List[Dict[str, Any]]:
        if not os.path.exists(self.inbox_file):
            logger.warning(f"Mock inbox file not found: {self.inbox_file}")
            return []
        with open(self.inbox_file, "r", encoding="utf-8") as f:
            data = json.load(f)
        return sorted(data, key=lambda m: m.get("received_time", ""), reverse=True)

    def find_latest_email(self, request_id: str) -> Optional[EmailContext]:
        messages = self._load_messages()
        target_mail = None
        for msg in messages:
            subj = str(msg.get("subject", "") or "")
            body = str(msg.get("body", "") or "")
            if request_id in subj or request_id in body:
                target_mail = msg
                break

        if not target_mail:
            return None

        conversation_id = target_mail.get("conversation_id")
        latest_mail = target_mail
        if conversation_id:
            for msg in messages:
                if msg.get("conversation_id") == conversation_id:
                    latest_mail = msg
                    break

        plain_body = str(latest_mail.get("body", "") or "")
        if not plain_body.strip():
            html_body = str(latest_mail.get("html_body", "") or "")
            plain_body = re.sub(r"<[^<]+?>", "", html_body)

        latest_body = extract_latest_message_body(plain_body)
        original_sender = str(latest_mail.get("original_sender") or latest_mail.get("from", "")).lower()
        representing_sender = str(latest_mail.get("representing_sender", "")).lower()
        from_addr = representing_sender if representing_sender else original_sender

        return EmailContext(
            mail_item=latest_mail,
            body=latest_body.lower(),
            from_addr=from_addr,
            to_addrs=[addr.lower() for addr in latest_mail.get("to", [])],
            cc_addrs=[addr.lower() for addr in latest_mail.get("cc", [])],
            subject=str(latest_mail.get("subject", "") or ""),
            original_sender=original_sender,
            representing_sender=representing_sender,
        )

    def prepare_signature_target(self, context: EmailContext, is_forward: bool) -> Any:
        self._pending_mail = None
        return None

    def dispatch_email(
        self,
        context: EmailContext,
        to_addrs: List[str],
        cc_addrs: List[str],
        bcc_addrs: List[str],
        body_html: str,
        is_forward: bool,
        rule: Rule,
        mode: str,
    ) -> None:
        os.makedirs(self.output_dir, exist_ok=True)
        action = "forward" if is_forward else "reply"
        prefix = "FW: " if is_forward and not context.subject.startswith("FW:") else (
            "RE: " if not is_forward and not context.subject.startswith("RE:") else ""
        )
        record = {
            "timestamp": datetime.now(timezone.utc).isoformat(),
            "mode": mode,
            "action": action,
            "rule_id": rule.id,
            "rule_name": rule.name,
            "from": Config.SENDER_EMAIL,
            "to": to_addrs,
            "cc": cc_addrs,
            "bcc": bcc_addrs,
            "subject": f"{prefix}{context.subject}",
            "body_html": body_html,
        }
        self.dispatched_emails.append(record)

        out_json = os.path.join(self.output_dir, "dispatched_emails.json")
        existing = []
        if os.path.exists(out_json):
            try:
                with open(out_json, "r", encoding="utf-8") as f:
                    existing = json.load(f)
            except (json.JSONDecodeError, OSError):
                existing = []
        existing.append(record)
        with open(out_json, "w", encoding="utf-8") as f:
            json.dump(existing, f, indent=2)

        if mode == "production":
            logger.info(f"[MOCK] Email SENT for Rule {rule.id} -> To={to_addrs}, CC={cc_addrs}")
        else:
            logger.info(f"[MOCK] Email SAVED TO DRAFTS for Rule {rule.id} -> To={to_addrs}, CC={cc_addrs}")


class OutlookEmailProvider(BaseEmailProvider):
    """Windows Outlook COM/MAPI email provider."""

    def __init__(self):
        from services.outlook_service import OutlookService
        self.service = OutlookService()
        self._prepared_mail = None

    def find_latest_email(self, request_id: str) -> Optional[EmailContext]:
        return self.service.find_latest_email(request_id)

    def prepare_signature_target(self, context: EmailContext, is_forward: bool) -> Any:
        mail = context.mail_item.Forward() if is_forward else context.mail_item.Reply()
        while mail.Recipients.Count > 0:
            mail.Recipients.Remove(1)
        self._prepared_mail = mail
        return mail

    def dispatch_email(
        self,
        context: EmailContext,
        to_addrs: List[str],
        cc_addrs: List[str],
        bcc_addrs: List[str],
        body_html: str,
        is_forward: bool,
        rule: Rule,
        mode: str,
    ) -> None:
        mail = self._prepared_mail or (
            context.mail_item.Forward() if is_forward else context.mail_item.Reply()
        )
        self._prepared_mail = None

        while mail.Recipients.Count > 0:
            mail.Recipients.Remove(1)

        for addr in to_addrs:
            rec = mail.Recipients.Add(addr)
            rec.Type = 1
            rec.Resolve()
        for addr in cc_addrs:
            rec = mail.Recipients.Add(addr)
            rec.Type = 2
            rec.Resolve()
        for addr in bcc_addrs:
            rec = mail.Recipients.Add(addr)
            rec.Type = 3
            rec.Resolve()

        mail.SentOnBehalfOfName = Config.SENDER_EMAIL

        original_html = mail.HTMLBody
        body_start = original_html.find("<body")
        if body_start != -1:
            body_end = original_html.find(">", body_start) + 1
            mail.HTMLBody = original_html[:body_end] + body_html + original_html[body_end:]
        else:
            mail.HTMLBody = body_html + original_html

        if mode == "production":
            mail.Send()
            logger.info(f"Email SENT for Rule {rule.id}")
        elif mode == "draft":
            mail.Save()
            logger.info(f"Email SAVED TO DRAFTS for Rule {rule.id}")


def get_email_provider() -> BaseEmailProvider:
    if Config.EMAIL_PROVIDER == "outlook":
        return OutlookEmailProvider()
    return MockEmailProvider()
