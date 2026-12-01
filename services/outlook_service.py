import logging
import re
from typing import Optional
import win32com.client
from models import EmailContext
from services.email_provider import extract_latest_message_body

logger = logging.getLogger(__name__)


class OutlookService:
    def __init__(self):
        self.app = win32com.client.Dispatch("Outlook.Application")
        self.namespace = self.app.GetNamespace("MAPI")
        self.inbox = self.namespace.GetDefaultFolder(6)

    @staticmethod
    def _resolve_smtp_address(address_entry):
        if not address_entry:
            return ""
        try:
            addr_type = getattr(address_entry, "AddressExchangeType", "UNKNOWN")
            if addr_type != "EX":
                addr = getattr(address_entry, "Address", "")
                if addr and "@" in addr:
                    return addr
                return getattr(address_entry, "Name", "") or ""
        except Exception:
            pass

        try:
            ex_user = address_entry.GetExchangeUser()
            if ex_user and getattr(ex_user, "PrimarySmtpAddress", ""):
                return ex_user.PrimarySmtpAddress
        except Exception:
            pass

        try:
            ex_dl = address_entry.GetExchangeDistributionList()
            if ex_dl and getattr(ex_dl, "PrimarySmtpAddress", ""):
                return ex_dl.PrimarySmtpAddress
        except Exception:
            pass

        pa = getattr(address_entry, "PropertyAccessor", None)
        if pa:
            for prop_tag in [
                "http://schemas.microsoft.com/mapi/proptag/0x39FE001F",
                "http://schemas.microsoft.com/mapi/proptag/0x0065001F",
                "http://schemas.microsoft.com/mapi/proptag/0x3003001F",
            ]:
                try:
                    smtp = pa.GetProperty(prop_tag)
                    if smtp and "@" in str(smtp):
                        return str(smtp)
                except Exception:
                    pass
        return getattr(address_entry, "Address", "") or getattr(address_entry, "Name", "") or ""

    @staticmethod
    def _get_original_sender_smtp(mail_item, namespace=None):
        """Resolve the actual sender SMTP address rather than the delegated mailbox."""
        pa = getattr(mail_item, "PropertyAccessor", None)
        if pa:
            for prop_tag in [
                "http://schemas.microsoft.com/mapi/proptag/0x5D01001F",  # PR_SENDER_SMTP_ADDRESS
                "http://schemas.microsoft.com/mapi/proptag/0x0042001F",  # PR_SENT_REPRESENTING_SMTP_ADDRESS
            ]:
                try:
                    smtp = pa.GetProperty(prop_tag)
                    if smtp and "@" in str(smtp):
                        return str(smtp).lower()
                except Exception:
                    pass

        try:
            sender = getattr(mail_item, "Sender", None)
            if sender:
                resolved = OutlookService._resolve_smtp_address(sender)
                if resolved and "@" in resolved:
                    return resolved.lower()
        except Exception:
            pass

        return str(getattr(mail_item, "SenderEmailAddress", "") or "").lower()

    @staticmethod
    def _get_representing_sender_smtp(mail_item, namespace=None):
        """Resolve the delegated/shared mailbox SMTP address if sent on behalf of another account."""
        pa = getattr(mail_item, "PropertyAccessor", None)
        if pa:
            for prop_tag in [
                "http://schemas.microsoft.com/mapi/proptag/0x5D02001F",  # PR_SENT_REPRESENTING_SMTP_ADDRESS_W
                "http://schemas.microsoft.com/mapi/proptag/0x0065001F",  # PR_SENT_REPRESENTING_EMAIL_ADDRESS
            ]:
                try:
                    smtp = pa.GetProperty(prop_tag)
                    if smtp and "@" in str(smtp):
                        return str(smtp).lower()
                except Exception:
                    pass

        try:
            behalf_name = getattr(mail_item, "SentOnBehalfOfName", "")
            if behalf_name:
                if "@" in behalf_name:
                    return behalf_name.lower()
                elif namespace:
                    rec = namespace.CreateRecipient(behalf_name)
                    if rec and rec.Resolve():
                        resolved = OutlookService._resolve_smtp_address(rec.AddressEntry)
                        if resolved and "@" in resolved:
                            return resolved.lower()
        except Exception:
            pass

        return ""

    @staticmethod
    def _get_recipient_smtp(recip, namespace=None):
        try:
            addr_entry = getattr(recip, "AddressEntry", None)
            if addr_entry:
                resolved = OutlookService._resolve_smtp_address(addr_entry)
                if resolved and "@" in resolved:
                    return resolved.lower()
        except Exception:
            pass

        if namespace:
            try:
                name_str = getattr(recip, "Name", "")
                if name_str:
                    rec = namespace.CreateRecipient(name_str)
                    if rec and rec.Resolve():
                        ae = rec.AddressEntry
                        resolved = OutlookService._resolve_smtp_address(ae)
                        if resolved and "@" in resolved:
                            return resolved.lower()
            except Exception:
                pass

        addr = getattr(recip, "Address", "")
        if addr and "@" in addr:
            return addr.lower()
        return getattr(recip, "Name", "").lower() or ""

    @staticmethod
    def _get_latest_message_body(full_body: str) -> str:
        return extract_latest_message_body(full_body)

    def find_latest_email(self, request_id: str) -> Optional[EmailContext]:
        messages = self.inbox.Items
        messages.Sort("[ReceivedTime]", True)

        target_mail = None
        for message in messages:
            if message.Class == 43:
                subj = str(getattr(message, "Subject", "") or "")
                body = str(getattr(message, "Body", "") or "")
                if request_id in subj or request_id in body:
                    target_mail = message
                    break

        if not target_mail:
            return None

        conversation_id = target_mail.ConversationID
        latest_mail = None
        for message in messages:
            if message.Class == 43 and message.ConversationID == conversation_id:
                latest_mail = message
                break

        if not latest_mail:
            return None

        to_addrs, cc_addrs = [], []
        for recip in latest_mail.Recipients:
            smtp = self._get_recipient_smtp(recip, self.namespace)
            if recip.Type == 1:
                to_addrs.append(smtp)
            elif recip.Type == 2:
                cc_addrs.append(smtp)

        plain_body = str(getattr(latest_mail, "Body", "") or "")
        if not plain_body.strip():
            html_body = str(getattr(latest_mail, "HTMLBody", "") or "")
            plain_body = re.sub(r"<[^<]+?>", "", html_body)

        latest_body = self._get_latest_message_body(plain_body)
        original_sender = self._get_original_sender_smtp(latest_mail, self.namespace)
        representing_sender = self._get_representing_sender_smtp(latest_mail, self.namespace)
        from_addr = representing_sender if representing_sender else original_sender

        return EmailContext(
            mail_item=latest_mail,
            body=latest_body.lower(),
            from_addr=from_addr,
            to_addrs=to_addrs,
            cc_addrs=cc_addrs,
            subject=str(getattr(latest_mail, "Subject", "") or ""),
            original_sender=original_sender,
            representing_sender=representing_sender,
        )
