import logging
from typing import List
from config import Config
from models import Rule, EmailContext
from services.signature_service import SignatureService

logger = logging.getLogger(__name__)


class EmailDispatcher:
    @staticmethod
    def _split_addresses(raw: str) -> List[str]:
        return [addr.strip() for addr in raw.split(",") if addr.strip()]

    @staticmethod
    def resolve_recipients(rule: Rule, context: EmailContext):
        """
        Determine target To, CC, and BCC lists and whether the action is a Forward or Reply.

        - Forward mode: uses explicit `send_mail_to`, `send_mail_cc`, `send_mail_bcc` from the rule.
        - Reply Logic 1 (outbound/self-sent): if the latest email was sent by `SENDER_EMAIL`,
          preserve the original To and CC lists.
        - Reply Logic 2 (inbound/external): reply To the original sender, keep original CC
          (excluding the sender and `SENDER_EMAIL`), and add `SENDER_EMAIL` to CC.
        """
        is_forward = bool(rule.send_mail_to or rule.send_mail_cc or rule.send_mail_bcc)
        sender_email_lower = Config.SENDER_EMAIL.lower()

        if is_forward:
            to_addrs = EmailDispatcher._split_addresses(rule.send_mail_to)
            cc_addrs = EmailDispatcher._split_addresses(rule.send_mail_cc)
            bcc_addrs = EmailDispatcher._split_addresses(rule.send_mail_bcc)
            return True, to_addrs, cc_addrs, bcc_addrs

        is_self_sent = context.from_addr.lower() == sender_email_lower
        logger.info(f"  [Dispatcher] is_self_sent={is_self_sent}, from_addr={context.from_addr}")

        to_addrs: List[str] = []
        cc_addrs: List[str] = []

        if is_self_sent:
            logger.info("  [Dispatcher] Logic 1: Keeping original TO and CC")
            to_addrs = list(context.to_addrs)
            cc_addrs = list(context.cc_addrs)
        else:
            logger.info("  [Dispatcher] Logic 2: Replying to original sender")
            if context.from_addr and "@" in context.from_addr:
                to_addrs.append(context.from_addr)

            for addr in context.cc_addrs:
                addr_lower = addr.lower()
                if addr_lower and addr_lower != context.from_addr.lower() and addr_lower != sender_email_lower:
                    cc_addrs.append(addr)

            cc_addrs.append(Config.SENDER_EMAIL)

        return False, to_addrs, cc_addrs, []

    @staticmethod
    def build_body_html(rule: Rule, sig_html: str) -> str:
        final_text = rule.text
        if rule.replacement_sentence and final_text:
            sig_html = sig_html.replace(rule.replacement_sentence, final_text)
            return f"<br>{sig_html}<br>"
        if final_text:
            return f"<p>{final_text}</p><br>{sig_html}<br>"
        if sig_html:
            return f"<br>{sig_html}<br>"

        logger.warning("  [Dispatcher] WARNING: Both signature and text are empty!")
        return "<br><br>"

    @staticmethod
    def execute(rule: Rule, context: EmailContext, email_provider) -> None:
        if Config.APP_MODE == "dry":
            logger.info(f"[DRY RUN] Matched Rule {rule.id} ({rule.name})")
            return

        is_forward, to_addrs, cc_addrs, bcc_addrs = EmailDispatcher.resolve_recipients(rule, context)

        logger.info(f"  [Dispatcher] rule.signature='{rule.signature}', rule.text='{rule.text}'")
        sig_html = SignatureService.get_signature_with_images(
            email_provider.prepare_signature_target(context, is_forward),
            rule.signature,
        )
        body_html = EmailDispatcher.build_body_html(rule, sig_html)

        email_provider.dispatch_email(
            context=context,
            to_addrs=to_addrs,
            cc_addrs=cc_addrs,
            bcc_addrs=bcc_addrs,
            body_html=body_html,
            is_forward=is_forward,
            rule=rule,
            mode=Config.APP_MODE,
        )
