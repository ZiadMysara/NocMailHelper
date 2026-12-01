import logging
from config import Config
from services.backup_service import BackupService
from services.excel_service import ExcelService
from services.email_provider import get_email_provider
from engine.evaluator import RuleEvaluator
from engine.resolver import ConflictResolver
from engine.dispatcher import EmailDispatcher

logger = logging.getLogger(__name__)


class TicketMailHelperApp:
    def __init__(self, email_provider=None):
        Config.ensure_directories()
        self.email_provider = email_provider or get_email_provider()

    def run(self):
        logger.info(
            f"=== Starting Ticket Mail Helper in {Config.APP_MODE.upper()} mode "
            f"(provider={Config.EMAIL_PROVIDER}) ==="
        )
        if Config.DEBUG_MODE:
            logger.info("DEBUG MODE IS ENABLED: Detailed evaluation logs will be recorded.")

        BackupService.create_backup()

        wb, ws, tickets = ExcelService.read_tickets()
        rules = ExcelService.read_rules()

        processed_count = 0
        matched_count = 0

        for ticket in tickets:
            if ticket.status_flag == "D":
                continue

            processed_count += 1
            logger.info(f"Processing Ticket {ticket.request_id}...")
            context = self.email_provider.find_latest_email(ticket.request_id)

            if not context:
                logger.warning(f"Ticket {ticket.request_id}: Email not found.")
                continue

            if Config.DEBUG_MODE:
                logger.debug(f"  [Context] From: {context.from_addr}")
                logger.debug(f"  [Context] To: {context.to_addrs}")
                logger.debug(f"  [Context] CC: {context.cc_addrs}")
                cleaned_body = context.body.replace("\n", " ").replace("\r", "").strip()
                logger.debug(f"  [Context] Cleaned Body Snippet: {cleaned_body[:200]}...")

            matched_rules = [rule for rule in rules if RuleEvaluator.evaluate(rule, context)]
            rules_to_execute = ConflictResolver.resolve(matched_rules)

            if rules_to_execute:
                matched_count += 1
                for rule in rules_to_execute:
                    EmailDispatcher.execute(rule, context, self.email_provider)
                ExcelService.update_ticket(ws, ticket, "D")
            else:
                if matched_rules:
                    logger.error(f"Ticket {ticket.request_id}: Conflict prevented sending.")

        ExcelService.save_workbook(wb)
        logger.info("Tickets workbook updated and saved.")

        print("\n--- Execution Summary ---")
        print(f"Mode: {Config.APP_MODE} | Provider: {Config.EMAIL_PROVIDER} | Debug: {Config.DEBUG_MODE}")
        print(f"Processed Tickets: {processed_count}")
        print(f"Successfully Matched & Actioned: {matched_count}")
        print(f"Percentage: {((matched_count / processed_count) * 100) if processed_count > 0 else 0:.2f}%")
        print(f"Check {Config.LOG_FILE} for detailed logs.")
