import logging
from config import Config
from models import Rule, EmailContext

logger = logging.getLogger(__name__)


class RuleEvaluator:
    @staticmethod
    def evaluate(rule: Rule, context: EmailContext) -> bool:
        def log_fail(reason: str) -> bool:
            if Config.DEBUG_MODE:
                logger.debug(f"  [Rule {rule.id} - {rule.name}] FAILED: {reason}")
            return False

        # 1. Stop Condition: abort rule if any stop_role address appears in From, To, or CC
        for stop_role in rule.stop_roles:
            if RuleEvaluator._match_addr(stop_role, context.from_addr) or any(
                RuleEvaluator._match_addr(stop_role, addr)
                for addr in context.to_addrs + context.cc_addrs
            ):
                return log_fail(f"StopRole triggered by '{stop_role}'")

        # 2. Contains (OR): at least one phrase must be present in the body
        if rule.contains_vals:
            if not any(val.lower() in context.body for val in rule.contains_vals):
                return log_fail(
                    f"Contains (OR) failed. None of {rule.contains_vals} found in body."
                )

        # 3. NotContains (AND): none of the excluded phrases may appear in the body
        if rule.not_contains_vals:
            if not all(val.lower() not in context.body for val in rule.not_contains_vals):
                return log_fail("NotContains (AND) failed. Found excluded text in body.")

        # 4. From (OR): sender must match one of the configured addresses
        if rule.from_vals:
            if not any(RuleEvaluator._match_addr(val, context.from_addr) for val in rule.from_vals):
                return log_fail(
                    f"From failed. Expected one of {rule.from_vals}, got '{context.from_addr}'"
                )

        # 5. To (OR): at least one To recipient must match
        if rule.to_vals:
            if not any(
                any(RuleEvaluator._match_addr(val, to) for to in context.to_addrs)
                for val in rule.to_vals
            ):
                return log_fail(
                    f"To failed. Expected one of {rule.to_vals}, got {context.to_addrs}"
                )

        # 6. CC (OR): at least one CC recipient must match
        if rule.cc_vals:
            if not any(
                any(RuleEvaluator._match_addr(val, cc) for cc in context.cc_addrs)
                for val in rule.cc_vals
            ):
                return log_fail(
                    f"CC failed. Expected one of {rule.cc_vals}, got {context.cc_addrs}"
                )

        # 7. ToOrCC (OR): at least one recipient in To or CC must match
        if rule.to_or_cc_vals:
            all_recipients = context.to_addrs + context.cc_addrs
            if not any(
                any(RuleEvaluator._match_addr(val, rec) for rec in all_recipients)
                for val in rule.to_or_cc_vals
            ):
                return log_fail(
                    f"ToOrCC failed. Expected one of {rule.to_or_cc_vals}, got {all_recipients}"
                )

        return True

    @staticmethod
    def _match_addr(rule_addr: str, email_addr: str) -> bool:
        if not rule_addr or not email_addr:
            return False
        return rule_addr.lower() in email_addr.lower()
