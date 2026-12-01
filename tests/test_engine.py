import os
import tempfile
import unittest
from config import Config
from models import EmailContext, Rule
from engine.evaluator import RuleEvaluator
from engine.resolver import ConflictResolver
from engine.dispatcher import EmailDispatcher
from services.email_provider import MockEmailProvider, extract_latest_message_body
from services.signature_service import SignatureService


class TestRuleEvaluator(unittest.TestCase):
    def _sample_context(self):
        return EmailContext(
            mail_item=None,
            body="hello team, please update us on the below issue.",
            from_addr="vendor-support@partner-net.example",
            to_addrs=["support-ops@example.com"],
            cc_addrs=["tier2-ops@example.com"],
            subject="[REQ-1001] Packet Loss",
        )

    def test_rule_matches_all_conditions(self):
        rule = Rule(
            id=1,
            name="Partner Follow-Up",
            contains_vals=["update us on the below issue", "other phrase"],
            not_contains_vals=["resolved", "closed"],
            from_vals=["vendor-support@partner-net.example"],
            to_vals=["support-ops@example.com"],
        )
        self.assertTrue(RuleEvaluator.evaluate(rule, self._sample_context()))

    def test_stop_role_blocks_match(self):
        rule = Rule(
            id=2,
            name="Blocked by StopRole",
            contains_vals=["update us"],
            stop_roles=["tier2-ops@example.com"],
        )
        self.assertFalse(RuleEvaluator.evaluate(rule, self._sample_context()))

    def test_not_contains_blocks_match(self):
        rule = Rule(
            id=3,
            name="Excluded Phrase",
            contains_vals=["update us"],
            not_contains_vals=["below issue"],
        )
        self.assertFalse(RuleEvaluator.evaluate(rule, self._sample_context()))


class TestConflictResolver(unittest.TestCase):
    def test_single_rule_passes(self):
        r1 = Rule(id=1, name="R1", signature="SigA")
        self.assertEqual(ConflictResolver.resolve([r1]), [r1])

    def test_same_signature_deduplicates(self):
        r1 = Rule(id=1, name="R1", signature="SigA")
        r2 = Rule(id=2, name="R2", signature="SigA")
        self.assertEqual(ConflictResolver.resolve([r1, r2]), [r1])

    def test_linked_rules_both_execute(self):
        r1 = Rule(id=1, name="R1", signature="SigA", linked_role="2")
        r2 = Rule(id=2, name="R2", signature="SigB", linked_role="1")
        self.assertEqual(ConflictResolver.resolve([r1, r2]), [r1, r2])

    def test_unlinked_different_signatures_abort(self):
        r1 = Rule(id=1, name="R1", signature="SigA")
        r2 = Rule(id=2, name="R2", signature="SigB")
        self.assertEqual(ConflictResolver.resolve([r1, r2]), [])


class TestEmailDispatcher(unittest.TestCase):
    def setUp(self):
        self._orig_sender = Config.SENDER_EMAIL
        Config.SENDER_EMAIL = "support-ops@example.com"

    def tearDown(self):
        Config.SENDER_EMAIL = self._orig_sender

    def test_reply_logic_self_sent_preserves_to_and_cc(self):
        ctx = EmailContext(
            mail_item=None,
            body="awaiting confirmation",
            from_addr="support-ops@example.com",
            to_addrs=["gateway-team@partner-net.example"],
            cc_addrs=["incident-manager@example.com"],
            subject="[REQ-1002] Gateway Timeout",
        )
        rule = Rule(id=2, name="Self-Sent Follow-Up")
        is_fwd, to_addrs, cc_addrs, bcc_addrs = EmailDispatcher.resolve_recipients(rule, ctx)
        self.assertFalse(is_fwd)
        self.assertEqual(to_addrs, ["gateway-team@partner-net.example"])
        self.assertEqual(cc_addrs, ["incident-manager@example.com"])
        self.assertEqual(bcc_addrs, [])

    def test_reply_logic_inbound_replies_to_sender_and_ccs_shared_mailbox(self):
        ctx = EmailContext(
            mail_item=None,
            body="please update us",
            from_addr="vendor-support@partner-net.example",
            to_addrs=["support-ops@example.com"],
            cc_addrs=["tier2-ops@example.com", "support-ops@example.com"],
            subject="[REQ-1001] Packet Loss",
        )
        rule = Rule(id=1, name="Inbound Reply")
        is_fwd, to_addrs, cc_addrs, _ = EmailDispatcher.resolve_recipients(rule, ctx)
        self.assertFalse(is_fwd)
        self.assertEqual(to_addrs, ["vendor-support@partner-net.example"])
        self.assertEqual(cc_addrs, ["tier2-ops@example.com", "support-ops@example.com"])

    def test_forward_mode_uses_rule_recipients(self):
        ctx = EmailContext(
            mail_item=None,
            body="service restored",
            from_addr="alerts@monitoring.example",
            to_addrs=["support-ops@example.com"],
            cc_addrs=[],
            subject="[REQ-1003] Service Restored",
        )
        rule = Rule(
            id=3,
            name="Audit Forward",
            send_mail_to="audit-log@example.com",
            send_mail_cc="ops-leads@example.com",
        )
        is_fwd, to_addrs, cc_addrs, bcc_addrs = EmailDispatcher.resolve_recipients(rule, ctx)
        self.assertTrue(is_fwd)
        self.assertEqual(to_addrs, ["audit-log@example.com"])
        self.assertEqual(cc_addrs, ["ops-leads@example.com"])
        self.assertEqual(bcc_addrs, [])

    def test_build_body_html_replaces_placeholder(self):
        rule = Rule(
            id=1,
            name="Placeholder Test",
            text="Custom status update.",
            replacement_sentence="{{MESSAGE_PLACEHOLDER}}",
        )
        html = EmailDispatcher.build_body_html(rule, "<p>{{MESSAGE_PLACEHOLDER}}</p>")
        self.assertIn("Custom status update.", html)
        self.assertNotIn("{{MESSAGE_PLACEHOLDER}}", html)


class TestMockProviderAndParsing(unittest.TestCase):
    def test_extract_latest_message_body_strips_quoted_chain(self):
        raw = (
            "Hello team,\nPlease check.\n\n"
            "-----Original Message-----\n"
            "From: someone@example.com\n"
            "Sent: 2026-11-14\n"
            "Old message content."
        )
        self.assertEqual(extract_latest_message_body(raw), "Hello team,\nPlease check.")

    def test_mock_provider_find_and_dispatch(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            provider = MockEmailProvider(output_dir=tmpdir)
            ctx = provider.find_latest_email("REQ-1001")
            self.assertIsNotNone(ctx)
            self.assertEqual(ctx.from_addr, "vendor-support@partner-net.example")
            self.assertNotIn("initial ticket opened", ctx.body)

            rule = Rule(
                id=1,
                name="Partner Follow-Up Request",
                signature="FollowUp_Update",
                text="We are investigating.",
                replacement_sentence="{{MESSAGE_PLACEHOLDER}}",
            )
            EmailDispatcher.execute(rule, ctx, provider)
            self.assertEqual(len(provider.dispatched_emails), 1)
            self.assertTrue(os.path.exists(os.path.join(tmpdir, "dispatched_emails.json")))

    def test_signature_service_loads_template(self):
        html = SignatureService.get_signature_with_images(None, "FollowUp_Update")
        self.assertIn("{{MESSAGE_PLACEHOLDER}}", html)


if __name__ == "__main__":
    unittest.main()
