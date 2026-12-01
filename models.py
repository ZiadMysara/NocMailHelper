from dataclasses import dataclass, field
from typing import Any, List


@dataclass
class Ticket:
    row_idx: int
    status_flag: str
    request_id: str
    subject: str
    status_col: int = 1


@dataclass
class Rule:
    id: int
    name: str
    contains_vals: List[str] = field(default_factory=list)
    not_contains_vals: List[str] = field(default_factory=list)
    from_vals: List[str] = field(default_factory=list)
    to_vals: List[str] = field(default_factory=list)
    cc_vals: List[str] = field(default_factory=list)
    to_or_cc_vals: List[str] = field(default_factory=list)
    stop_roles: List[str] = field(default_factory=list)
    signature: str = ""
    text: str = ""
    replacement_sentence: str = ""
    send_mail_to: str = ""
    send_mail_cc: str = ""
    send_mail_bcc: str = ""
    linked_role: str = ""


@dataclass
class EmailContext:
    mail_item: Any
    body: str
    from_addr: str
    to_addrs: List[str]
    cc_addrs: List[str]
    subject: str
    original_sender: str = ""       # Actual sender SMTP address
    representing_sender: str = ""   # Delegated / shared mailbox address if applicable
