import logging
import openpyxl
from openpyxl.styles import PatternFill, Font
from config import Config
from models import Ticket, Rule

logger = logging.getLogger(__name__)


class ExcelService:
    @staticmethod
    def read_tickets():
        wb = openpyxl.load_workbook(Config.TICKETS_FILE)
        ws = wb["Tickets"]
        tickets = []

        header_row = 1
        for row in ws.iter_rows(min_row=1, max_row=10):
            for cell in row:
                val = str(cell.value or "").strip().lower()
                if val in ("status", "done aut"):
                    header_row = cell.row
                    break
            if header_row != 1:
                break

        headers = {
            str(cell.value).strip().lower(): cell.column
            for cell in ws[header_row]
            if cell.value
        }
        status_col = headers.get("status", headers.get("done aut", 1))
        req_id_col = headers.get("request id", 2)
        subject_col = headers.get("subject", 4)

        for row_idx in range(header_row + 1, ws.max_row + 1):
            req_id = ws.cell(row=row_idx, column=req_id_col).value
            if req_id:
                tickets.append(
                    Ticket(
                        row_idx=row_idx,
                        status_flag=str(ws.cell(row=row_idx, column=status_col).value or ""),
                        request_id=str(req_id).strip(),
                        subject=str(ws.cell(row=row_idx, column=subject_col).value or ""),
                        status_col=status_col,
                    )
                )
        return wb, ws, tickets

    @staticmethod
    def read_rules():
        wb = openpyxl.load_workbook(Config.RULES_FILE)
        ws = wb["EmailRoles"]

        header_row = 1
        for row in ws.iter_rows(min_row=1, max_row=10):
            for cell in row:
                if cell.value and str(cell.value).strip().lower() == "id":
                    header_row = cell.row
                    break
            if header_row != 1:
                break

        headers = {
            str(cell.value).strip().lower(): cell.column
            for cell in ws[header_row]
            if cell.value
        }
        logger.debug(f"Loaded rule headers: {headers}")

        rules_dict = {}
        current_rule_id = None

        for row_idx in range(header_row + 1, ws.max_row + 1):
            def get_val(*col_names_lower):
                for col_name in col_names_lower:
                    col_idx = headers.get(col_name, 0)
                    if col_idx:
                        val = ws.cell(row=row_idx, column=col_idx).value
                        return str(val or "").strip()
                return ""

            id_val = get_val("id")
            name_val = get_val("name")
            contains_val = get_val("contains", "containe")
            not_contains_val = get_val("notcontains", "notcontaine")
            from_val = get_val("from")
            to_val = get_val("to")
            cc_val = get_val("cc")
            to_or_cc_val = get_val("toorcc")
            stop_role_val = get_val("stoproletooccorfrom", "stoproletoorccorfrom")
            signature_val = get_val("signature")
            text_val = get_val("text")
            replacement_val = get_val("replacementsentence", "replacmentsentence")
            send_to_val = get_val("sendmailto")
            send_cc_val = get_val("sendmailcc")
            send_bcc_val = get_val("sendmailbcc")
            linked_val = get_val("linkedrole")

            all_vals = [
                id_val, name_val, contains_val, not_contains_val, from_val,
                to_val, cc_val, to_or_cc_val, stop_role_val, signature_val,
                text_val, replacement_val, send_to_val, send_cc_val, send_bcc_val, linked_val,
            ]
            if all(v == "" for v in all_vals):
                continue

            if id_val:
                try:
                    rule_id = int(id_val)
                except ValueError:
                    continue

                if rule_id == 0:
                    break

                current_rule_id = rule_id
                if rule_id not in rules_dict:
                    rules_dict[rule_id] = Rule(id=rule_id, name=name_val)
            elif current_rule_id is not None:
                rule_id = current_rule_id
            else:
                continue

            r = rules_dict[rule_id]

            if contains_val and contains_val not in ("&", "||"):
                r.contains_vals.append(contains_val)
            if not_contains_val and not_contains_val not in ("&", "||"):
                r.not_contains_vals.append(not_contains_val)
            if from_val:
                r.from_vals.append(from_val.lower())
            if to_val:
                r.to_vals.append(to_val.lower())
            if cc_val:
                r.cc_vals.append(cc_val.lower())
            if to_or_cc_val:
                r.to_or_cc_vals.append(to_or_cc_val.lower())
            if stop_role_val:
                r.stop_roles.append(stop_role_val.lower())

            if name_val:
                r.name = name_val
            if signature_val:
                r.signature = signature_val
            if text_val:
                r.text = text_val
            if replacement_val:
                r.replacement_sentence = replacement_val
            if send_to_val:
                r.send_mail_to = send_to_val
            if send_cc_val:
                r.send_mail_cc = send_cc_val
            if send_bcc_val:
                r.send_mail_bcc = send_bcc_val
            if linked_val:
                r.linked_role = linked_val

        logger.info(f"Successfully loaded {len(rules_dict)} unique rules.")
        for rule_id, r in rules_dict.items():
            logger.info(
                f"  Rule {rule_id} ({r.name}): signature='{r.signature}', "
                f"Contains({len(r.contains_vals)}), From({len(r.from_vals)})"
            )

        return list(rules_dict.values())

    @staticmethod
    def update_ticket(ws, ticket: Ticket, status: str):
        cell = ws.cell(row=ticket.row_idx, column=ticket.status_col)
        cell.value = status
        if status == "D":
            cell.fill = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")
            cell.font = Font(color="FFFFFF", bold=True)

    @staticmethod
    def save_workbook(wb):
        try:
            wb.save(Config.TICKETS_FILE)
        except PermissionError:
            logger.error(f"PERMISSION DENIED: Please close '{Config.TICKETS_FILE}'!")
            print("\n" + "=" * 60)
            print("ERROR: Cannot save Excel file!")
            print(f"Please CLOSE '{Config.TICKETS_FILE}' and run the script again.")
            print("=" * 60 + "\n")
        except Exception as e:
            logger.error(f"Unexpected error saving workbook: {e}")
