import logging
from typing import List
from models import Rule

logger = logging.getLogger(__name__)

class ConflictResolver:
    @staticmethod
    def resolve(matched_rules: List[Rule]) -> List[Rule]:
        if not matched_rules: return []
        if len(matched_rules) == 1: return matched_rules
        
        signatures = set(r.signature for r in matched_rules if r.signature)
        if len(signatures) == 1:
            logger.info(f"Multiple rules matched but share signature. Sending one mail.")
            return [matched_rules[0]]
            
        ids = {str(r.id) for r in matched_rules}
        linked_ids = {str(r.linked_role) for r in matched_rules if r.linked_role}
        
        if linked_ids and (ids.issubset(linked_ids) or linked_ids.issubset(ids)):
            logger.info("Multiple rules matched with different signatures, but they are linked. Sending multiple mails.")
            return matched_rules
            
        logger.error(f"Conflict detected! Matched rules: {[r.id for r in matched_rules]}. Aborting send.")
        return []