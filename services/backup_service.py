import os
import shutil
from datetime import datetime
import logging
from config import Config

logger = logging.getLogger(__name__)


class BackupService:
    @staticmethod
    def create_backup():
        os.makedirs(Config.BACKUP_DIR, exist_ok=True)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        if os.path.exists(Config.TICKETS_FILE):
            shutil.copy(
                Config.TICKETS_FILE,
                os.path.join(Config.BACKUP_DIR, f"tickets_{timestamp}.xlsx"),
            )
        if os.path.exists(Config.RULES_FILE):
            shutil.copy(
                Config.RULES_FILE,
                os.path.join(Config.BACKUP_DIR, f"rules_{timestamp}.xlsx"),
            )
        logger.info("Backup created successfully.")
