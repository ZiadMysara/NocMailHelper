import logging
from config import Config


def setup_logging():
    for handler in logging.root.handlers[:]:
        logging.root.removeHandler(handler)

    log_level = logging.DEBUG if Config.DEBUG_MODE else logging.INFO

    logging.basicConfig(
        filename=Config.LOG_FILE,
        level=log_level,
        format="%(asctime)s - %(levelname)s - %(message)s",
    )
    console = logging.StreamHandler()
    console.setLevel(log_level)
    console.setFormatter(logging.Formatter("%(levelname)s - %(message)s"))
    logging.getLogger("").addHandler(console)
