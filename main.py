from logger_setup import setup_logging
from app import TicketMailHelperApp


if __name__ == "__main__":
    setup_logging()
    app = TicketMailHelperApp()
    app.run()
