import logging

import config
from mail_processor import MailProcessor
from outlook_client import OutlookClient


def validate_config():
    required = {
        "TECH_MAIL_FOLDER": config.TECH_MAIL_FOLDER,
        "TECH_MAIL_SMTP": config.TECH_MAIL_SMTP,
        "RELAY_MAIL_FOLDER": config.RELAY_MAIL_FOLDER,
        "RELAY_MAIL_SMTP": config.RELAY_MAIL_SMTP,
        "BRIDGE_SUBJECT": config.BRIDGE_SUBJECT,
    }
    missing = [name for name, value in required.items() if not str(value).strip()]
    if missing:
        raise ValueError("Заполните параметры config.py: " + ", ".join(missing))

    phrases = config.REQUEST_SUBJECT_PHRASE
    if (
        not isinstance(phrases, list)
        or not phrases
        or any(not isinstance(phrase, str) or not phrase.strip() for phrase in phrases)
    ):
        raise ValueError(
            "REQUEST_SUBJECT_PHRASE должен быть непустым списком фраз"
        )
    normalized_phrases = [phrase.strip().casefold() for phrase in phrases]
    if len(normalized_phrases) != len(set(normalized_phrases)):
        raise ValueError("REQUEST_SUBJECT_PHRASE содержит повторяющиеся фразы")

    descriptions = config.REQUEST_SUBJECT_DESCRIPTIONS
    if not isinstance(descriptions, dict):
        raise ValueError("REQUEST_SUBJECT_DESCRIPTIONS должен быть словарём")
    missing_descriptions = [
        phrase
        for phrase in phrases
        if not isinstance(descriptions.get(phrase), str)
        or not descriptions[phrase].strip()
    ]
    if missing_descriptions:
        raise ValueError(
            "Добавьте описания в REQUEST_SUBJECT_DESCRIPTIONS: "
            + ", ".join(missing_descriptions)
        )

    for name in ("SCAN_LIMIT", "POLL_SECONDS", "SEND_RECOVERY_SECONDS"):
        value = getattr(config, name)
        if not isinstance(value, int) or isinstance(value, bool) or value <= 0:
            raise ValueError(f"{name} должен быть положительным целым числом")

    for name in ("TECH_MAIL_SMTP", "RELAY_MAIL_SMTP"):
        if "@" not in getattr(config, name):
            raise ValueError(f"{name} должен содержать почтовый адрес")


def configure_logging():
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        handlers=[
            logging.StreamHandler(),
            logging.FileHandler(config.LOG_FILE, encoding="utf-8"),
        ],
        force=True,
    )


def main():
    configure_logging()
    validate_config()
    logging.info("Запуск ARM-почтового моста")

    outlook = OutlookClient(
        folder_name=config.TECH_MAIL_FOLDER,
        relay_folder_name=config.RELAY_MAIL_FOLDER,
        sender_smtp=config.TECH_MAIL_SMTP,
        inbox_name=config.INBOX_FOLDER,
        sent_name=config.SENT_FOLDER,
    )
    processor = MailProcessor(outlook, config)
    try:
        processor.run()
    except KeyboardInterrupt:
        logging.info("Остановлено пользователем")


if __name__ == "__main__":
    main()
