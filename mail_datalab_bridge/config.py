from pathlib import Path


# ARM: ящик, открытый в настольном Outlook.
TECH_MAIL_FOLDER = "TEST MAIL"  # имя корня ящика в дереве Outlook
TECH_MAIL_SMTP = "technical@company.ru"

# Ящик-посредник, доступный из VARM по POP3/SMTP.
RELAY_MAIL_SMTP = "relay@company.ru"
# Точное имя корня этого же ящика в дереве Outlook на ARM.
# Из его «Входящих» ARM удаляет обработанный JSON-запрос.
RELAY_MAIL_FOLDER = "PERSONAL MAIL"

# Обычное обращение обрабатывается, если в теме есть хотя бы
# одна из фраз этого списка. Сравнение не зависит от регистра.
REQUEST_SUBJECT_PHRASE = [
    "вопрос помощнику",
    # "имя другого помощника",
]

# Описания помощников для автоответа на письмо с неверной темой.
# Для каждой фразы из REQUEST_SUBJECT_PHRASE нужно указать описание.
REQUEST_SUBJECT_DESCRIPTIONS = {
    "вопрос помощнику": "Отвечает на общие вопросы пользователей.",
    # "имя другого помощника": "Описание его возможностей.",
}

# Служебные письма ARM <-> VARM. Не используйте эту фразу для обычных писем.
BRIDGE_SUBJECT = "json_handlers"

# Имена стандартных папок могут отличаться в другой локализации Outlook.
INBOX_FOLDER = "Входящие"
SENT_FOLDER = "Отправленные"

SCAN_LIMIT = 100
POLL_SECONDS = 20

# Если процесс завершился точно во время Send(), мост сначала ищет письмо в
# «Отправленных» и только затем разрешает повторную отправку.
SEND_RECOVERY_SECONDS = 300

STATE_FILE = Path(__file__).with_name("state.json")
LOG_FILE = Path(__file__).with_name("mail_agent.log")
