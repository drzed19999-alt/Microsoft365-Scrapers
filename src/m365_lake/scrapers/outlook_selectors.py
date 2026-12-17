"""Selector lists for OWA. Microsoft renames these roughly every 6-12 months;
keep this file isolated so the scraper itself does not have to change.

Each name is a fallback chain: the scraper tries entries in order and uses the
first one that returns a non-empty match.
"""
from __future__ import annotations

FOLDER_NODE = [
    "div[role='tree'] div[role='treeitem']",
    "div[aria-label='Folder pane'] div[role='treeitem']",
    "nav[aria-label='Folder pane'] div[role='treeitem']",
    "div[role='treeitem']",
]

# Tree nodes that are section headers / accounts / shortcuts, not real folders.
# Matched case-insensitively against the parsed folder name (EN + FR + common locales).
FOLDER_SKIP_NAMES = {
    "favourites", "favorites", "favoris", "favoritos", "favoriten",
    "folders", "dossiers", "carpetas", "ordner",
    "groups", "groupes", "go to groups", "accéder aux groupes",
    "more", "plus", "pinned", "shortcuts", "add favorite", "add favourite",
    "ajouter aux favoris", "create new folder", "new folder",
    "nouveau dossier", "créer un nouveau dossier",
    "search folders", "dossiers de recherche",
}

SCROLL_LIST = [
    "div[role='region'][aria-label*='Message list']",
    "div[aria-label='Message list']",
    "div.customScrollBar[aria-label*='message']",
]

# OWA uses role=option with data-convid (conversation view) or data-itemid
# (individual-message view, common on work tenants); everything useful
# (sender, subject, date, preview) is in the row's aria-label.
MESSAGE_ROW = [
    "div[role='option'][data-convid]",
    "div[role='option'][data-itemid]",
    "div[role='region'][aria-label*='Message list' i] div[role='option'][aria-label]",
    "div[aria-label*='Message list' i] div[role='option'][aria-label]",
]

MESSAGE_SUBJECT = [
    "div[aria-label*='Subject']",
    "span[data-automation-id='SubjectText']",
    "span[title]:has-text('')",
    "div[role='heading']",
]

MESSAGE_SENDER_NAME = [
    "span[data-automation-id='SenderName']",
    "span[role='heading']:first-of-type",
    "div.XG6Vc",
]

MESSAGE_SENDER_ADDRESS = [
    "span[data-automation-id='SenderSmtp']",
    "a[href^='mailto:']",
    "div[aria-label*='smtp' i]",
]

MESSAGE_TIMESTAMP = [
    "span[data-automation-id='SentReceivedSavedTime']",
    "span[aria-label*='received' i]",
    "time",
]

MESSAGE_RECIPIENT_TO = [
    "div[aria-label^='To'] span[data-automation-id='TextField']",
    "div[aria-label^='To'] button",
    "div[aria-label='To'] a",
]

MESSAGE_RECIPIENT_CC = [
    "div[aria-label^='Cc'] span[data-automation-id='TextField']",
    "div[aria-label^='Cc'] button",
    "div[aria-label='Cc'] a",
]

MESSAGE_BODY = [
    "div[role='main'] div[aria-label='Message body']",
    "div[role='main'] div.rps_1234",
    "div[role='main'] iframe + div",
    "div[role='main'] div[tabindex='0']",
]

ATTACHMENT_ROW = [
    "button[aria-label*='Attachment']",
    "div[aria-label*='attachment' i][role='listitem']",
    "div[aria-label*='Attachment']",
]

ATTACHMENT_DOWNLOAD = [
    "button[aria-label^='Download']",
    "button[name='Download']",
    "div[role='menu'] button:has-text('Download')",
]
