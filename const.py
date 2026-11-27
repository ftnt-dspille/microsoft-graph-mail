"""
Copyright start
Copyright (C) 2008 - 2025 FortinetInc.
All rights reserved.
FORTINET CONFIDENTIAL & FORTINET PROPRIETARY SOURCE CODE
Copyright end
"""

# Graph's well-known mail folders, by mailFolder.wellKnownName (the form the Graph URL accepts).
# A folder path may start with one of these names or with the Outlook display name of the same
# folder; both are matched case-insensitively. The well-known name is checked first, so a
# root-level user folder that shares one of these names is reached by its folder id instead.
_WELL_KNOWN_FOLDER_NAMES = (
    'archive', 'clutter', 'conflicts', 'conversationhistory', 'deleteditems', 'drafts', 'inbox',
    'junkemail', 'localfailures', 'msgfolderroot', 'outbox', 'recoverableitemsdeletions', 'scheduled',
    'searchfolders', 'sentitems', 'serverfailures', 'syncissues',
)
_WELL_KNOWN_FOLDER_DISPLAY_NAMES = {
    'conversation history': 'conversationhistory',
    'deleted items': 'deleteditems',
    'junk email': 'junkemail',
    'local failures': 'localfailures',
    'recover deleted items': 'recoverableitemsdeletions',
    'search folders': 'searchfolders',
    'sent items': 'sentitems',
    'server failures': 'serverfailures',
    'sync issues': 'syncissues',
}
WELL_KNOWN_FOLDERS = {name: name for name in _WELL_KNOWN_FOLDER_NAMES}
WELL_KNOWN_FOLDERS.update(_WELL_KNOWN_FOLDER_DISPLAY_NAMES)

FLAG_STATUS = {
    "Not Flagged": "notFlagged",
    "Flagged": "flagged",
    "Complete": "complete"
}

IMPORTANCE = {
    "Low": "low",
    "Normal": "normal",
    "High": "high"
}

CATEGORY = {
    "Not Junk": "notJunk",
    "Spam": "spam",
    "Phishing": "phishing",
    "Malware": "malware",
    "Unknown Future Value": "unknownFutureValue"
}

DEFAULT_MESSAGE_LIMIT = 20
DEFAULT_FOLDER_LIMIT = 100
TMP_FILE_ROOT = '/tmp/'
DEFAULT_FOLDER = 'Inbox'
FILE_ATTACHMENT = '#microsoft.graph.fileAttachment'
INLINE_ATTACHMENT = '#microsoft.graph.outlookItem'
ITEM_ATTACHMENT = '#microsoft.graph.itemAttachment'

# access token constant

SCOPE = ['Mail.Read', 'Mail.ReadWrite']
# authorization types
AUTH_BEHALF_OF_USER = "On behalf of User - Delegated Permission"
AUTH_USING_APP = "Without a User - Application Permission"

# redirect url
DEFAULT_REDIRECT_URL = 'https://localhost/myapp'
REFRESH_TOKEN_FLAG = False