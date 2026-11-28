# How far back to sync (days)
SYNC_PAST_DAYS = 7

# How far ahead to sync (days)
SYNC_FUTURE_DAYS = 60

# Optional: override the sync window with specific dates (format: "YYYY-MM-DD")
# When set, these take priority over SYNC_PAST_DAYS / SYNC_FUTURE_DAYS
SYNC_START_DATE = ""
SYNC_END_DATE = ""

# Split large sync windows into chunks of this many days to avoid Outlook COM
# slowdowns/timeouts when fetching a wide date range in one call. Set to 0 to
# disable chunking and sync the whole window in a single pass.
SYNC_CHUNK_DAYS = 7

# Preview mode - set True to see what would be synced without making changes
DRY_RUN = False

# Informational only: the per-user registry Run key decides whether Exchange
# Mirror starts on Windows login. Use Settings to change it; this value is
# updated there when saved. Editing it here has no effect.
START_ON_WINDOWS_LOGIN = False

# Start the periodic sync as soon as the tray app starts (including after
# Windows login). Set to False to start it manually from the tray menu.
AUTO_START_SYNC = True

# Log file path
LOG_FILE = "mirror.log"

# Prefix added to the subject of mirrored copies (set to "" to disable)
MIRROR_SUBJECT_PREFIX = "[Mirror] "

# Outlook category assigned to mirrored copies (set to "" to disable)
MIRROR_CATEGORY = "Mirrored"

# How often to sync in tray mode (minutes)
SYNC_INTERVAL_MINUTES = 15

# Account selection for tray mode (SMTP address or display name)
# Leave empty to auto-detect (works when exactly 2 accounts exist)
ACCOUNT_A = ""
ACCOUNT_B = ""

# Category names and defaults for synchronization privacy.
# Match complete Outlook category names, case-insensitively.
# DoNotSync takes precedence over Secret and global anonymization.
DO_NOT_SYNC_CATEGORY = "DoNotSync"
SECRET_CATEGORY = "Secret"

# Anonymize every mirror within the configured sync window.
ANONYMIZE_ALL = False

# Anonymized mirror subject before MIRROR_SUBJECT_PREFIX is applied.
ANONYMIZED_SUBJECT = "Belegt"
