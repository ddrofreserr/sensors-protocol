import os

# Noise thresholds (percent change relative to previous day)
NOISE_RISE_PCT = float(os.getenv("NOISE_RISE_PCT", "30"))
NOISE_DROP_PCT = float(os.getenv("NOISE_DROP_PCT", "-30"))

# Temperature thresholds (°C delta relative to previous day)
TEMP_RISE_C = float(os.getenv("TEMP_RISE_C", "3"))
TEMP_DROP_C = float(os.getenv("TEMP_DROP_C", "-3"))

# Absolute temperature threshold — sensor appears in protocol even without delta
TEMP_HIGH_C = float(os.getenv("TEMP_HIGH_C", "50"))

APP_MODE = os.getenv("APP_MODE", "prod").strip().lower()
if APP_MODE not in {"prod", "debug"}:
    APP_MODE = "prod"
