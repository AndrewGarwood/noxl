"""
*`@module`* `services/write/__init__`
"""

from .inplace import (replace_rows)
from .retry_save import save_with_retry
from .types import (EndpointCache, EndpointMetaDict, SkipRowReplacementPredicate)