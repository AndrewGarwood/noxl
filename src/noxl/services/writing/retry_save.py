"""
*`@file`* `services/writing/retry/save`
"""

from pyqi import RetryOptions
from lute import LogMsg, get_logger
from typing import Any, Callable
import time

mlog = get_logger(__file__, name_depth=2)

def save_with_retry(
    write_fn: Callable[..., None], 
    options: RetryOptions,
    *,
    is_success: Callable[[Any], bool] | None = None
) -> None:
    start = time.monotonic()
    attempt = 0
    timeout = options.timeout
    delay = options.delay
    max_attempts = options.max_attempts
    while attempt <= max_attempts:
        attempt += 1
        try:
            result = write_fn() # options
            if is_success is not None:
                if is_success(result):
                    return
                raise RuntimeError(LogMsg(f"is_success(write_fn()) returned False"))
            return
        except Exception as e:
            elapsed = time.monotonic() - start
            if elapsed >= timeout:
                raise TimeoutError(LogMsg.err(e,
                    f"Timed out attempting to save workbook",
                    attempt=attempt,
                    elapsed_seconds=round(elapsed, 2),
                )) from e
            mlog.warning(LogMsg.err(e, 
                "Save attempt failed. Retrying...", 
                attempt=attempt,
                elapsed_seconds=round(elapsed, 2),
                retry_delay_seconds=delay,
            ))
            time.sleep(delay)