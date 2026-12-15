"""
*`@file`* `services/write/retry/save`
"""

from pyqi import RetryOptions
from lute import LogMsg, get_logger
from typing import Any, Callable, TypeVar
import time

R = TypeVar('R')
mlog = get_logger(__file__, name_depth=2)

def save_with_retry(
    write_fn: Callable[..., R], 
    options: RetryOptions,
    *,
    is_success: Callable[[R], bool] | None = None
) -> tuple[bool, R | None, Exception | None]:
    """
    *`@returns`* `(success, last_result, last_error)`
    """
    start = time.monotonic()
    attempt = 0
    timeout = options.timeout
    delay = options.delay
    max_attempts = options.max_attempts
    last_result: R | None = None
    last_error: Exception | None = None
    while attempt <= max_attempts:
        attempt += 1
        try:
            result = write_fn() # options
            last_result = result
            if is_success is not None:
                if is_success(result):
                    return (True, result, last_error)
                raise RuntimeError(LogMsg(
                    f"is_success(write_fn()) returned False",
                    f"raising exception to fail this attempt",
                    f"({attempt} of {max_attempts})"
                ))
            return (True, result, last_error)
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
    return (False, last_result, last_error)