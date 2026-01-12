"""Shared cache management for calendar operations."""

# Standard library imports
import json
import os
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional, Union

# Local application imports
from .config import cache_config
from .logging_config import get_logger

logger = get_logger(__name__)

# Cache base location
CACHE_BASE_DIR = cache_config.CACHE_BASE_DIR

# Global cache storage for calendar events
calendar_cache: Dict[str, Dict[str, Any]] = {}

# Calendar cache insertion order tracking (sorted by start time, earliest first)
calendar_cache_order: List[str] = []


def _get_calendar_cache_file() -> str:
    """Get the calendar cache file path."""
    return os.path.join(CACHE_BASE_DIR, "calendar_cache.json")


def _ensure_cache_dir_exists() -> None:
    """Ensure the cache directory exists."""
    if not os.path.exists(CACHE_BASE_DIR):
        os.makedirs(CACHE_BASE_DIR, exist_ok=True)


def _parse_event_time(time_str: str) -> datetime:
    """Parse event time string to datetime.

    Args:
        time_str: Time string in various formats

    Returns:
        datetime: Parsed datetime object
    """
    if not time_str:
        return datetime.min

    try:
        # Handle ISO format
        if 'T' in time_str:
            return datetime.fromisoformat(time_str.replace('Z', '+00:00'))
        # Handle space-separated format
        elif ' ' in time_str:
            try:
                return datetime.strptime(time_str, "%Y-%m-%d %H:%M:%S")
            except ValueError:
                return datetime.strptime(time_str, "%Y-%m-%d %H:%M")
        # Handle date only
        else:
            return datetime.strptime(time_str, "%Y-%m-%d")
    except (ValueError, TypeError) as e:
        logger.warning(f"Failed to parse event time '{time_str}': {e}")
        return datetime.min


def add_event_to_cache(entry_id: str, event_data: Dict[str, Any]) -> None:
    """Add a calendar event to the cache, sorted by start time.

    Args:
        entry_id: The unique identifier for the event
        event_data: The event data to store in the cache
    """
    global calendar_cache, calendar_cache_order

    # If event already exists, remove it from order list first
    if entry_id in calendar_cache:
        try:
            calendar_cache_order.remove(entry_id)
        except ValueError:
            pass

    # Add to cache
    calendar_cache[entry_id] = event_data

    # Parse start time for sorting
    start_time_str = event_data.get("start", "")
    event_start_time = _parse_event_time(start_time_str)

    # Insert in sorted order (earliest first for upcoming events)
    insert_pos = len(calendar_cache_order)
    for i, existing_id in enumerate(calendar_cache_order):
        existing_time = _parse_event_time(calendar_cache.get(existing_id, {}).get("start", ""))
        if event_start_time < existing_time:
            insert_pos = i
            break

    calendar_cache_order.insert(insert_pos, entry_id)


def clear_calendar_cache() -> None:
    """Clear the calendar cache both in memory and on disk."""
    global calendar_cache, calendar_cache_order

    # Clear in-memory cache
    calendar_cache.clear()
    calendar_cache_order.clear()

    # Clear disk cache
    try:
        cache_file = _get_calendar_cache_file()
        if os.path.exists(cache_file):
            os.remove(cache_file)
        logger.info("Calendar cache cleared")
    except Exception as e:
        logger.warning(f"Failed to clear calendar cache from disk: {e}")


def get_cache_size() -> int:
    """Get the current size of the calendar cache.

    Returns:
        int: Number of events in the cache
    """
    return len(calendar_cache)


def get_event_from_cache(event_identifier: Union[int, str]) -> Optional[Dict[str, Any]]:
    """Get a calendar event from cache by its cache number (1-based) or event ID.

    Args:
        event_identifier: Either the 1-based position of event in the cache (int)
                         or the event ID string (str)

    Returns:
        The event data dictionary, or None if not found

    Raises:
        ValueError: If event_number is out of range
    """
    global calendar_cache, calendar_cache_order

    # Handle event_id (string) case
    if isinstance(event_identifier, str):
        return calendar_cache.get(event_identifier)

    # Handle event_number (int) case
    event_number = event_identifier

    # Check if event_number is within valid range
    if event_number < 1 or event_number > len(calendar_cache_order):
        raise ValueError(
            f"Event number {event_number} is out of range. Available range: 1-{len(calendar_cache_order)}"
        )

    # Convert to 0-based index and get the event_id
    event_id = calendar_cache_order[event_number - 1]

    # Return the event data
    return calendar_cache.get(event_id)


def save_calendar_cache() -> None:
    """Save the calendar cache to disk."""
    global calendar_cache, calendar_cache_order

    if not calendar_cache:
        return

    try:
        _ensure_cache_dir_exists()
        cache_file = _get_calendar_cache_file()
        temp_file = cache_file + '.tmp'

        cache_data = {
            "cache": calendar_cache,
            "cache_order": calendar_cache_order,
            "timestamp": datetime.now().isoformat(),
        }

        with open(temp_file, "w", encoding="utf-8") as f:
            json.dump(cache_data, f, ensure_ascii=False, indent=2)

        # Atomic rename
        os.replace(temp_file, cache_file)
        logger.debug(f"Saved {len(calendar_cache)} calendar events to cache")

    except Exception as e:
        logger.warning(f"Failed to save calendar cache: {e}")


def load_calendar_cache() -> None:
    """Load the calendar cache from disk if it exists."""
    global calendar_cache, calendar_cache_order

    try:
        cache_file = _get_calendar_cache_file()
        if not os.path.exists(cache_file):
            return

        with open(cache_file, "r", encoding="utf-8") as f:
            cache_data = json.load(f)

        # Load the cache
        if isinstance(cache_data.get("cache"), dict):
            calendar_cache = cache_data["cache"]

            # Load cache order if available
            if isinstance(cache_data.get("cache_order"), list):
                calendar_cache_order = cache_data["cache_order"]
                # Ensure order list only contains keys that exist in cache
                calendar_cache_order = [id for id in calendar_cache_order if id in calendar_cache]
            else:
                calendar_cache_order = list(calendar_cache.keys())

            logger.info(f"Loaded {len(calendar_cache)} calendar events from persistent cache")
        else:
            calendar_cache = {}
            calendar_cache_order = []

    except Exception as e:
        logger.warning(f"Failed to load calendar cache: {e}")
        calendar_cache = {}
        calendar_cache_order = []


def get_event_entry_id(event_number: int) -> Optional[str]:
    """Get the entry ID for an event by its cache number.

    Args:
        event_number: The 1-based position of the event in the cache

    Returns:
        The entry ID string, or None if not found
    """
    if event_number < 1 or event_number > len(calendar_cache_order):
        return None
    return calendar_cache_order[event_number - 1]


# Load cache when module is imported
load_calendar_cache()
