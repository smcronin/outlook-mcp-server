"""Calendar operations for Outlook MCP Server.

This module provides calendar-related functionality including:
- Listing and retrieving calendar events
- Creating appointments and meetings
- Updating and deleting events
"""

from datetime import datetime, timedelta
import time as time_module
from typing import Any, Dict, List, Optional, Union

import pywintypes  # For proper Win32 COM datetime handling

from .calendar_shared import (
    add_event_to_cache,
    calendar_cache,
    calendar_cache_order,
    clear_calendar_cache,
    get_event_from_cache,
    get_event_entry_id,
    save_calendar_cache,
)
from .logging_config import get_logger
from .outlook_session.session_manager import OutlookSessionManager
from .utils import OutlookFolderType, safe_encode_text

logger = get_logger(__name__)

# Default calendar path - matches the email default for consistency
DEFAULT_CALENDAR = "scronin@ipcg.com/Calendar"

# Outlook constants for calendar operations
OL_APPOINTMENT_ITEM = 1  # olAppointmentItem
OL_MEETING_STATUS_NONMEETING = 0  # olNonMeeting (appointment, no attendees)
OL_MEETING_STATUS_MEETING = 1  # olMeeting (meeting with attendees)
OL_MEETING_STATUS_RECEIVED = 3  # olMeetingReceived
OL_MEETING_STATUS_CANCELED = 5  # olMeetingCanceled

# Busy status constants
OL_BUSY_STATUS_FREE = 0  # olFree
OL_BUSY_STATUS_TENTATIVE = 1  # olTentative
OL_BUSY_STATUS_BUSY = 2  # olBusy
OL_BUSY_STATUS_OUT_OF_OFFICE = 3  # olOutOfOffice

# Response status constants
OL_RESPONSE_NONE = 0  # olResponseNone
OL_RESPONSE_ORGANIZED = 1  # olResponseOrganized
OL_RESPONSE_TENTATIVE = 2  # olResponseTentative
OL_RESPONSE_ACCEPTED = 3  # olResponseAccepted
OL_RESPONSE_DECLINED = 4  # olResponseDeclined


def _parse_datetime(dt_string: str) -> datetime:
    """Parse a datetime string into a naive datetime object (local time).

    Supports formats:
    - ISO format: "2025-01-15T14:00:00"
    - Space-separated: "2025-01-15 14:00"
    - Date only: "2025-01-15" (defaults to midnight)

    All times are interpreted as LOCAL time, not UTC.
    If a timezone indicator is present (Z or +/-offset), it will be
    converted to local time.

    Args:
        dt_string: The datetime string to parse

    Returns:
        datetime: Naive datetime object in local time

    Raises:
        ValueError: If the string cannot be parsed
    """
    if not dt_string:
        raise ValueError("Datetime string cannot be empty")

    parsed_dt = None

    # Try ISO format first
    try:
        # Handle 'Z' suffix (UTC indicator)
        if dt_string.endswith('Z'):
            # Parse as UTC, then convert to local time
            parsed_dt = datetime.fromisoformat(dt_string.replace('Z', '+00:00'))
        else:
            parsed_dt = datetime.fromisoformat(dt_string)
    except ValueError:
        pass

    # Try space-separated format if ISO failed
    if parsed_dt is None:
        for fmt in ["%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"]:
            try:
                parsed_dt = datetime.strptime(dt_string, fmt)
                break
            except ValueError:
                continue

    if parsed_dt is None:
        raise ValueError(f"Cannot parse datetime string: {dt_string}")

    # If the datetime is timezone-aware, convert to local time and make naive
    if parsed_dt.tzinfo is not None:
        # Convert to local time
        local_dt = parsed_dt.astimezone()
        # Return as naive datetime (local time)
        return local_dt.replace(tzinfo=None)

    # Already naive - treat as local time
    return parsed_dt


def _format_datetime(dt: datetime) -> str:
    """Format a datetime object to a string.

    Args:
        dt: The datetime object to format

    Returns:
        str: Formatted datetime string
    """
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def _to_com_datetime(dt: datetime) -> pywintypes.Time:
    """Convert a Python datetime to a pywintypes.Time for COM interop.

    This ensures proper timezone handling when passing datetime to Outlook COM.
    The datetime is treated as local time.

    The pywintypes.Time conversion appears to add the UTC offset, so we
    compensate by subtracting it first.

    Args:
        dt: A naive datetime object (interpreted as local time)

    Returns:
        pywintypes.Time: COM-compatible datetime object
    """
    # Get the local timezone offset in seconds
    # time.timezone is seconds west of UTC (positive for US timezones)
    # time.altzone is used during DST
    local_time = time_module.localtime(dt.timestamp())
    if local_time.tm_isdst and time_module.daylight:
        utc_offset_seconds = time_module.altzone
    else:
        utc_offset_seconds = time_module.timezone

    # Subtract the offset to compensate for pywintypes adding it back
    # (timezone is positive for west of UTC, so we subtract to go "earlier")
    adjusted_dt = dt - timedelta(seconds=utc_offset_seconds)

    logger.debug(f"_to_com_datetime: input={dt}, offset={utc_offset_seconds}s, adjusted={adjusted_dt}")

    return pywintypes.Time(adjusted_dt.timetuple())


def _extract_event_data(appointment: Any) -> Dict[str, Any]:
    """Extract event data from an Outlook appointment item.

    Args:
        appointment: The Outlook AppointmentItem COM object

    Returns:
        dict: Dictionary containing event data
    """
    try:
        # Get basic properties
        entry_id = safe_encode_text(getattr(appointment, "EntryID", ""), "entry_id")
        subject = safe_encode_text(getattr(appointment, "Subject", ""), "subject")
        location = safe_encode_text(getattr(appointment, "Location", ""), "location")
        body = safe_encode_text(getattr(appointment, "Body", ""), "body")
        organizer = safe_encode_text(getattr(appointment, "Organizer", ""), "organizer")

        # Get datetime properties
        start = getattr(appointment, "Start", None)
        end = getattr(appointment, "End", None)
        duration = getattr(appointment, "Duration", 0)

        # Format datetimes
        start_str = _format_datetime(start) if start else ""
        end_str = _format_datetime(end) if end else ""

        # Get status properties
        all_day_event = getattr(appointment, "AllDayEvent", False)
        busy_status = getattr(appointment, "BusyStatus", OL_BUSY_STATUS_BUSY)
        meeting_status = getattr(appointment, "MeetingStatus", OL_MEETING_STATUS_NONMEETING)
        is_recurring = getattr(appointment, "IsRecurring", False)
        response_status = getattr(appointment, "ResponseStatus", OL_RESPONSE_NONE)

        # Get reminder properties
        reminder_set = getattr(appointment, "ReminderSet", False)
        reminder_minutes = getattr(appointment, "ReminderMinutesBeforeStart", 15)

        # Get attendee information
        required_attendees = safe_encode_text(
            getattr(appointment, "RequiredAttendees", ""), "required_attendees"
        )
        optional_attendees = safe_encode_text(
            getattr(appointment, "OptionalAttendees", ""), "optional_attendees"
        )

        # Get categories
        categories = safe_encode_text(getattr(appointment, "Categories", ""), "categories")

        # Determine event type
        is_meeting = meeting_status != OL_MEETING_STATUS_NONMEETING

        # Map busy status to readable string
        busy_status_map = {
            OL_BUSY_STATUS_FREE: "Free",
            OL_BUSY_STATUS_TENTATIVE: "Tentative",
            OL_BUSY_STATUS_BUSY: "Busy",
            OL_BUSY_STATUS_OUT_OF_OFFICE: "Out of Office",
        }
        busy_status_str = busy_status_map.get(busy_status, "Unknown")

        # Map response status to readable string
        response_status_map = {
            OL_RESPONSE_NONE: "None",
            OL_RESPONSE_ORGANIZED: "Organizer",
            OL_RESPONSE_TENTATIVE: "Tentative",
            OL_RESPONSE_ACCEPTED: "Accepted",
            OL_RESPONSE_DECLINED: "Declined",
        }
        response_status_str = response_status_map.get(response_status, "Unknown")

        return {
            "id": entry_id,
            "subject": subject,
            "location": location,
            "body": body,
            "organizer": organizer,
            "start": start_str,
            "end": end_str,
            "duration": duration,
            "all_day_event": all_day_event,
            "busy_status": busy_status_str,
            "is_meeting": is_meeting,
            "is_recurring": is_recurring,
            "response_status": response_status_str,
            "reminder_set": reminder_set,
            "reminder_minutes": reminder_minutes,
            "required_attendees": required_attendees,
            "optional_attendees": optional_attendees,
            "categories": categories,
        }
    except Exception as e:
        logger.error(f"Error extracting event data: {e}")
        return {
            "id": "",
            "subject": "Error extracting event",
            "error": str(e),
        }


def list_calendar_events(
    days: int = 7,
    max_events: int = 50,
    include_past: bool = False,
) -> str:
    """Load calendar events into cache and return count message.

    Args:
        days: Number of days to look ahead (default: 7)
        max_events: Maximum number of events to load (default: 50)
        include_past: If True, include past events from today (default: False)

    Returns:
        str: Message indicating how many events were found
    """
    # Validate parameters
    if days < 1:
        days = 1
    if days > 365:
        days = 365
    if max_events < 1:
        max_events = 1
    if max_events > 500:
        max_events = 500

    # Clear existing cache
    clear_calendar_cache()

    with OutlookSessionManager() as session:
        try:
            # Get the calendar folder for the specific account
            calendar = session.get_folder(DEFAULT_CALENDAR)
            if not calendar:
                return f"Error: Calendar folder '{DEFAULT_CALENDAR}' not found"
            items = calendar.Items

            # Set up date range
            now = datetime.now()
            if include_past:
                start_date = now.replace(hour=0, minute=0, second=0, microsecond=0)
            else:
                start_date = now
            end_date = now + timedelta(days=days)

            # Format dates for Outlook restriction
            start_str = start_date.strftime("%m/%d/%Y %H:%M")
            end_str = end_date.strftime("%m/%d/%Y %H:%M")

            # Sort and include recurrences
            items.Sort("[Start]")
            items.IncludeRecurrences = True

            # Apply date restriction
            restriction = f"[Start] >= '{start_str}' AND [Start] <= '{end_str}'"
            restricted_items = items.Restrict(restriction)

            # Process events
            count = 0
            for item in restricted_items:
                if count >= max_events:
                    break

                try:
                    event_data = _extract_event_data(item)
                    if event_data.get("id"):
                        add_event_to_cache(event_data["id"], event_data)
                        count += 1
                except Exception as e:
                    logger.warning(f"Error processing calendar item: {e}")
                    continue

            # Save cache to disk
            save_calendar_cache()

            logger.info(f"Loaded {count} calendar events into cache")
            return f"Found {count} calendar events in the next {days} days. Use 'view_calendar_cache_tool' to view them."

        except Exception as e:
            logger.error(f"Error listing calendar events: {e}")
            return f"Error listing calendar events: {str(e)}"


def get_calendar_event_by_number(event_number: int, mode: str = "basic") -> Dict[str, Any]:
    """Get detailed information about a calendar event by its cache number.

    Args:
        event_number: The 1-based position of the event in the cache
        mode: Retrieval mode - "basic" or "enhanced" (default: "basic")

    Returns:
        dict: Event details

    Raises:
        ValueError: If event_number is invalid or cache is empty
    """
    if not calendar_cache_order:
        raise ValueError("No calendar events loaded. Use list_calendar_events_tool first.")

    if event_number < 1 or event_number > len(calendar_cache_order):
        raise ValueError(
            f"Event number {event_number} is out of range. "
            f"Available range: 1-{len(calendar_cache_order)}"
        )

    event_data = get_event_from_cache(event_number)
    if not event_data:
        raise ValueError(f"Event #{event_number} not found in cache")

    if mode == "enhanced":
        # For enhanced mode, fetch fresh data from Outlook
        entry_id = event_data.get("id")
        if entry_id:
            with OutlookSessionManager() as session:
                try:
                    item = session.namespace.GetItemFromID(entry_id)
                    if item:
                        event_data = _extract_event_data(item)
                except Exception as e:
                    logger.warning(f"Error fetching enhanced event data: {e}")

    return event_data


def create_appointment(
    subject: str,
    start: str,
    duration: int = 30,
    location: Optional[str] = None,
    body: Optional[str] = None,
    all_day_event: bool = False,
    reminder_minutes: int = 15,
    busy_status: str = "Busy",
    categories: Optional[str] = None,
    account: Optional[str] = None,
) -> str:
    """Create a new appointment (no attendees).

    Args:
        subject: The appointment subject/title
        start: Start datetime string (ISO format or "YYYY-MM-DD HH:MM")
        duration: Duration in minutes (default: 30)
        location: Optional location string
        body: Optional description/notes
        all_day_event: If True, creates an all-day event (default: False)
        reminder_minutes: Minutes before start to show reminder (default: 15)
        busy_status: Show as status - "Free", "Tentative", "Busy", "OutOfOffice" (default: "Busy")
        categories: Optional comma-separated categories
        account: Optional email account to create the appointment in (e.g., "scronin@ipcg.com")
                 If not specified, uses DEFAULT_CALENDAR account

    Returns:
        str: Success or error message
    """
    if not subject or not subject.strip():
        raise ValueError("Subject cannot be empty")

    try:
        start_dt = _parse_datetime(start)
    except ValueError as e:
        raise ValueError(f"Invalid start datetime: {e}")

    # Map busy status string to constant
    busy_status_map = {
        "free": OL_BUSY_STATUS_FREE,
        "tentative": OL_BUSY_STATUS_TENTATIVE,
        "busy": OL_BUSY_STATUS_BUSY,
        "outofoffice": OL_BUSY_STATUS_OUT_OF_OFFICE,
        "out of office": OL_BUSY_STATUS_OUT_OF_OFFICE,
    }
    busy_status_value = busy_status_map.get(busy_status.lower(), OL_BUSY_STATUS_BUSY)

    # Determine calendar path
    if account:
        calendar_path = f"{account}/Calendar"
    else:
        calendar_path = DEFAULT_CALENDAR

    with OutlookSessionManager() as session:
        try:
            # Get the calendar folder for the specific account
            calendar_folder = session.get_folder(calendar_path)
            if not calendar_folder:
                return f"Error: Calendar folder '{calendar_path}' not found"

            logger.info(f"Creating appointment in calendar: {calendar_path}")

            # Create new appointment in the specific calendar folder
            # Using Items.Add() to create directly in the target folder
            appointment = calendar_folder.Items.Add(OL_APPOINTMENT_ITEM)

            # Set basic properties
            appointment.Subject = safe_encode_text(subject, "subject")
            # Use pywintypes.Time for proper COM datetime handling (local time)
            appointment.Start = _to_com_datetime(start_dt)

            if all_day_event:
                appointment.AllDayEvent = True
            else:
                appointment.Duration = duration

            if location:
                appointment.Location = safe_encode_text(location, "location")

            if body:
                appointment.Body = safe_encode_text(body, "body")

            # Set status properties
            appointment.MeetingStatus = OL_MEETING_STATUS_NONMEETING
            appointment.BusyStatus = busy_status_value

            # Set reminder
            if reminder_minutes > 0:
                appointment.ReminderSet = True
                appointment.ReminderMinutesBeforeStart = reminder_minutes
            else:
                appointment.ReminderSet = False

            # Set categories
            if categories:
                appointment.Categories = safe_encode_text(categories, "categories")

            # Save the appointment to the calendar folder
            appointment.Save()

            # Verify the appointment was created in the correct folder by checking its parent
            try:
                parent_folder = appointment.Parent
                parent_name = parent_folder.Name if parent_folder else "Unknown"
                # Get the account/store name
                store_name = parent_folder.Store.DisplayName if hasattr(parent_folder, 'Store') and parent_folder.Store else "Unknown"
                logger.info(f"Appointment created in folder: {parent_name} (Store: {store_name})")

                # If created in wrong folder, move it to the correct one
                if parent_folder and parent_folder.EntryID != calendar_folder.EntryID:
                    logger.warning(f"Appointment created in wrong folder, moving to {calendar_path}")
                    appointment.Move(calendar_folder)
                    logger.info(f"Appointment moved to correct folder: {calendar_path}")
            except Exception as verify_error:
                logger.warning(f"Could not verify appointment folder: {verify_error}")

            logger.info(f"Created appointment: {subject} at {start_dt}")
            return f"Appointment created successfully: {subject} at {start} (Calendar: {calendar_path})"

        except Exception as e:
            logger.error(f"Error creating appointment: {e}")
            return f"Error creating appointment: {str(e)}"


def create_meeting(
    subject: str,
    start: str,
    duration: int = 30,
    attendees: Union[str, List[str]] = None,
    optional_attendees: Union[str, List[str]] = None,
    location: Optional[str] = None,
    body: Optional[str] = None,
    reminder_minutes: int = 15,
    busy_status: str = "Busy",
    categories: Optional[str] = None,
    send_invites: bool = True,
    account: Optional[str] = None,
) -> str:
    """Create a new meeting with attendees.

    Args:
        subject: The meeting subject/title
        start: Start datetime string (ISO format or "YYYY-MM-DD HH:MM")
        duration: Duration in minutes (default: 30)
        attendees: Required attendees - single email, semicolon-separated string, or list
        optional_attendees: Optional attendees - same formats as attendees
        location: Optional location string
        body: Optional description/notes
        reminder_minutes: Minutes before start to show reminder (default: 15)
        busy_status: Show as status - "Free", "Tentative", "Busy", "OutOfOffice" (default: "Busy")
        categories: Optional comma-separated categories
        send_invites: If True, send meeting invites immediately (default: True)
        account: Optional email account to create the meeting in (e.g., "scronin@ipcg.com")
                 If not specified, uses DEFAULT_CALENDAR account

    Returns:
        str: Success or error message
    """
    if not subject or not subject.strip():
        raise ValueError("Subject cannot be empty")

    if not attendees:
        raise ValueError("At least one attendee is required for a meeting")

    try:
        start_dt = _parse_datetime(start)
    except ValueError as e:
        raise ValueError(f"Invalid start datetime: {e}")

    # Parse attendees
    def parse_attendees(att: Union[str, List[str], None]) -> List[str]:
        if not att:
            return []
        if isinstance(att, list):
            return [a.strip() for a in att if a.strip()]
        return [a.strip() for a in att.split(";") if a.strip()]

    required_list = parse_attendees(attendees)
    optional_list = parse_attendees(optional_attendees)

    if not required_list:
        raise ValueError("At least one attendee is required for a meeting")

    # Map busy status string to constant
    busy_status_map = {
        "free": OL_BUSY_STATUS_FREE,
        "tentative": OL_BUSY_STATUS_TENTATIVE,
        "busy": OL_BUSY_STATUS_BUSY,
        "outofoffice": OL_BUSY_STATUS_OUT_OF_OFFICE,
        "out of office": OL_BUSY_STATUS_OUT_OF_OFFICE,
    }
    busy_status_value = busy_status_map.get(busy_status.lower(), OL_BUSY_STATUS_BUSY)

    # Determine calendar path
    if account:
        calendar_path = f"{account}/Calendar"
    else:
        calendar_path = DEFAULT_CALENDAR

    with OutlookSessionManager() as session:
        try:
            # Get the calendar folder for the specific account
            calendar_folder = session.get_folder(calendar_path)
            if not calendar_folder:
                return f"Error: Calendar folder '{calendar_path}' not found"

            logger.info(f"Creating meeting in calendar: {calendar_path}")

            # Create new meeting in the specific calendar folder
            appointment = calendar_folder.Items.Add(OL_APPOINTMENT_ITEM)

            # Set basic properties
            appointment.Subject = safe_encode_text(subject, "subject")
            # Use pywintypes.Time for proper COM datetime handling (local time)
            appointment.Start = _to_com_datetime(start_dt)
            appointment.Duration = duration

            if location:
                appointment.Location = safe_encode_text(location, "location")

            if body:
                appointment.Body = safe_encode_text(body, "body")

            # Set as meeting (not appointment)
            appointment.MeetingStatus = OL_MEETING_STATUS_MEETING

            # Add required attendees
            for attendee in required_list:
                recipient = appointment.Recipients.Add(attendee)
                recipient.Type = 1  # olRequired

            # Add optional attendees
            for attendee in optional_list:
                recipient = appointment.Recipients.Add(attendee)
                recipient.Type = 2  # olOptional

            # Resolve names
            appointment.Recipients.ResolveAll()

            # Set status properties
            appointment.BusyStatus = busy_status_value
            appointment.ResponseRequested = True

            # Set reminder
            if reminder_minutes > 0:
                appointment.ReminderSet = True
                appointment.ReminderMinutesBeforeStart = reminder_minutes
            else:
                appointment.ReminderSet = False

            # Set categories
            if categories:
                appointment.Categories = safe_encode_text(categories, "categories")

            # Save and optionally send
            if send_invites:
                appointment.Send()
                action = "sent"
            else:
                appointment.Save()
                action = "saved (invites not sent)"

                # Verify and move if needed (only for saved, not sent meetings)
                try:
                    parent_folder = appointment.Parent
                    if parent_folder and parent_folder.EntryID != calendar_folder.EntryID:
                        logger.warning(f"Meeting created in wrong folder, moving to {calendar_path}")
                        appointment.Move(calendar_folder)
                        logger.info(f"Meeting moved to correct folder: {calendar_path}")
                except Exception as verify_error:
                    logger.warning(f"Could not verify meeting folder: {verify_error}")

            attendee_count = len(required_list) + len(optional_list)
            logger.info(f"Created meeting: {subject} at {start_dt} with {attendee_count} attendees")
            return f"Meeting {action} successfully: {subject} at {start} with {attendee_count} attendee(s) (Calendar: {calendar_path})"

        except Exception as e:
            logger.error(f"Error creating meeting: {e}")
            return f"Error creating meeting: {str(e)}"


def update_calendar_event(
    event_number: int,
    subject: Optional[str] = None,
    start: Optional[str] = None,
    duration: Optional[int] = None,
    location: Optional[str] = None,
    body: Optional[str] = None,
    reminder_minutes: Optional[int] = None,
    busy_status: Optional[str] = None,
    categories: Optional[str] = None,
) -> str:
    """Update an existing calendar event.

    Args:
        event_number: The 1-based position of the event in the cache
        subject: New subject (optional)
        start: New start datetime (optional)
        duration: New duration in minutes (optional)
        location: New location (optional)
        body: New description (optional)
        reminder_minutes: New reminder time (optional)
        busy_status: New busy status (optional)
        categories: New categories (optional)

    Returns:
        str: Success or error message
    """
    if not calendar_cache_order:
        raise ValueError("No calendar events loaded. Use list_calendar_events_tool first.")

    if event_number < 1 or event_number > len(calendar_cache_order):
        raise ValueError(
            f"Event number {event_number} is out of range. "
            f"Available range: 1-{len(calendar_cache_order)}"
        )

    entry_id = get_event_entry_id(event_number)
    if not entry_id:
        raise ValueError(f"Event #{event_number} not found in cache")

    with OutlookSessionManager() as session:
        try:
            # Get the appointment from Outlook
            appointment = session.namespace.GetItemFromID(entry_id)
            if not appointment:
                raise ValueError(f"Event #{event_number} not found in Outlook")

            changes = []

            # Update properties if provided
            if subject is not None:
                appointment.Subject = safe_encode_text(subject, "subject")
                changes.append("subject")

            if start is not None:
                try:
                    start_dt = _parse_datetime(start)
                    # Use pywintypes.Time for proper COM datetime handling (local time)
                    appointment.Start = _to_com_datetime(start_dt)
                    changes.append("start time")
                except ValueError as e:
                    raise ValueError(f"Invalid start datetime: {e}")

            if duration is not None:
                appointment.Duration = duration
                changes.append("duration")

            if location is not None:
                appointment.Location = safe_encode_text(location, "location")
                changes.append("location")

            if body is not None:
                appointment.Body = safe_encode_text(body, "body")
                changes.append("body")

            if reminder_minutes is not None:
                if reminder_minutes > 0:
                    appointment.ReminderSet = True
                    appointment.ReminderMinutesBeforeStart = reminder_minutes
                else:
                    appointment.ReminderSet = False
                changes.append("reminder")

            if busy_status is not None:
                busy_status_map = {
                    "free": OL_BUSY_STATUS_FREE,
                    "tentative": OL_BUSY_STATUS_TENTATIVE,
                    "busy": OL_BUSY_STATUS_BUSY,
                    "outofoffice": OL_BUSY_STATUS_OUT_OF_OFFICE,
                    "out of office": OL_BUSY_STATUS_OUT_OF_OFFICE,
                }
                appointment.BusyStatus = busy_status_map.get(
                    busy_status.lower(), OL_BUSY_STATUS_BUSY
                )
                changes.append("busy status")

            if categories is not None:
                appointment.Categories = safe_encode_text(categories, "categories")
                changes.append("categories")

            if not changes:
                return "No changes specified"

            # Save the appointment
            appointment.Save()

            # Update the cache
            event_data = _extract_event_data(appointment)
            if event_data.get("id"):
                add_event_to_cache(event_data["id"], event_data)
                save_calendar_cache()

            logger.info(f"Updated event #{event_number}: {', '.join(changes)}")
            return f"Event #{event_number} updated successfully. Changed: {', '.join(changes)}"

        except Exception as e:
            logger.error(f"Error updating event: {e}")
            return f"Error updating event: {str(e)}"


def delete_calendar_event(event_number: int) -> str:
    """Delete a calendar event.

    Args:
        event_number: The 1-based position of the event in the cache

    Returns:
        str: Success or error message
    """
    if not calendar_cache_order:
        raise ValueError("No calendar events loaded. Use list_calendar_events_tool first.")

    if event_number < 1 or event_number > len(calendar_cache_order):
        raise ValueError(
            f"Event number {event_number} is out of range. "
            f"Available range: 1-{len(calendar_cache_order)}"
        )

    entry_id = get_event_entry_id(event_number)
    if not entry_id:
        raise ValueError(f"Event #{event_number} not found in cache")

    # Get subject for confirmation message
    event_data = get_event_from_cache(event_number)
    subject = event_data.get("subject", "Unknown") if event_data else "Unknown"

    with OutlookSessionManager() as session:
        try:
            # Get the appointment from Outlook
            appointment = session.namespace.GetItemFromID(entry_id)
            if not appointment:
                raise ValueError(f"Event #{event_number} not found in Outlook")

            # Delete the appointment
            appointment.Delete()

            # Clear cache since order changed
            clear_calendar_cache()

            logger.info(f"Deleted event #{event_number}: {subject}")
            return f"Event deleted successfully: {subject}"

        except Exception as e:
            logger.error(f"Error deleting event: {e}")
            return f"Error deleting event: {str(e)}"
