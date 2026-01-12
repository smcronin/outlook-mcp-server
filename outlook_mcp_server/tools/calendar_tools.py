"""Calendar tools for Outlook MCP Server.

This module provides MCP tool wrappers for calendar operations.
"""

from typing import Any, Dict, Optional

from ..backend.calendar_operations import (
    create_appointment,
    create_meeting,
    delete_calendar_event,
    get_calendar_event_by_number,
    list_calendar_events,
    update_calendar_event,
)
from ..backend.calendar_shared import (
    calendar_cache,
    calendar_cache_order,
    clear_calendar_cache,
    get_event_from_cache,
)
from ..backend.validation import ValidationError


def list_calendar_events_tool(
    days: int = 7,
    max_events: int = 50,
    include_past: bool = False,
) -> Dict[str, Any]:
    """Load calendar events into cache and return count message.

    Args:
        days: Number of days to look ahead (1-365, default: 7)
        max_events: Maximum number of events to load (1-500, default: 50)
        include_past: Include past events from today (default: False)

    Returns:
        dict: Response containing event count message
        {
            "type": "text",
            "text": "Found X calendar events in the next N days. Use 'view_calendar_cache_tool' to view them."
        }
    """
    if not isinstance(days, int) or days < 1:
        raise ValidationError("Days must be a positive integer")
    if not isinstance(max_events, int) or max_events < 1:
        raise ValidationError("Max events must be a positive integer")

    try:
        result = list_calendar_events(days, max_events, include_past)
        return {"type": "text", "text": result}
    except Exception as e:
        return {"type": "text", "text": f"Error listing calendar events: {str(e)}"}


def view_calendar_cache_tool(page: int = 1) -> Dict[str, Any]:
    """View comprehensive information of cached calendar events (5 events per page).
    Shows Subject, Location, Start, End, Duration, and Status.

    Args:
        page: Page number to view (1-based, each page contains 5 events)

    Returns:
        dict: Response containing event previews in JSON format
        {
            "type": "json",
            "data": {
                "page": 1,
                "total_pages": 5,
                "total_events": 23,
                "events": [
                    {
                        "number": 1,
                        "subject": "Team Meeting",
                        "location": "Conference Room A",
                        "start": "2025-01-15 14:00:00",
                        "end": "2025-01-15 15:00:00",
                        "duration": 60,
                        "is_meeting": true,
                        "busy_status": "Busy"
                    }
                ]
            }
        }
    """
    if not isinstance(page, int) or page < 1:
        raise ValidationError("Page must be a positive integer")

    try:
        # Check if cache is empty
        if not calendar_cache_order:
            return {
                "type": "json",
                "data": {
                    "page": 0,
                    "total_pages": 0,
                    "total_events": 0,
                    "events": [],
                    "message": "No calendar events loaded. Use list_calendar_events_tool first.",
                },
            }

        # Calculate pagination
        per_page = 5
        total_events = len(calendar_cache_order)
        total_pages = (total_events + per_page - 1) // per_page

        if page > total_pages:
            page = total_pages

        # Get events for this page
        start_idx = (page - 1) * per_page
        end_idx = min(start_idx + per_page, total_events)

        events = []
        for i in range(start_idx, end_idx):
            event_id = calendar_cache_order[i]
            event_data = calendar_cache.get(event_id, {})

            events.append({
                "number": i + 1,
                "subject": event_data.get("subject", "No Subject"),
                "location": event_data.get("location", ""),
                "start": event_data.get("start", ""),
                "end": event_data.get("end", ""),
                "duration": event_data.get("duration", 0),
                "is_meeting": event_data.get("is_meeting", False),
                "busy_status": event_data.get("busy_status", ""),
                "is_recurring": event_data.get("is_recurring", False),
            })

        return {
            "type": "json",
            "data": {
                "page": page,
                "total_pages": total_pages,
                "total_events": total_events,
                "events": events,
            },
        }

    except Exception as e:
        return {"type": "text", "text": f"Error viewing calendar cache: {str(e)}"}


def get_calendar_event_by_number_tool(
    event_number: int,
    mode: str = "basic",
) -> Dict[str, Any]:
    """Get detailed information about a calendar event by cache number.

    Args:
        event_number: Position in cache (1-based)
        mode: "basic" (cached data) or "enhanced" (fetch fresh from Outlook)

    Returns:
        dict: Response containing event details
        {
            "type": "json",
            "data": {
                "subject": "Team Meeting",
                "location": "Conference Room A",
                "body": "Weekly sync meeting",
                "organizer": "John Smith",
                "start": "2025-01-15 14:00:00",
                "end": "2025-01-15 15:00:00",
                "duration": 60,
                "all_day_event": false,
                "is_meeting": true,
                "required_attendees": "jane@example.com; bob@example.com",
                "optional_attendees": "",
                "busy_status": "Busy",
                "response_status": "Accepted",
                "is_recurring": false,
                "reminder_set": true,
                "reminder_minutes": 15,
                "categories": "Work"
            }
        }
    """
    if not isinstance(event_number, int) or event_number < 1:
        raise ValidationError("Event number must be a positive integer")
    if mode not in ["basic", "enhanced"]:
        raise ValidationError("Mode must be 'basic' or 'enhanced'")

    try:
        event_data = get_calendar_event_by_number(event_number, mode)
        return {"type": "json", "data": event_data}
    except ValueError as e:
        return {"type": "text", "text": str(e)}
    except Exception as e:
        return {"type": "text", "text": f"Error getting calendar event: {str(e)}"}


def create_appointment_tool(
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
) -> Dict[str, Any]:
    """Create a new appointment (no attendees).

    Args:
        subject: The appointment subject/title
        start: Start datetime (ISO format "2025-01-15T14:00" or "2025-01-15 14:00")
        duration: Duration in minutes (default: 30)
        location: Optional location string
        body: Optional description/notes
        all_day_event: If True, creates an all-day event (default: False)
        reminder_minutes: Minutes before start to show reminder (default: 15, 0 to disable)
        busy_status: Show as status - "Free", "Tentative", "Busy", "OutOfOffice" (default: "Busy")
        categories: Optional comma-separated categories
        account: Optional email account to create the appointment in (e.g., "scronin@ipcg.com").
                 If not specified, uses the default calendar (scronin@ipcg.com).

    Returns:
        dict: Response containing confirmation message
        {
            "type": "text",
            "text": "Appointment created successfully: Meeting at 2:00 PM"
        }
    """
    if not subject or not isinstance(subject, str):
        raise ValidationError("Subject must be a non-empty string")
    if not start or not isinstance(start, str):
        raise ValidationError("Start datetime must be a non-empty string")
    if not isinstance(duration, int) or duration < 1:
        raise ValidationError("Duration must be a positive integer")

    try:
        result = create_appointment(
            subject=subject,
            start=start,
            duration=duration,
            location=location,
            body=body,
            all_day_event=all_day_event,
            reminder_minutes=reminder_minutes,
            busy_status=busy_status,
            categories=categories,
            account=account,
        )
        return {"type": "text", "text": result}
    except ValueError as e:
        return {"type": "text", "text": f"Validation error: {str(e)}"}
    except Exception as e:
        return {"type": "text", "text": f"Error creating appointment: {str(e)}"}


def create_meeting_tool(
    subject: str,
    start: str,
    attendees: str,
    duration: int = 30,
    optional_attendees: Optional[str] = None,
    location: Optional[str] = None,
    body: Optional[str] = None,
    reminder_minutes: int = 15,
    busy_status: str = "Busy",
    categories: Optional[str] = None,
    send_invites: bool = True,
    account: Optional[str] = None,
) -> Dict[str, Any]:
    """Create a new meeting with attendees.

    Args:
        subject: The meeting subject/title
        start: Start datetime (ISO format "2025-01-15T14:00" or "2025-01-15 14:00")
        attendees: Required attendees (semicolon-separated email addresses)
        duration: Duration in minutes (default: 30)
        optional_attendees: Optional attendees (semicolon-separated email addresses)
        location: Optional location string
        body: Optional description/notes
        reminder_minutes: Minutes before start to show reminder (default: 15, 0 to disable)
        busy_status: Show as status - "Free", "Tentative", "Busy", "OutOfOffice" (default: "Busy")
        categories: Optional comma-separated categories
        send_invites: If True, send meeting invites immediately (default: True)
        account: Optional email account to create the meeting in (e.g., "scronin@ipcg.com").
                 If not specified, uses the default calendar (scronin@ipcg.com).

    Returns:
        dict: Response containing confirmation message
        {
            "type": "text",
            "text": "Meeting sent successfully: Team Meeting at 2:00 PM with 3 attendee(s)"
        }
    """
    if not subject or not isinstance(subject, str):
        raise ValidationError("Subject must be a non-empty string")
    if not start or not isinstance(start, str):
        raise ValidationError("Start datetime must be a non-empty string")
    if not attendees or not isinstance(attendees, str):
        raise ValidationError("Attendees must be a non-empty string")
    if not isinstance(duration, int) or duration < 1:
        raise ValidationError("Duration must be a positive integer")

    try:
        result = create_meeting(
            subject=subject,
            start=start,
            duration=duration,
            attendees=attendees,
            optional_attendees=optional_attendees,
            location=location,
            body=body,
            reminder_minutes=reminder_minutes,
            busy_status=busy_status,
            categories=categories,
            send_invites=send_invites,
            account=account,
        )
        return {"type": "text", "text": result}
    except ValueError as e:
        return {"type": "text", "text": f"Validation error: {str(e)}"}
    except Exception as e:
        return {"type": "text", "text": f"Error creating meeting: {str(e)}"}


def update_calendar_event_tool(
    event_number: int,
    subject: Optional[str] = None,
    start: Optional[str] = None,
    duration: Optional[int] = None,
    location: Optional[str] = None,
    body: Optional[str] = None,
    reminder_minutes: Optional[int] = None,
    busy_status: Optional[str] = None,
    categories: Optional[str] = None,
) -> Dict[str, Any]:
    """Update an existing calendar event.

    Args:
        event_number: The number of the event in the cache to update (1-based)
        subject: New subject (optional)
        start: New start datetime (optional)
        duration: New duration in minutes (optional)
        location: New location (optional, use empty string to clear)
        body: New description (optional, use empty string to clear)
        reminder_minutes: New reminder time (optional, 0 to disable)
        busy_status: New busy status (optional)
        categories: New categories (optional, use empty string to clear)

    Returns:
        dict: Response containing confirmation message
        {
            "type": "text",
            "text": "Event #1 updated successfully. Changed: subject, location"
        }

    Note:
        Requires events to be loaded first via list_calendar_events_tool.
        Only specify parameters you want to change.
    """
    if not isinstance(event_number, int) or event_number < 1:
        raise ValidationError("Event number must be a positive integer")

    try:
        result = update_calendar_event(
            event_number=event_number,
            subject=subject,
            start=start,
            duration=duration,
            location=location,
            body=body,
            reminder_minutes=reminder_minutes,
            busy_status=busy_status,
            categories=categories,
        )
        return {"type": "text", "text": result}
    except ValueError as e:
        return {"type": "text", "text": str(e)}
    except Exception as e:
        return {"type": "text", "text": f"Error updating event: {str(e)}"}


def delete_calendar_event_tool(event_number: int) -> Dict[str, Any]:
    """Delete a calendar event.

    Args:
        event_number: The number of the event in the cache to delete (1-based)

    Returns:
        dict: Response containing confirmation message
        {
            "type": "text",
            "text": "Event deleted successfully: Team Meeting"
        }

    Note:
        Requires events to be loaded first via list_calendar_events_tool.
        The event will be permanently deleted from Outlook Calendar.
        After deletion, the cache is cleared and you need to reload events.
    """
    if not isinstance(event_number, int) or event_number < 1:
        raise ValidationError("Event number must be a positive integer")

    try:
        result = delete_calendar_event(event_number)
        return {"type": "text", "text": result}
    except ValueError as e:
        return {"type": "text", "text": str(e)}
    except Exception as e:
        return {"type": "text", "text": f"Error deleting event: {str(e)}"}


def clear_calendar_cache_tool() -> Dict[str, Any]:
    """Clear the calendar cache both in memory and on disk.

    This tool removes all cached calendar events from memory and deletes the
    persistent cache file from disk. Use this when you want to free up memory
    or ensure fresh data is loaded from Outlook.

    Returns:
        dict: Response containing confirmation message
        {
            "type": "text",
            "text": "Calendar cache cleared successfully"
        }
    """
    try:
        clear_calendar_cache()
        return {"type": "text", "text": "Calendar cache cleared successfully"}
    except Exception as e:
        return {"type": "text", "text": f"Error clearing calendar cache: {str(e)}"}
