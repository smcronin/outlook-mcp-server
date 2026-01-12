"""Email search tools for Outlook MCP Server."""

# Type imports
from typing import Any, Callable, Dict, Optional

# Local application imports
from ..backend import email_search
from ..backend.logging_config import get_logger
from ..backend.validation import (
    ValidationError,
    execute_cache_loading_operation,
    get_folder_path_safe,
    validate_days_parameter,
    validate_folder_name,
    validate_search_term
)

logger = get_logger(__name__)

# Import specific functions from the email_search module
list_recent_emails = email_search.list_recent_emails
search_email_by_subject = email_search.search_email_by_subject
search_email_by_sender = email_search.search_email_by_sender
search_email_by_recipient = email_search.search_email_by_recipient
search_email_by_body = email_search.search_email_by_body
global_search = email_search.global_search


def list_recent_emails_tool(days: int = 7, folder_name: Optional[str] = None) -> Dict[str, Any]:
    """Load emails into cache and return count message.

    Args:
        days: Days to look back (1-30, default:7, max:30)
        folder_name: Folder to search (default:Inbox, or use full path like "user@company.com/Inbox")

    Returns:
        dict: Response containing email count message:
        {
            "type": "text",
            "text": "Found X emails from last N days (max 30 days). Use 'view_email_cache_tool' to view them."
        }
        
    Note:
        For nested folders, use full path format: "user@company.com/Inbox/SubFolder"
        For top-level folders, you can use just the folder name or full path: "Inbox" or "user@company.com/Inbox"
    """
    def validate_params() -> Optional[str]:
        validate_days_parameter(days)
        return validate_folder_name(folder_name)
    
    validated_folder = validate_params()
    folder_path = get_folder_path_safe(validated_folder)
    
    return execute_cache_loading_operation(
        operation_func=list_recent_emails,
        operation_name="list_recent_emails_tool",
        message_suffix=" (max 30 days)",
        folder_name=folder_path,
        days=days
    )


def search_email_by_subject_tool(
    search_term: str, days: int = 7, folder_name: Optional[str] = None, match_all: bool = True
) -> Dict[str, Any]:
    """Search email subjects and load matching emails into cache.

    This function only searches the email subject field. It does not search in the email body,
    sender name, recipients, or other fields.

    Args:
        search_term: Plain text search term (colons are allowed as part of regular text)
        days: Number of days to look back (1-30, default: 7, max: 30)
        folder_name: Optional folder name to search (default: Inbox, or use full path like "user@company.com/Inbox/SubFolder")
        match_all: If True, requires ALL search terms to match (AND logic, default).
                  If False, matches ANY search term (OR logic)

    Returns:
        dict: Response containing email count message
        {
            "type": "text",
            "text": "Found X matching emails from last N days (max 30 days). Use 'view_email_cache_tool' to view them."
        }
        
    Note:
        For nested folders, use full path format: "user@company.com/Inbox/SubFolder"
        For top-level folders, you can use just the folder name or full path: "Inbox" or "user@company.com/Inbox"

    """
    def validate_params() -> Optional[str]:
        validate_search_term(search_term)
        validate_days_parameter(days)
        return validate_folder_name(folder_name)
    
    validated_folder = validate_params()
    
    return execute_cache_loading_operation(
        operation_func=search_email_by_subject,
        operation_name="search_email_by_subject_tool",
        message_suffix=f" from last {days} days (max 30 days)",
        search_term=search_term,
        days=days,
        folder_name=validated_folder,
        match_all=match_all
    )


def search_email_by_sender_name_tool(
    search_term: str, days: int = 7, folder_name: Optional[str] = None, match_all: bool = True
) -> Dict[str, Any]:
    """Search emails by sender name and load matching emails into cache.

    This function only searches the sender name field. It does not search in the email body,
    subject, recipients, or other fields.

    Search by name only, not email address.

    Args:
        search_term: Plain text search term for sender name (colons are allowed as part of regular text)
        days: Number of days to look back (1-30, default: 7, max: 30)
        folder_name: Optional folder name to search (default: Inbox, or use full path like "user@company.com/Inbox/SubFolder")
        match_all: If True, requires ALL search terms to match (AND logic, default).
                  If False, matches ANY search term (OR logic)

    Returns:
        dict: Response containing email count message
        {
            "type": "text",
            "text": "Found X matching emails from last N days (max 30 days). Use 'view_email_cache_tool' to view them."
        }
        
    Note:
        For nested folders, use full path format: "user@company.com/Inbox/SubFolder"
        For top-level folders, you can use just the folder name or full path: "Inbox" or "user@company.com/Inbox"

    """
    def validate_params() -> Optional[str]:
        validate_search_term(search_term)
        validate_days_parameter(days)
        return validate_folder_name(folder_name)
    
    validated_folder = validate_params()
    
    return execute_cache_loading_operation(
        operation_func=search_email_by_sender,
        operation_name="search_email_by_sender_name_tool",
        message_suffix=f" from last {days} days (max 30 days)",
        search_term=search_term,
        days=days,
        folder_name=validated_folder,
        match_all=match_all
    )


def search_email_by_recipient_name_tool(
    search_term: str, days: int = 7, folder_name: Optional[str] = None, match_all: bool = True
) -> Dict[str, Any]:
    """Search emails by recipient name and load matching emails into cache.

    This function only searches the recipient (To) field. It does not search in the email body,
    subject, sender, or other fields.

    Search by name only, not email address.

    Args:
        search_term: Plain text search term for recipient name (colons are allowed as part of regular text)
        days: Number of days to look back (1-30, default: 7, max: 30)
        folder_name: Optional folder name to search (default: Inbox, or use full path like "user@company.com/Inbox/SubFolder")
        match_all: If True, requires ALL search terms to match (AND logic, default).
                  If False, matches ANY search term (OR logic)

    Returns:
        dict: Response containing email count message
        {
            "type": "text",
            "text": "Found X matching emails from last N days (max 30 days). Use 'view_email_cache_tool' to view them."
        }
        
    Note:
        For nested folders, use full path format: "user@company.com/Inbox/SubFolder"
        For top-level folders, you can use just the folder name or full path: "Inbox" or "user@company.com/Inbox"

    """
    def validate_params() -> Optional[str]:
        validate_search_term(search_term)
        validate_days_parameter(days)
        return validate_folder_name(folder_name)
    
    validated_folder = validate_params()
    
    return execute_cache_loading_operation(
        operation_func=search_email_by_recipient,
        operation_name="search_email_by_recipient_name_tool",
        message_suffix=f" from last {days} days (max 30 days)",
        search_term=search_term,
        days=days,
        folder_name=validated_folder,
        match_all=match_all
    )


def search_email_by_body_tool(
    search_term: str, days: int = 7, folder_name: Optional[str] = None, match_all: bool = True
) -> Dict[str, Any]:
    """Search emails by body content and load matching emails into cache.

    This function searches the email body content. It does not search in the subject,
    sender name, recipients, or other fields.

    Note: Searching email body is slower than searching other fields as it requires
    loading the full content of each email.

    Args:
        search_term: Plain text search term (colons are allowed as part of regular text)
                    For exact phrase matching, enclose the term in quotes (e.g., "red hat partner day")
                    For word-based matching, use the term without quotes (e.g., red hat partner day)
        days: Number of days to look back (1-30, default: 7, max: 30)
        folder_name: Optional folder name to search (default: Inbox, or use full path like "user@company.com/Inbox/SubFolder")
        match_all: If True, requires ALL search terms to match (AND logic, default).
                  If False, matches ANY search term (OR logic)

    Returns:
        dict: Response containing email count message
        
    Note:
        For nested folders, use full path format: "user@company.com/Inbox/SubFolder"
        For top-level folders, you can use just the folder name or full path: "Inbox" or "user@company.com/Inbox"
        {
            "type": "text",
            "text": "Found X matching emails from last N days (max 30 days). Use 'view_email_cache_tool' to view them."
        }

    """
    def validate_params() -> Optional[str]:
        validate_search_term(search_term)
        validate_days_parameter(days)
        return validate_folder_name(folder_name)
    
    validated_folder = validate_params()
    
    return execute_cache_loading_operation(
        operation_func=search_email_by_body,
        operation_name="search_email_by_body_tool",
        message_suffix=f" from last {days} days (max 30 days)",
        search_term=search_term,
        days=days,
        folder_name=validated_folder,
        match_all=match_all
    )


def search_emails_global_tool(
    query: Optional[str] = None,
    scope: str = "all",
    subject_contains: Optional[str] = None,
    from_sender: Optional[str] = None,
    to_recipient: Optional[str] = None,
    has_attachments: Optional[bool] = None,
    date_from: Optional[str] = None,
    date_to: Optional[str] = None,
    is_unread: Optional[bool] = None,
    max_results: int = 500,
) -> Dict[str, Any]:
    """Search emails across all folders like Outlook's native search bar.

    This powerful search tool mimics Outlook's search bar functionality,
    allowing searches across all folders with rich filtering capabilities.
    Unlike other search tools, there is NO 30-day limit - you can search
    any date range.

    Args:
        query: Free-text search (searches subject and sender). Example: "patent"
        scope: Where to search:
               - "all": Search all folders (default, like Outlook search bar)
               - "inbox": Search inbox only
               - "sent_items": Search sent folder only
               - Or a specific folder path like "user@company.com/Inbox/Projects"
        subject_contains: Filter by subject containing this text
        from_sender: Filter by sender name (e.g., "Laxmi", "John Smith")
        to_recipient: Filter by recipient name
        has_attachments: True to find only emails WITH attachments,
                        False to find emails WITHOUT attachments
        date_from: Start date in YYYY-MM-DD format (e.g., "2024-01-01")
        date_to: End date in YYYY-MM-DD format (e.g., "2024-12-31")
        is_unread: True for unread only, False for read only
        max_results: Maximum emails to return (default: 500)

    Returns:
        dict: Response containing email count message
        {
            "type": "text",
            "text": "Found X emails (scope=all, from='Laxmi', has_attachments=True). Use 'view_email_cache_tool' to view them."
        }

    Examples:
        # Find all emails from Laxmi with attachments (no date limit!)
        search_emails_global_tool(from_sender="Laxmi", has_attachments=True)

        # Find emails about "Frix draft" from last year
        search_emails_global_tool(
            subject_contains="Frix draft",
            date_from="2024-01-01",
            date_to="2024-12-31"
        )

        # Find all unread emails with attachments
        search_emails_global_tool(has_attachments=True, is_unread=True)

        # Search everything containing "patent"
        search_emails_global_tool(query="patent", scope="all")

    Note:
        - This tool searches ALL folders by default (scope="all")
        - NO 30-day limit - search any date range with date_from/date_to
        - Uses Outlook's search index for fast results
        - Results are cached for viewing with view_email_cache_tool
    """
    # Validate that at least one search parameter is provided
    if not any([query, subject_contains, from_sender, to_recipient, has_attachments is not None, is_unread is not None]):
        if not date_from and not date_to:
            return {
                "type": "text",
                "text": "Please provide at least one search parameter: query, subject_contains, from_sender, to_recipient, has_attachments, is_unread, or a date range (date_from/date_to)."
            }

    logger.info(f"search_emails_global_tool called with scope={scope}, query={query}, from_sender={from_sender}, has_attachments={has_attachments}")

    try:
        emails, message = global_search(
            query=query,
            scope=scope,
            subject_contains=subject_contains,
            from_sender=from_sender,
            to_recipient=to_recipient,
            has_attachments=has_attachments,
            date_from=date_from,
            date_to=date_to,
            is_unread=is_unread,
            max_results=max_results,
        )

        if "view_email_cache_tool" not in message:
            message = message + ". Use 'view_email_cache_tool' to view them."

        return {"type": "text", "text": message}

    except Exception as e:
        logger.error(f"Error in search_emails_global_tool: {e}")
        import traceback
        traceback.print_exc()
        return {"type": "text", "text": f"Error searching emails: {str(e)}"}