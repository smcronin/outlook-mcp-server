"""
Global search functionality for email operations.

This module provides a global search function that searches across all folders
using Outlook's AdvancedSearch with DASL queries, similar to Outlook's native
search bar functionality.
"""

# Standard library imports
import time
from datetime import datetime, timedelta, timezone
from typing import Any, Dict, List, Optional, Tuple

# Local application imports
from ..logging_config import get_logger
from ..outlook_session.session_manager import OutlookSessionManager
from ..shared import add_email_to_cache, clear_email_cache
from ..validation import BatchProcessing
from .search_common import (
    extract_email_info,
    clear_com_attribute_cache,
    unified_cache_load_workflow
)

logger = get_logger(__name__)


def build_dasl_query(
    query: Optional[str] = None,
    subject_contains: Optional[str] = None,
    from_sender: Optional[str] = None,
    to_recipient: Optional[str] = None,
    has_attachments: Optional[bool] = None,
    date_from: Optional[str] = None,
    date_to: Optional[str] = None,
    is_unread: Optional[bool] = None,
) -> str:
    """
    Build a DASL query string for Outlook search.

    DASL (DAV Searching and Locating) queries allow powerful filtering using
    Outlook's search index, similar to the native search bar.

    Args:
        query: Free-text search term (searches subject, sender, body)
        subject_contains: Search term for subject field only
        from_sender: Search term for sender name
        to_recipient: Search term for recipient name
        has_attachments: Filter for emails with attachments
        date_from: Start date in YYYY-MM-DD format
        date_to: End date in YYYY-MM-DD format
        is_unread: Filter for unread emails

    Returns:
        DASL query string for Outlook Restrict/AdvancedSearch
    """
    conditions = []

    # Helper function to escape single quotes in search terms
    def escape_term(term: str) -> str:
        return term.replace("'", "''")

    # Free-text query (searches across multiple fields)
    if query:
        escaped_query = escape_term(query)
        # Search in subject, sender name, and body using OR logic
        query_conditions = [
            f"urn:schemas:httpmail:subject LIKE '%{escaped_query}%'",
            f"urn:schemas:httpmail:fromname LIKE '%{escaped_query}%'",
        ]
        conditions.append(f"({' OR '.join(query_conditions)})")

    # Subject filter
    if subject_contains:
        escaped_subject = escape_term(subject_contains)
        conditions.append(f"urn:schemas:httpmail:subject LIKE '%{escaped_subject}%'")

    # Sender filter
    if from_sender:
        escaped_sender = escape_term(from_sender)
        conditions.append(f"urn:schemas:httpmail:fromname LIKE '%{escaped_sender}%'")

    # Recipient filter
    if to_recipient:
        escaped_recipient = escape_term(to_recipient)
        conditions.append(f"urn:schemas:httpmail:to LIKE '%{escaped_recipient}%'")

    # Has attachments filter
    if has_attachments is not None:
        attachment_value = "True" if has_attachments else "False"
        conditions.append(f"urn:schemas:httpmail:hasattachment = {attachment_value}")

    # Date range filters
    if date_from:
        try:
            # Parse and format date for DASL
            date_obj = datetime.strptime(date_from, "%Y-%m-%d")
            conditions.append(f"urn:schemas:httpmail:datereceived >= '{date_obj.strftime('%Y-%m-%d')}'")
        except ValueError as e:
            logger.warning(f"Invalid date_from format: {date_from}. Expected YYYY-MM-DD. Error: {e}")

    if date_to:
        try:
            # Parse and format date for DASL (add 1 day to include the end date)
            date_obj = datetime.strptime(date_to, "%Y-%m-%d") + timedelta(days=1)
            conditions.append(f"urn:schemas:httpmail:datereceived < '{date_obj.strftime('%Y-%m-%d')}'")
        except ValueError as e:
            logger.warning(f"Invalid date_to format: {date_to}. Expected YYYY-MM-DD. Error: {e}")

    # Unread filter
    if is_unread is not None:
        unread_value = "True" if is_unread else "False"
        conditions.append(f"urn:schemas:httpmail:read = {unread_value}")

    # Combine all conditions with AND
    if conditions:
        return "@SQL=" + " AND ".join(conditions)
    else:
        # Default: return all items (no filter)
        return ""


def get_all_mail_folders(namespace) -> List[Any]:
    """
    Get all mail folders from all accounts in the namespace.

    Args:
        namespace: Outlook MAPI namespace

    Returns:
        List of folder objects
    """
    folders = []

    def recurse_folders(parent_folder, depth=0):
        """Recursively get all subfolders."""
        try:
            # Check if this is a mail folder (Class 43)
            if hasattr(parent_folder, 'DefaultItemType'):
                if parent_folder.DefaultItemType == 0:  # 0 = Mail items
                    folders.append(parent_folder)

            # Recurse into subfolders
            if hasattr(parent_folder, 'Folders'):
                for subfolder in parent_folder.Folders:
                    recurse_folders(subfolder, depth + 1)
        except Exception as e:
            logger.debug(f"Error accessing folder: {e}")

    try:
        # Iterate through all accounts/stores
        for store in namespace.Folders:
            recurse_folders(store)
    except Exception as e:
        logger.error(f"Error getting mail folders: {e}")

    return folders


def global_search(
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
    account: Optional[str] = None,
) -> Tuple[List[Dict[str, Any]], str]:
    """
    Perform a global search across all folders using Outlook's AdvancedSearch.

    This function mimics Outlook's native search bar functionality, allowing
    searches across all folders with powerful filtering capabilities.

    Args:
        query: Free-text search term (searches subject, sender, body)
        scope: Search scope - "all" for all folders, "inbox" for inbox only,
               "sent_items" for sent folder, or a specific folder path
        subject_contains: Filter by subject containing this text
        from_sender: Filter by sender name containing this text
        to_recipient: Filter by recipient name containing this text
        has_attachments: Filter for emails with attachments (True/False)
        date_from: Start date in YYYY-MM-DD format (no limit if not specified)
        date_to: End date in YYYY-MM-DD format (no limit if not specified)
        is_unread: Filter for unread emails (True/False)
        max_results: Maximum number of results to return (default: 500)
        account: Email account to search (e.g., "user@company.com")
                 If not specified, searches all accounts

    Returns:
        Tuple of (list of email dictionaries, status message)

    Example usage:
        # Find all emails from Laxmi with attachments
        results, msg = global_search(
            from_sender="Laxmi",
            has_attachments=True
        )

        # Find emails about Frix draft from last year
        results, msg = global_search(
            subject_contains="Frix draft",
            date_from="2024-01-01",
            date_to="2024-12-31"
        )

        # Search all emails containing "patent" in subject or sender
        results, msg = global_search(query="patent")
    """
    try:
        # Build DASL query from filters
        dasl_query = build_dasl_query(
            query=query,
            subject_contains=subject_contains,
            from_sender=from_sender,
            to_recipient=to_recipient,
            has_attachments=has_attachments,
            date_from=date_from,
            date_to=date_to,
            is_unread=is_unread,
        )

        if not dasl_query and not query and not subject_contains and not from_sender and not to_recipient:
            return [], "Please provide at least one search term or filter"

        logger.info(f"Global search with DASL query: {dasl_query}")
        logger.info(f"Scope: {scope}, Account: {account}, Max results: {max_results}")

        with OutlookSessionManager() as session:
            namespace = session.outlook_namespace

            # Determine which folders to search
            folders_to_search = []

            if scope == "all":
                # Search all mail folders
                folders_to_search = get_all_mail_folders(namespace)
                logger.info(f"Searching across {len(folders_to_search)} folders")
            elif scope == "inbox":
                # Search inbox only
                try:
                    inbox = namespace.GetDefaultFolder(6)  # 6 = Inbox
                    folders_to_search = [inbox]
                except Exception as e:
                    logger.error(f"Error getting inbox: {e}")
                    return [], "Error accessing inbox folder"
            elif scope == "sent_items":
                # Search sent items only
                try:
                    sent = namespace.GetDefaultFolder(5)  # 5 = Sent Items
                    folders_to_search = [sent]
                except Exception as e:
                    logger.error(f"Error getting sent items: {e}")
                    return [], "Error accessing sent items folder"
            else:
                # Specific folder path
                try:
                    folder = session.get_folder(scope)
                    if folder:
                        folders_to_search = [folder]
                    else:
                        return [], f"Folder '{scope}' not found"
                except Exception as e:
                    logger.error(f"Error getting folder {scope}: {e}")
                    return [], f"Error accessing folder '{scope}'"

            # Filter by account if specified
            if account:
                filtered_folders = []
                for folder in folders_to_search:
                    try:
                        folder_path = getattr(folder, 'FolderPath', '')
                        if account.lower() in folder_path.lower():
                            filtered_folders.append(folder)
                    except Exception:
                        continue
                folders_to_search = filtered_folders
                logger.info(f"Filtered to {len(folders_to_search)} folders for account {account}")

            if not folders_to_search:
                return [], "No folders found to search"

            # Collect results from all folders
            all_results = []
            clear_com_attribute_cache()

            for folder in folders_to_search:
                try:
                    folder_name = getattr(folder, 'Name', 'Unknown')

                    if dasl_query:
                        # Use Restrict method with DASL query
                        items = folder.Items
                        restricted_items = items.Restrict(dasl_query)

                        # Convert to list and limit results per folder
                        folder_results = []
                        for item in restricted_items:
                            folder_results.append(item)
                            if len(all_results) + len(folder_results) >= max_results:
                                break

                        all_results.extend(folder_results)

                        if folder_results:
                            logger.debug(f"Found {len(folder_results)} results in {folder_name}")
                    else:
                        # No filter - get all items (limited)
                        items = folder.Items
                        items.Sort("[ReceivedTime]", True)  # Newest first

                        count = 0
                        for item in items:
                            all_results.append(item)
                            count += 1
                            if len(all_results) >= max_results:
                                break

                    # Check if we've reached max results
                    if len(all_results) >= max_results:
                        logger.info(f"Reached max results limit ({max_results})")
                        break

                except Exception as e:
                    logger.warning(f"Error searching folder {getattr(folder, 'Name', 'Unknown')}: {e}")
                    continue

            logger.info(f"Total search results: {len(all_results)}")

            if not all_results:
                return [], "No emails found matching the search criteria"

            # Extract email information
            email_list = []
            batch_size = BatchProcessing.DEFAULT_BATCH_SIZE

            for batch_start in range(0, len(all_results), batch_size):
                batch_end = min(batch_start + batch_size, len(all_results))
                batch_items = all_results[batch_start:batch_end]

                for item in batch_items:
                    try:
                        email_data = extract_email_info(item)
                        if email_data:
                            email_list.append(email_data)
                    except Exception as e:
                        logger.warning(f"Failed to extract email info: {e}")
                        continue

                # Clear COM cache periodically
                if batch_start % 200 == 0:
                    clear_com_attribute_cache()

            if not email_list:
                return [], "No valid emails found"

            # Sort by received time (newest first)
            email_list.sort(key=lambda x: x.get("received_time", ""), reverse=True)

            # Load into cache
            success = unified_cache_load_workflow(email_list, "global_search")
            if success:
                logger.info(f"Cache workflow completed successfully for {len(email_list)} global search results")
            else:
                logger.warning("Cache workflow failed for global search results")

            # Build descriptive message
            filters_used = []
            if query:
                filters_used.append(f"query='{query}'")
            if subject_contains:
                filters_used.append(f"subject='{subject_contains}'")
            if from_sender:
                filters_used.append(f"from='{from_sender}'")
            if to_recipient:
                filters_used.append(f"to='{to_recipient}'")
            if has_attachments is not None:
                filters_used.append(f"has_attachments={has_attachments}")
            if date_from:
                filters_used.append(f"from={date_from}")
            if date_to:
                filters_used.append(f"to={date_to}")
            if is_unread is not None:
                filters_used.append(f"unread={is_unread}")

            filters_str = ", ".join(filters_used) if filters_used else "no filters"
            message = f"Found {len(email_list)} emails (scope={scope}, {filters_str})"

            return email_list, message

    except Exception as e:
        error_msg = f"Error in global search: {e}"
        logger.error(error_msg)
        import traceback
        logger.error(f"Traceback: {traceback.format_exc()}")
        return [], error_msg
