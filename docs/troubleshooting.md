# Troubleshooting Guide

## Overview

This document covers known issues, limitations, and workarounds when using the Outlook MCP Server.

## Calendar Issues

### Events Created on Wrong Calendar/Account

**Problem**: When creating calendar events, the event may be created on a different Outlook account than intended (e.g., created on `seth@frix.ai` instead of `scronin@ipcg.com`).

**Status**: FIXED

**Solution**:
- Calendar tools now use `folder.Items.Add()` to create items directly in the correct calendar folder
- An optional `account` parameter has been added to `create_appointment_tool` and `create_meeting_tool`
- Default calendar is `scronin@ipcg.com/Calendar`
- A verification step checks and moves items to the correct folder if needed

**Usage**:
```python
# Uses default calendar (scronin@ipcg.com)
create_appointment_tool(subject="Meeting", start="2026-01-15T14:00")

# Specify a different account
create_appointment_tool(subject="Meeting", start="2026-01-15T14:00", account="seth@frix.ai")
```

### Event Created at Wrong Time (Timezone Issues)

**Problem**: Calendar events may be scheduled at unexpected times (e.g., intended 4:00 PM appears as 9:00 PM).

**Status**: FIXED

**Solution**:
- The `_parse_datetime` function now always returns naive datetimes in local time
- If a UTC time is provided (with 'Z' suffix or timezone offset), it is converted to local time
- All times without timezone info are treated as local time

**Usage**:
```python
# Local time (recommended)
create_appointment_tool(subject="Meeting", start="2026-01-15T18:00")  # 6 PM local time

# UTC time (will be converted to local)
create_appointment_tool(subject="Meeting", start="2026-01-15T23:00Z")  # Will be 6 PM ET
```

## Email Issues

### Folder Path Format

**Problem**: Email operations fail with folder not found errors.

**Cause**: Folder paths must include the email address as the root folder.

**Correct Format**:
```
scronin@ipcg.com/Inbox/SubFolder
seth@frix.ai/Inbox
```

**Incorrect Format**:
```
Inbox/SubFolder
SubFolder
```

### Search Returns No Results

**Problem**: Email search tools return no results even when matching emails exist.

**Possible Causes**:
1. Search term doesn't match exactly (sender name search is case-sensitive)
2. Emails are outside the `days` parameter range (default: 7 days, max: 30 days)
3. Emails are in a different folder than specified

**Workaround**:
- Use `search_emails_global_tool` for broader searches across all folders with no 30-day limit
- Try different search terms or partial matches
- Increase the `days` parameter up to 30

## Multi-Account Considerations

When multiple Outlook accounts are configured:

1. **Email Tools**: Specify the full folder path including account (e.g., `scronin@ipcg.com/Inbox`)
2. **Calendar Tools**: Use the `account` parameter to specify which calendar (e.g., `account="scronin@ipcg.com"`)
3. **Default Account**: Operations without explicit account specification use `scronin@ipcg.com` as default

## Known Limitations

| Feature | Limitation |
|---------|------------|
| Calendar account selection | ✅ FIXED - Use `account` parameter |
| Timezone specification | ✅ FIXED - All times treated as local time |
| Email search date range | Maximum 30 days (except `search_emails_global_tool`) |
| Batch operations | Maximum 500 recipients for batch forward |

## Reporting Issues

When reporting issues, include:
1. The exact tool and parameters used
2. Expected vs actual behavior
3. Any error messages received
4. Outlook account configuration (multiple accounts, default settings)
