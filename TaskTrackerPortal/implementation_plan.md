# Implementation Plan - Task Tracker Portal Row Tracking & Sync Indicators

This plan details the addition of row tracking metadata to help users know precisely up to which spreadsheet row the task data is cached or loaded.

## Proposed Changes

### Backend Implementation

#### [MODIFY] [TaskTrackerBackend.gs](file:///d:/tmp/Link/Appscript%20hosted%20on%20Attendance%20sheet/TaskTrackerPortal/TaskTrackerBackend.gs)
- Ensure all return paths of `getInternTasks` return `lastRow` and `cached` boolean indicator correctly.
- In particular, handle the case where `lastRow < 2` so it still returns `lastRow` and `cached`.

---

### Frontend Implementation

#### [MODIFY] [Index.html](file:///d:/tmp/Link/Appscript%20hosted%20on%20Attendance%20sheet/TaskTrackerPortal/Index.html)
- Add `#sync-row-indicator` text element below or next to the Sync button.
- Style the sync indicator appropriately using vanilla CSS to fit the premium look (using variable colors, subtle micro-animations/transitional opacity, and Outfit/Jakarta typography).
- Update `selectIntern` and `refreshCurrentTasks` to show "Syncing fresh data..." when starting task fetching.
- Update `onTasksLoaded(response)` to update the status indicator text based on `response.lastRow` and `response.cached`. If `response.cached` is true, show `Synced through Row [row_number] (Cached)`. If false, show `Synced through Row [row_number] (Live)`.
- If offline/demo mode is used, show a mock sync indicator like `Synced through Row 840 (Offline Demo)`.

## Verification Plan

### Automated/Editor Verification
- Run `testTaskTrackerFetch()` to check that `lastRow` is fetched and logged.

### Manual Verification
- Select an intern, verify that the sync indicator correctly displays the last row number.
- Click **Sync Data** and verify that the text changes to "Syncing fresh data...", and then updates back to `Synced through Row [row_number] (Live)`.
