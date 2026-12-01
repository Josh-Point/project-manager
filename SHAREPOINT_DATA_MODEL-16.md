# PoINT Project Manager — integration data model (Prototype 16)

## Prototype 16 decisions now fixed

Prototype 16 is the final feature prototype before SharePoint integration.

- Every dependency offset uses **calendar days**.
- The Initial Agreed Baseline remains immutable after project creation.
- The Current Accepted Date remains the operational truth.
- Pending date changes remain browser/session state until accepted as one review.
- A milestone can be **Locked**. Recalculation and Gantt dragging cannot move a locked date.
- Completion remains a simple planning flag. No Actual Completion Date is required.
- Programme Health is derived rather than manually entered.
- Account Manager and Project Manager are separate project fields.
- Account Manager and Project Manager are required single-person selections limited to members of the **Project Management @ PoINT Retail** group; free-text names are not accepted.

## Group-backed manager selection

Both manager controls are dropdowns backed by the **Project Management @ PoINT Retail** group.

- Configure `AccountManager` and `ProjectManager` as single-value Person columns.
- In SharePoint, limit the picker to the Project Management @ PoINT Retail SharePoint group where possible.
- In the custom HTML, load the group roster through the server-side data service. For a SharePoint site group, the service can query `/_api/web/sitegroups/getbyname('Project Management @ PoINT Retail')/users` and return only stable user ID, display name, and email.
- Sort active members by display name and use the stable SharePoint user ID/Entra object ID as the saved value; display names are presentation only.
- Revalidate membership on the server whenever a project is created or either manager is changed. Do not trust an ID posted by the browser merely because it was originally in the dropdown.
- If a selected person later leaves the group, retain that person on existing projects for history, but exclude them from new selections and require reassignment before a manager field is edited.
- Cache the roster briefly for usability, but refresh it on form open or after an authorization failure.

The browser prototype carries a small demo roster because it has no live Microsoft 365 connection. Production must replace that roster with the group endpoint rather than hard-code names.

## Programme Health rules

Health is calculated from accepted data only; pending edits do not change portfolio health.

1. **Overdue** — one or more incomplete milestones has a Current Accepted Date before today.
2. **At Risk** — no milestone is overdue, but either:
   - an incomplete locked milestone's dependency calculation falls after its locked accepted date; or
   - an incomplete milestone's accepted date is later than its Initial Agreed Baseline.
3. **On Track** — none of the conditions above applies.
4. **Closed** — the project is closed.

Health should normally be calculated in the API/application service. It does not need to be stored in SharePoint unless reporting performance later requires a cached value.

## Locked milestone behaviour

- `IsLocked = true` prevents direct date editing and Gantt dragging.
- Dependency recalculation skips the locked milestone.
- Recalculation continues downstream using the locked milestone's accepted date as the next anchor.
- If the dependency-derived expected date is later than the locked date, the UI shows schedule pressure and Programme Health becomes At Risk.
- The user must explicitly unlock the milestone before changing its accepted date.
- Templates can set `LockedByDefault`; new jobs copy this value to `IsLocked`.

## Recommended SharePoint lists

### 1. PM Projects

One row per job.

| Column | Type | Required | Notes |
|---|---|---:|---|
| Title | Single line text | Yes | Project name |
| JobNumber | Single line text | Yes | Unique, indexed job key |
| Client | Single line text or lookup | Yes | Indexed when used for filtering |
| AccountManager | Person | Yes | Client relationship owner; single selection from Project Management @ PoINT Retail |
| ProjectManager | Person | Yes | Delivery/programme owner; single selection from Project Management @ PoINT Retail |
| Status | Choice | Yes | Active / Closed; indexed |
| TemplateId | Lookup | No | Source PM Templates row |
| TemplateVersion | Number | No | Version copied at job creation |
| StartDate | Date only | Yes | Project start |
| TargetCompletion | Date only | No | Latest accepted final milestone |
| BaselineApproved | Yes/No | Yes | True only after explicit approval |
| BaselineApprovedBy | Person | Yes | Approver |
| BaselineApprovedAt | Date/time | Yes | UTC approval timestamp |
| BaselineApprovalNote | Multiple lines | No | Internal audit context |
| ClientAccessEnabled | Yes/No | Yes | External tracker kill switch |
| ClientAccessSecretId | Single line text | Yes | Key Vault reference; never plaintext password |
| ClientAccessLastFour | Single line text | No | Safe internal confirmation |
| ClientAccessRotatedAt | Date/time | No | Most recent password generation |
| ClientAccessRotatedBy | Person | No | Audit user |
| InternalNotes | Multiple lines | No | Never client facing |
| ClientNote | Multiple lines | No | Approved external note |
| CreatedBy | Person | Yes | Application user who created the job |
| CreatedAt | Date/time | Yes | UTC creation timestamp |
| ClosedBy | Person | No | Application user who closed the job |
| ClosedDate | Date only | No | Set on close |

Use the application-specific `CreatedBy`, `CreatedAt`, `ClosedBy`, and `ClosedDate` values even though SharePoint also supplies system Created/Modified metadata. They describe the business workflow explicitly.

### 2. PM Milestones

One row per project milestone. This list holds the current accepted schedule.

| Column | Type | Required | Notes |
|---|---|---:|---|
| Title | Single line text | Yes | Milestone name |
| ProjectId | Lookup | Yes | PM Projects; indexed |
| Category | Choice | Yes | Internal / Client Facing |
| InitialBaselineDate | Date only | Yes | Immutable after baseline approval |
| CurrentDate | Date only | Yes | Current accepted truth |
| DependencyType | Choice | Yes | None / Project Start / Milestone |
| DependsOnMilestoneId | Lookup | No | Self lookup; only for Milestone dependency |
| DependencyOffsetDays | Number | No | Signed calendar-day offset |
| IsLocked | Yes/No | Yes | Fixed against recalculation and drag editing |
| IsComplete | Yes/No | Yes | Simple planning flag |
| SortOrder | Number | Yes | Application-maintained chronological order; CurrentDate primary and prior SortOrder breaks same-date ties |

There is deliberately no Actual Completion Date. Once a milestone is complete, it may be hidden from the planning view and no longer influences Programme Health.

## Automatic chronological milestone ordering

Project milestone rows are ordered automatically rather than manually managed.

- The primary key is the milestone date: a pending edited date in the active project session, otherwise `CurrentDate`.
- When a milestone is added, it is inserted according to its first accepted `CurrentDate`; it does not remain at the bottom of the project.
- While dates are pending, the project Milestones sheet and project Gantt preview the same chronological order without changing SharePoint.
- When a review is accepted, the service persists `SortOrder` as 10, 20, 30… in accepted `CurrentDate` order.
- Milestones with the same date retain their previous relative `SortOrder`; a stable ID is the final deterministic tie-breaker.
- The All Milestones sheet and portfolio Gantt use accepted dates only and remain isolated from pending edits.
- Dependency links do not depend on display order. Reordering never changes `DependsOnMilestoneId` or `DependencyOffsetDays`.

### 3. PM Reviews

One row per accepted set of date changes.

| Column | Type | Required | Notes |
|---|---|---:|---|
| Title | Single line text | Yes | Generated review label |
| ProjectId | Lookup | Yes | PM Projects; indexed |
| ReviewNote | Multiple lines | No | One shared meeting/review note |
| AcceptedBy | Person | Yes | User who committed the review |
| AcceptedAt | Date/time | Yes | UTC timestamp; indexed |
| ChangeCount | Number | Yes | Number of milestone changes |

### 4. PM Milestone History

One row per milestone date changed within a PM Reviews record.

| Column | Type | Required | Notes |
|---|---|---:|---|
| Title | Single line text | Yes | Milestone name snapshot |
| ProjectId | Lookup | Yes | PM Projects; indexed |
| ReviewId | Lookup | Yes | PM Reviews; indexed |
| MilestoneId | Lookup | Yes | PM Milestones |
| PreviousDate | Date only | Yes | Accepted date before review |
| NewDate | Date only | Yes | Newly accepted date |
| VarianceDays | Number | Yes | New minus previous accepted date |
| BaselineVarianceDays | Number | Yes | New minus InitialBaselineDate |

### 5. PM Client Access Audit

| Column | Type | Required | Notes |
|---|---|---:|---|
| Title | Single line text | Yes | Generated event label |
| ProjectId | Lookup | Yes | PM Projects; indexed |
| EventType | Choice | Yes | Created / Revealed / Copied / Rotated / Disabled / Enabled / Login / Failed / Locked |
| EventAt | Date/time | Yes | UTC timestamp; indexed |
| Actor | Person or text | No | Internal user or anonymised client/session |
| Reason | Multiple lines | No | Rotation or disable context |

### 6. PM Templates

| Column | Type | Required | Notes |
|---|---|---:|---|
| Title | Single line text | Yes | Template name |
| Description | Multiple lines | No | Template purpose |
| IsActive | Yes/No | Yes | Available for new projects |
| Version | Number | Yes | Increment whenever template items change |

### 7. PM Template Milestones

| Column | Type | Required | Notes |
|---|---|---:|---|
| Title | Single line text | Yes | Milestone name |
| TemplateId | Lookup | Yes | PM Templates; indexed |
| Category | Choice | Yes | Internal / Client Facing |
| OffsetDays | Number | Yes | Suggested calendar days from project start |
| DependencyType | Choice | Yes | None / Project Start / Milestone |
| DependsOnTemplateMilestoneId | Lookup | No | Self lookup |
| DependencyOffsetDays | Number | No | Signed calendar-day offset |
| LockedByDefault | Yes/No | Yes | Copied to PM Milestones.IsLocked |
| SortOrder | Number | Yes | Template order |
| ShiftByDefault | Yes/No | No | Optional UI preference |

## Acceptance transaction

Accepting one review should be treated as one application transaction:

1. Validate that every changed milestone still has the CurrentDate version read by the user.
2. Create one PM Reviews row.
3. Create one PM Milestone History row for every changed milestone.
4. Update each PM Milestones.CurrentDate.
5. Reassign PM Milestones.SortOrder in CurrentDate order using 10, 20, 30…; milestones on the same date retain their prior relative order.
6. Update PM Projects.TargetCompletion from the accepted final milestone.
7. Return the refreshed accepted project schedule and derived health.

If any write fails, the API should roll back or compensate so a review header cannot be saved without all milestone updates.

## Calendar-day scheduling

Use date-only values and integer offsets. For milestone `B` dependent on milestone `A`:

```text
B expected date = A effective date + B.DependencyOffsetDays calendar days
```

Do not skip weekends or public holidays. Negative offsets are valid. Reject circular dependencies before saving.

Completed milestones and locked milestones are not moved by recalculation. A locked milestone still acts as an anchor for its downstream dependants.

## Client tracker boundary

The public tracker must continue to use a server-side API. It must never query SharePoint directly or receive internal fields.

The client-safe response contains only:

- job code;
- project name;
- client name;
- approved client note;
- accepted Client Facing milestone name, date, and completion flag.

It excludes baselines, dependencies, locks, programme health reasons, pending dates, internal milestones, internal notes, reviews, audit records, people fields, and credentials.

## Integration starting point

1. Create the seven SharePoint lists and indexed columns.
2. Add a data-service layer behind the existing Prototype 16 interface.
3. Add a read-only group-members endpoint and bind both manager dropdowns to Project Management @ PoINT Retail.
4. Implement read operations first: projects, project milestones, templates, reviews.
5. Implement project creation as baseline approval plus milestone snapshot creation.
6. Implement review acceptance with concurrency checks.
7. Implement close/reopen and template administration.
8. Keep the public client API as a separate, least-privilege endpoint.
9. Pilot two or three live jobs in parallel with the current process before cutover.
