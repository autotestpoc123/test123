# Directory on iPhone Edge — Business Requirements

| Document status | Requirements draft for product review and technical assessment |
|---|---|
| **Audience** | Product owner, Directory engineering, enterprise security, accessibility and QA teams |
| **Decision basis** | Discovery questions OQ-001 through OQ-018, recorded in Section 18 |
| **Release boundary** | The first release includes controlled mobile Excel export. Enabling it requires separate security approval. |

## 1. Executive Summary

An employee away from a computer needs to find the right colleague, check a group or reach someone during a meeting. Directory will support these tasks in Microsoft Edge on company-deployed, supported iPhone configurations. Once a target record is visible, an employee must be able to initiate a permitted contact action in at most two taps.

The product owner selected responsive adaptation of the existing components. Employees retain the data columns and filters available on each page. Wide tables scroll within their own area. Search suggestions fit the available width. Windows 11 Edge retains its existing behavior.

Mobile Excel export starts **off**. One switch covers all entry points. While off, the application must prevent local workbook creation and the backend must deny iPhone export requests. The ability to enforce this distinction without affecting Windows needs a separate assessment.

## 2. Business Background

Internal employees use Directory to look up people, contact details, organizational relationships and mail groups. Travel, meetings and limited access to a computer interrupt these tasks. The desktop experience establishes the reference for information access, filter semantics and existing business restrictions.

The [initial proposal](design/proposal.md) and [earlier mobile study](../iphone_mobile_adaptation_plan.md) informed discovery. The decisions in Section 18 establish the agreed direction. This document distinguishes **confirmed** requirements, **verified** source observations, **proposed** test details, **assumptions** and **open** or **deferred** decisions. The product owner has yet to approve this consolidated document.

## 3. Problem Statement

Employees report that their mobile workflow is currently unsupported. A fixed-width suggestion panel, wide tables, navigation that resets filters and hover-dependent information create obstacles to using the directory on a phone. Repeating a search after opening a profile also disrupts comparisons between colleagues with similar names.

Mobile access introduces two additional concerns. Recent records must expire with the login session. Exporting employee data requires an independently enforceable decision, even for someone authorized to view it.

## 4. Business Objectives

| ID | Confirmed outcome | Evidence |
|---|---|---|
| BR-001 | Internal employees can use Directory on iPhone Edge while travelling or in meetings. | AC-002, AC-003 |
| BR-002 | Employees can find the correct colleague and view permitted contact information. | AC-001, AC-004, AC-005 |
| BR-003 | Employees can inspect a group and the membership information they may see. | AC-007, AC-008 |
| BR-004 | Mobile users retain desktop lookup and filtering capabilities. | AC-003 through AC-006, AC-009 |
| BR-005 | The company controls mobile Excel export independently of read access. | AC-012 through AC-018 |
| BR-006 | Employees can initiate contact quickly and resume a search without repeating work. | AC-001, AC-009, AC-019, AC-020 |

## 5. Target Users and Roles

| Participant | Responsibility and boundary |
|---|---|
| Internal employee | Uses existing credentials and access rights. May look up people and groups, contact colleagues and export only when eligible. |
| Group owner, member, moderator, permitted sender or administrator | Existing directory relationships determine which information is available. A displayed relationship grants no new application permission. |
| Company security team | Determines applicable sensitivity-label and security conditions and approves mobile export before activation. |
| Product owner and QA | Validate business outcomes against representative data, device coverage and the desktop baseline. |
| Identity, device and API teams | Establish whether existing controls can enforce the agreed rules. The person authorized to operate the switch remains to be identified. |

## 6. Current System Behavior

The following observations describe the inspected working tree of the `ui` repository containing the proposal. They do not establish deployed API behavior, device compatibility or test results.

| Area | Verified behavior and evidence |
|---|---|
| Architecture and access | [Configuration](../package.json) and installed packages show Angular 21.2.25, TypeScript 5.9.3 and Bootstrap 5.3.8. [AppModule](../src/app/app.module.ts) registers shared components. [Business routes](../src/app/app-routing.module.ts) use an OIDC guard. The home view handles history and full search. |
| Suggestions and results | The [navigation template](../src/app/components/common/navigation-bar/navigation-bar.component.html) uses a three-character threshold, a 500 ms wait, an 800 px panel and up to ten suggestions per category. [SearchService](../src/app/service/search.service.ts) accepts queries of at least two characters. The [results view](../src/app/components/home-view/home-view.component.ts) requests unrestricted-size search results. The deployed server's actual limits need verification. |
| Lists and layout | The [people](../src/app/components/common/user-table/user-table.component.html) and [group](../src/app/components/common/group-table/group-table.component.html) templates place horizontal overflow on the table itself. Contact has a 280 px minimum width. [Global styles](../src/styles.css) combine horizontal root scrolling with clipped containers. The people row outputs Title twice when Title and Division are shown. The group list derives the ACL suffix from the restriction flag while the filter uses the ACL flag. These discrepancies require explicit QA references. |
| Filtering and return | [People](../src/app/pipes/filter-users.pipe.ts) and [group](../src/app/pipes/filter-groups.pipe.ts) filters apply together before pagination. Both tables currently use 15 rows per page. Table components reset filters on router events. Their data setters can retain an invalid page after a shorter result replaces the old one. |
| History | [UserService](../src/app/service/user.service.ts) and [GroupService](../src/app/service/group.service.ts) pass a ten-entry limit per category to [local storage](../src/app/service/local-storage.service.ts). It persists account and group objects, moves revisited records to the front and uses common browser keys. |
| Details and contact | [User details](../src/app/components/user-view/user-view.component.html) conditionally expose Groups and photo actions. [Profiles](../src/app/components/profile-view/profile-view.component.html) show organizational links, phone details and a hover-driven notice. Current contact links use `mailto:`, `MSTeams:` and `ciscotel:`. [Group details](../src/app/components/group-view/group-view.component.html) expose role lists, further information and external actions. |
| Browser-generated workbooks | [People export](../src/app/components/common/user-table/user-table.component.ts) uses all filtered matches. Its ordinary search entry is visible at up to 200 matches. [Group export](../src/app/components/common/group-table/group-table.component.ts) passes the original list irrespective of filters. Both call [DownloadExcelService](../src/app/service/download-excel.service.ts) without the optional label argument. |
| Server-generated workbooks | [Group details](../src/app/components/group-view/group-view.component.ts) require a known numeric total of at most 200 members. A populated role list can export through GroupService. Filtered selections use distinct MSIDs across pages. Missing MSIDs or no matches prevent the selected export. The active response handler checks for a nonempty file. |

### Observed API usage

All paths below are relative to `/api/v1.0/`. These are client expectations, subject to confirmation with the API owner.

| Request | Input and expected result |
|---|---|
| GET `searchEx/` | `Keyword` and `EnableSizeLimit`, true for suggestions and false for full search. Results include `Users` and optional `MailGroups`. |
| GET `users/{id}` and `groups/{id}` | Validated, encoded identifiers return the corresponding profile or group. |
| GET `groups/{email}/export?role=…` | Workbook for one eligible role without filters. |
| POST to the same export path | JSON `{"userIds":[…]}` selects matching people in that role. The client expects a file response. |

[Route](../src/app/app-routing.module.spec.ts), [search](../src/app/service/search.service.spec.ts), [identifier](../src/app/data/id-validation.spec.ts), [menu](../src/app/components/common/group-table/table-action-menu.spec.ts), [group export](../src/app/components/group-view/group-view.component.spec.ts) and [workbook label](../src/app/service/excel-label-export.spec.ts) tests cover parts of this behavior. The [local mock test](../mock-server/group-members-export.test.js) expects POST to return 404. The supplied C# controllers concern photos. Neither source demonstrates production export enforcement or label compliance. No device or runtime test result is claimed here.

## 7. Expected User Experience

**Find and contact a colleague.** An employee enters a name or address and can use a suggestion or full results. The suggestion panel fits the available width. The employee can distinguish similar names, reach all columns and select the right person or permitted contact action.

**Compare and return.** The employee narrows a list, opens a record, checks an organizational link or group membership and returns. The previous keyword, filters and valid page are available again. Exact scroll coordinates are outside the confirmed restoration requirement.

**Work within policy.** An employee can read permitted records when mobile export is off. No export entry appears. Once approved and enabled, eligible exports correspond to the complete filtered set, including matches beyond the visible page.

## 8. Functional Requirements

All requirements below are confirmed for iPhone Edge. Existing data permissions and page-specific visibility apply throughout.

| ID | Requirement |
|---|---|
| FR-001 | Display the colleague's permitted contact information. |
| FR-002 | Initiate a permitted email to the correct address. |
| FR-003 | Initiate a permitted Teams conversation with the correct account. |
| FR-004 | Initiate a permitted phone call to the selected number through an allowed application. |
| FR-005 | Include controllable Excel export capability in the first release. |
| FR-006 | Default iPhone export to off. |
| FR-007 | Allow activation only after company security approval and satisfaction of applicable controls. |
| FR-008 | Use one control for every mobile Excel entry, including icons and action menus. |
| FR-009 | When enabled, retain all existing eligibility, data access and business restrictions. |
| FR-010 | Export exactly the eligible records matching the active filters for the selected table. |
| FR-011 | Include matching records across all pages. |
| FR-012 | Hide Create Group. |
| FR-013 | Hide Leave Group in lists and details. |
| FR-014 | Exclude other external group administration actions, including Join, Edit and Delete. |
| FR-015 | Hide every Excel export entry while mobile export is off. |
| FR-016 | Prevent client-side Excel generation while mobile export is off, including from an already open view. |
| FR-017 | Show recently viewed people and groups for the current employee. |
| FR-018 | Retain recent records only within that employee's current authenticated session. |
| FR-019 | Retain all authorized read-only profile information available for the account type. |
| FR-020 | Display available avatars and allow opening and closing the large photo preview. |
| FR-021 | Display reporting relationships and support their existing expand and collapse actions. |
| FR-022 | Open the correct linked colleague from an organizational relationship. |
| FR-023 | Preserve Groups and My Groups lookup where available. |
| FR-024 | Hide Edit Photo and other external profile maintenance actions. |
| FR-025 | Restore the search keyword on return from details. |
| FR-026 | Restore the originating list's active filters. |
| FR-027 | Restore its prior page when valid. |
| FR-028 | Select a valid page when changed results invalidate that page and matches remain. |
| FR-029 | Retain every data column supplied by the current page. |
| FR-030 | Support applying, clearing and combining existing filters. |
| FR-031 | Make all list fields available without requiring a visit to details. |
| FR-032 | Keep page-specific permissions and action exclusions in force in every list. |
| FR-033 | Confine horizontal movement of wide tables to the table area. Keep headers, filters and data aligned. |
| FR-034 | Adapt search suggestion width to available space, preserving access to people and group matches. |
| FR-035 | Provide group lookup, read-only group information and the permitted membership and role lists available for that group. |

## 9. Non-Functional Requirements

| ID | Confirmed constraint or target |
|---|---|
| NFR-001 | Preserve Windows 11 export behavior and permission checks. |
| NFR-002 | Changes to the iPhone export switch have no effect on Windows 11. |
| NFR-003 | Use existing enterprise identity and single sign-on. |
| NFR-004 | Respect existing device access policy without adding Directory admission rules. |
| NFR-005 | Separate directory access from mobile export permission. |
| NFR-006 | While mobile export is off, the backend must deny iPhone export requests independently of user interface visibility. |
| NFR-007 | Mobile export enforcement must preserve existing Windows 11 behavior. |
| NFR-008 | All mobile workbooks must satisfy the sensitivity-label requirements determined by company security. |
| NFR-009 | Keep mobile export off until applicable requirements are confirmed and met. |
| NFR-010 | Clear recent people and groups on logout or session expiry. |
| NFR-011 | Preserve Windows 11 history behavior. |
| NFR-012 | Support company-deployed combinations of iPhone, iOS and Edge that remain supported. |
| NFR-013 | Support both portrait and landscape operation. |
| NFR-014 | Preserve the existing Windows 11 Edge experience, including navigation, layout and interactions. |
| NFR-015 | From a visible target record, initiate each available permitted contact action in at most two taps. Exclude external startup and subsequent activity. |
| NFR-016 | In agreed QA conditions, at least 95% of eligible suggestion searches must be actionable within 2 seconds. |
| NFR-017 | Full results must be actionable within 3 seconds in the agreed QA conditions. |
| NFR-018 | Measure suggestions from the last qualifying input, including the existing 500 ms wait. |
| NFR-019 | Make every in-scope operation available by touch without dependence on hover. |
| NFR-020 | Support enlarged text, clear control labels and usable touch targets. |
| NFR-021 | Support VoiceOver for core journeys. Mandatory company accessibility standards take precedence. |

**Assessment considerations.** Reuse shared components and preserve public contracts. Assess the cost of rendering, filtering and exporting large permitted lists, including memory on supported phones. No new capacity target, dependency upgrade or change to existing caching policy has been approved.

## 10. Business Rules

### Page-specific visibility

The following page inventory defines the baseline for FR-029 to FR-032. A page that omits a field or filter today does not gain it by sharing a component.

| Context | Data and filtering |
|---|---|
| Full people results | Name, Title, Division, City, Building Floor, MSID, Cost Center and Contact. Filters cover the first seven fields using Building for the building selector. |
| Group results and available profile group lists | Group Name, Description, My Role, Owners, Members, Managed, Restricted and permitted actions. Filters cover name, description, role, management and restriction. |
| Group detail role lists | Preserve available Owners, Moderators, Permitted Senders, Members and Admins. Existing filters apply to Permitted Senders and Members. |
| Suggestions and recent items | Preserve their own field subsets and available actions. No new filter or export entry is implied. |

Combined filters must identify the same records as the equivalent desktop query on identical data with the same access. Role and restriction conditions retain their meaning. Removing an action does not authorize a replacement action.

### Export decision

| Condition | Required iPhone outcome |
|---|---|
| Approval absent, label policy undecided, controls unmet or switch off | No export entry, no local workbook and no file returned by a server export request. Normal permitted reading continues. |
| Approved, compliant and enabled, but existing permissions or limits prohibit export | No workbook. Narrowing a list cannot override a restriction based on the original group size. |
| Approved, compliant, enabled and eligible | Export the selected list's full matching set, retaining existing authorized workbook fields and applying the required protection. With no filters, use the full eligible list. |

For ordinary people searches, the existing limit is **200 filtered people**. For group detail role lists the threshold is **200 total group members**, inclusive, with a known count and an available list. The restriction applies across all five roles. No corresponding 200-row rule was identified for lists of groups. A mobile export switch grants no additional data rights.

## 11. User Journeys

| Journey | Employee steps and expected outcome |
|---|---|
| Find a colleague | Sign in through existing SSO. Enter or paste a query. Select a suggestion or view full results. Check identity, then initiate the appropriate permitted contact action. |
| Compare people | Combine two filters, change pages and inspect a profile. Preview the photo or follow an organizational link. Navigate back through details to resume the original list. |
| Check membership | Search for a group or follow an available profile group link. Inspect group details, expand available information, filter a supported role list and open a member. Return to the same list context. |
| Revisit | Reopen a recent person or group within the same session. After sign-out or expiry, start a new session without the previous recent records. |
| Export when eligible | Apply a filter, verify the matching count and request Excel from an eligible list. Verify the workbook contains the matching set and satisfies policy. If export is off, continue browsing without export controls. |

## 12. Edge Cases and Exception Scenarios

| Scenario | Expected handling | Basis |
|---|---|---|
| Similar names, punctuation or long identifiers | Select the intended entity from suggestions and results. Keep distinguishing information reachable. | BR-002, FR-034 |
| Permission changes, absent contact fields or a policy restriction | Do not expose unauthorized data or initiate a prohibited contact action. | FR-001 to FR-004, FR-032 |
| Group returns no member list | Preserve the existing visibility restriction and explanation where applicable. An unavailable list does not establish zero members. | Existing page rules |
| A former page is invalid after refresh | Show a valid page when possible. For zero matches, keep the criteria and present an empty state. | FR-028, proposed empty state |
| No matches, missing IDs or stale selection | Never broaden the selection. Proposed handling is to issue no file for zero matches and explain invalid or incomplete selections. | FR-010, OQ-019 |
| Interrupted search, offline device or failed authentication | Preserve enterprise authentication outcomes. Proposed feedback distinguishes failed requests from successful empty results and permits retry without showing stale results as current. | NFR-003, proposed recovery |
| Invalid file, denied request or missing required label | Do not supply a noncompliant workbook. Proposed feedback explains failure without exposing internal details. No fallback to an unrestricted file. | NFR-006 to NFR-009 |
| External app unavailable | The contact target must be correct. Proposed handling is to explain a detectable failure without claiming an external action completed. | NFR-015, proposed feedback |
| Policy changes while a table is open | The disabled state governs subsequent export attempts. Timing for propagation and in-flight responses needs security assessment. | FR-015, FR-016, NFR-006 |

## 13. Scope and Exclusions

**In scope.** Supported iPhone Edge sessions, authenticated navigation, recent records, people and group searches, existing page-specific filters and pagination, read-only details, contact handoffs, accessible interaction, controlled Excel delivery and Windows 11 Edge regression. The delivery scope includes backend enforcement even though its feasibility is unverified.

**Excluded from this release.** Saving contacts to the phone address book, photo editing, group creation or maintenance through external sites, external applications' own workflows, new admission policies, separate export switches per list or role, and the independent desktop group export correction. The agreed scope does not add advanced search features, support commitments for additional platforms or exact scroll-coordinate restoration.

## 14. Backward Compatibility Requirements

Use the same authorized account and QA records to compare like-for-like operations. Preserve existing Windows navigation, column widths, suggestions, filters, paging, detail views, contact links, recent history, management entries, keyboard and mouse operations, export permissions and output. Mobile restrictions must not apply solely because a Windows browser is narrow.

| Case | iPhone Edge | Windows 11 Edge |
|---|---|---|
| Group list with 100 records filtered to 5 | When allowed, export 5. | Preserve current export of the original 100. |
| Returning from a detail | Restore keyword, filters and valid page. | Preserve current navigation behavior. |
| End of session | Clear recent records. | Preserve current history behavior. |
| Management and photo editing | Hide excluded actions. | Retain current availability. |

Known source discrepancies in Section 6 are regression risks. Validate mobile field identity against data and column meaning. Any desktop correction requires separate agreement. Preserve existing API consumers and assess required server changes separately.

## 15. Acceptance Criteria

These are test specifications, not execution results. Unless explicitly marked **Proposed**, each row operationalizes a confirmed requirement. Use controlled, non-production data and matched permissions. Run mobile interaction checks in both orientations on the agreed device matrix. Enabled-export checks require an authorized test context and do not authorize live activation.

| ID | Given | When | Then | Trace |
|---|---|---|---|---|
| AC-001 | A visible employee record with a permitted contact method | Initiate email, Teams and phone separately where available | Each handoff targets the correct address, account or chosen number within two taps. Stop counting at handoff. | FR-001–FR-004, NFR-015 |
| AC-002 | An eligible employee and a policy-denied test case | Open a protected page and complete the company sign-in flow | The eligible employee returns to Directory. The denied case receives no protected data. Export status changes neither outcome. | NFR-003–NFR-005 |
| AC-003 | A wide people or group list | Scroll horizontally to both ends and operate the rightmost permitted action | Headers, filters and cells stay aligned. Page navigation, title and pager do not move sideways. All permitted columns are reachable without opening details. | FR-029–FR-033, NFR-012–NFR-013 |
| AC-004 | QA records with long names, similar names and supported punctuation | Type and paste each query, then choose a suggestion and separately a full result | The panel fits the viewport, intended matches remain selectable with the keyboard open and both paths open the expected entity ID. | FR-034–FR-035 |
| AC-005 | The same data and permissions on both platforms | Apply and clear each available filter, then combine two criteria where supported | Counts and matching identities agree across all pages. Clearing all filters restores the original set. | FR-029–FR-032 |
| AC-006 | A filtered list with multiple pages | Scroll the table, dismiss the keyboard and rotate the phone | The active conditions and matching set remain unchanged. The final column and paging controls remain usable. | FR-030, FR-033, NFR-013 |
| AC-007 | A profile with a photo, relationships and group data | Open and close the preview, expand and collapse reports, follow a linked person and inspect Groups | Each action works by touch, identifies the correct record and reveals only permitted data. | FR-019–FR-023 |
| AC-008 | Groups with different available roles and a restricted membership case | Inspect details and open an available member | All permitted read-only sections and appropriate filters work. Withheld members remain unavailable. | FR-035, FR-032 |
| AC-009 | A keyword, two filters and page 3 of a matching list | Open details and navigate back, then repeat after results shrink to one page | Restore keyword and filters in both runs. Restore page 3 in the first and page 1 in the second. | FR-025–FR-028 |
| AC-010 | An employee has visited a person and a group | Revisit home, then separately test logout, session expiry and sign-in as another employee | Both records appear during the original session. After either termination event, no prior recent records survive or reappear. | FR-017–FR-018, NFR-010 |
| AC-011 | Accounts for which desktop maintenance actions are available | Inspect lists, group details and the employee's own profile | Group maintenance and Edit Photo are absent on iPhone. Permitted contact actions remain usable. | FR-012–FR-014, FR-024 |
| AC-012 | Default settings or an explicitly disabled switch | Inspect every export-capable page and attempt a local export, including from an existing view | Zero visible export entries and zero locally generated workbooks. Reading and filtering still work. | FR-005–FR-008, FR-015–FR-016 |
| AC-013 | Export off and an otherwise eligible authenticated iPhone request | Exercise each applicable server export path, including full and selected role exports | Each request is denied with no workbook. Equivalent authorized Windows requests retain baseline behavior. | NFR-001–NFR-002, NFR-006–NFR-007 |
| AC-014 | Approval is missing or required labels have not been determined or satisfied | Evaluate activation or attempt export | Mobile export stays off. No mobile workbook is delivered. | FR-007, NFR-008–NFR-009 |
| AC-015 | Approved, enabled, eligible lists with 16 matches over 15-row pages and additional nonmatches | Export from either page for each filterable export context | Each file includes exactly the same 16 matching records. No nonmatching or extra rows appear. | FR-008–FR-011 |
| AC-016 | Eligible fixtures at 199, 200 and 201 and a group with unknown total | Check people matches and separately the original group total for each available role | People qualify up to 200 matches. Role lists qualify up to 200 known total members. Unknown or 201-member totals block all roles even after filtering. | FR-009 |
| AC-017 | Authorized enabled exports, including unfiltered role lists | Open each workbook through a company-permitted route | Contents equal the authorized selection across pages, phone values remain intact and applicable security labels meet the security team's criteria. | FR-009–FR-011, NFR-008 |
| AC-018 | An ineligible account or unavailable role | Enable the switch in the authorized test environment and attempt export | No new privilege or restricted workbook is granted. | FR-009, NFR-005 |
| AC-019 | An agreed sample of eligible queries returning suggestions | Measure elapsed time from last qualifying input to selectable suggestions | At least 95% take at most 2,000 ms, including the 500 ms wait. | NFR-016, NFR-018 |
| AC-020 | The agreed QA environment and full-result queries | Measure from search submission until results can be selected or filtered | Full results are usable within 3,000 ms. Report timing for each observation. | NFR-017 |
| AC-021 | Supported device with enlarged text and touch input | Exercise all in-scope controls, including menus and hover-based desktop notices | Content remains reachable. Each control is identifiable and operable without hover, including dismissal. Apply company target-size and text criteria where mandatory. | NFR-019–NFR-021 |
| AC-022 | VoiceOver enabled | Search, choose a record, filter, page, inspect details, initiate contact and use an eligible export | Controls announce meaningful names and relevant states. Each journey can be completed without relying on sight. | NFR-021 |
| AC-023 | A recorded Windows 11 Edge baseline | Repeat Section 14 checks with mobile export both off and on, including a narrow desktop window | No change in desktop behavior, permissions, layout or exported record sets. Existing mouse, Tab and Enter operations remain available. | NFR-001–NFR-002, NFR-007, NFR-011, NFR-014 |
| AC-024 | **Proposed** zero matches on any exportable list | Attempt export | No export request or workbook. The user can clear the filters. | OQ-019 |
| AC-025 | **Proposed** separate empty, failed and invalid-file responses | Search or request an eligible workbook | A successful empty search is distinguishable from a failure. No invalid file is saved. A retry is available for a recoverable failure. | Section 12 |

## 16. High-Level Solution Alternatives

| Dimension | A. Responsive shared components — selected | B. Separate iPhone views — considered |
|---|---|---|
| How it works | Adapt the existing navigation, lists and details to available space. Share query logic and distinguish mobile behavior where required. | Give mobile users dedicated presentation components over common identity, data and business services. |
| Employee experience | Familiar fields and filters. Wide tables scroll locally. Suggestions fit the available width. | More freedom to tailor navigation and touch interaction. Every list field must still be available. |
| Reuse and business benefit | Reuse the existing tables, profiles and filtering rules. Reduce duplicate maintenance and functional drift. | Reuse models, APIs and filtering logic. Greater separation can reduce desktop presentation risk. |
| Limits and risk | Shared changes can affect Windows. Dense lists and overlays require touch, zoom and VoiceOver assessment. | Duplicate views increase maintenance and accessibility testing. Features can diverge between platforms. |
| Relative complexity | Expected to be lower for the shared read-only workflows. | Expected to be higher because both presentations need upkeep. |

**Decision DEC-023.** Option A best fits the common query and read-only workflows. Control differences include session history, return behavior, mobile exclusions and export scope. Both options require independent server enforcement. The choice does not confirm feasibility, a device detection method, a CSS breakpoint or unchanged backend capabilities.

## 17. Assumptions

| Classification | Working assumption or proposal | Validation |
|---|---|---|
| Business assumption | Existing page-specific permissions and data availability remain the comparison baseline. | Product and QA should agree on representative accounts and expected record IDs. |
| Technical assumption | The enterprise environment can supply trustworthy context for server-side mobile export decisions. | Security and API teams must establish available signals and gaps. A responsive width is a layout input only. |
| Technical assumption | Complete authorized match sets are available for cross-page export. | Verify server limits, missing identifiers, role membership and data changes between query and export. |
| Technical assumption | Approved mail, Teams and phone handlers are available on representative devices. | Check actual device policies and correct handoff destinations. |
| Proposed default | Retain up to ten recent people and ten recent groups per session, newest first and deduplicated. | Existing list behavior suggests this default. Only the session boundary was explicitly decided. |
| Proposed QA interpretation | Measure full search from submission to usable results. Count contact taps beginning with the target record visible, including any contact menu selection. | Confirm the QA protocol, including repeated timings and multi-number fixtures. |
| Proposed QA fixtures | Use the proposal's synthetic `abs'test tester user`, `test/sale@abc.com.cn` and `tester&market@abc.com.cn` cases plus long and similar names. | QA must provide records with known identities. Client validation alone cannot establish end-to-end lookup. |

## 18. Decision Log

The question numbers in this table are closed discovery items. Only explicit choices appear as decisions.

| Decision | Question | Confirmed outcome |
|---|---|---|
| DEC-001 | OQ-001 | Serve internal employees away from a computer. |
| DEC-002 | OQ-001 | Target iPhone Edge. |
| DEC-003 | OQ-001 | Preserve desktop lookup and filtering capabilities. |
| DEC-004 | OQ-001 | Subject mobile export to company security policy. |
| DEC-005 | OQ-002 | Support permitted email, Teams and phone handoffs. |
| DEC-006 | OQ-002 | Exclude saving contacts to the device address book. |
| DEC-007 | OQ-003 | Deliver controlled export in the first release, off by default until approved. |
| DEC-008 | OQ-004 | Use one mobile export switch and retain current restrictions. |
| DEC-009 | OQ-005 | Export all filtered matches across pages on iPhone, including group tables. |
| DEC-010 | OQ-005 | Leave desktop group export consistency for separate consideration. |
| DEC-011 | OQ-006 | Exclude group management and external administration workflows. |
| DEC-012 | OQ-007 | Reuse enterprise authentication and device admission policy. |
| DEC-013 | OQ-008 | Enforce the switch both in the application and on the server without changing Windows. |
| DEC-014 | OQ-009 | Security determines label requirements. Keep export off until confirmed and satisfied. |
| DEC-015 | OQ-010 | Keep recent records within the current login only. Clear on logout or expiry. |
| DEC-016 | OQ-011 | Retain read-only profile, photo, organization and group views. Exclude external edits. |
| DEC-017 | OQ-012 | Restore keyword, filters and a valid page when returning from details. |
| DEC-018 | OQ-013 | Keep all page-specific data columns and filters directly available in lists. |
| DEC-019 | OQ-014 | Cover supported company deployments in both orientations. Select devices during assessment. |
| DEC-020 | OQ-015 | Allow at most two taps to handoff. Exclude subsequent application activity. |
| DEC-021 | OQ-016 | Adopt the 95% two-second suggestion target including input delay and the three-second full-result target. Assess feasibility. |
| DEC-022 | OQ-017 | Require touch, enlarged text, clear labels, usable targets and core VoiceOver support. Company standards prevail. |
| DEC-023 | OQ-018 | Reuse components with responsive layouts, local wide-table scrolling and flexible suggestion width. Assess export security separately. |

## 19. Open Questions

These items can be investigated during assessment. Pending approval never authorizes mobile export.

| ID | Outstanding question | Owner and effect |
|---|---|---|
| OQ-019 | Should zero matching records suppress export entirely or permit a compliant empty workbook? | Product owner. Proposed AC-024 suppresses export. Neither outcome may export unfiltered data. |
| OQ-020 | Which labels, protection and permitted file destinations apply to each mobile workbook, and who may change the switch after approval? | Company security and operations. Required before activation. |
| OQ-021 | What policy applies when device origin cannot be established, the policy service is unavailable or the switch changes during a request? | Security and API owners. Resolve before accepting enforcement. Preserve both the iPhone prohibition and Windows access requirements. |
| OQ-022 | Which mandatory accessibility rules, text enlargement levels and target sizes govern acceptance? | Company accessibility owner and QA. Establish measurable checks for AC-021 and AC-022. |
| OQ-023 | When a phone browser reopens under enterprise SSO, what distinguishes a resumed session from a new one? | Identity team. Validate clearing behavior without retaining data across users or expired sessions. |

## 20. Deferred Decisions

- **Technical assessment** will establish the supported device matrix, QA network, representative workloads, sample counts and measurement protocol. Include a narrow deployed device, the oldest supported deployed combination and a current combination where available.
- **Security assessment** will establish device assurance, switch governance, enforcement capabilities and workbook compliance. The switch's scope, default and required enforcement are already decided.
- **Detailed design** will determine responsive layout mechanics, state storage and restoration, contact integration and accessible interactions. No particular implementation or dependency change is approved.
- **Separate desktop work** may address the group export discrepancy and other pre-existing display issues. The mobile decision does not authorize those changes.

## 21. Technical Assessment Handoff

| Assessment area | Evidence needed for a feasibility decision |
|---|---|
| Identity and routing | Supported iPhone Edge sign-in, callback, expiry and logout behavior. Verify no history exposure after a new login, including return navigation. |
| Mobile export security | Verify independent rejection of iPhone exports across all relevant server paths and the absence of local generation while off. Assess how the enterprise distinguishes requests and preserves Windows access. Document any unmet dependency explicitly. |
| Data and workbooks | Confirm deployed GET and POST contracts, count semantics at 200, complete selection across pages, stable identifiers, authorization, file validity and required labels. Include a filtered group-list case that differs on desktop. |
| Responsive usability | Demonstrate reachability of the last column, keyboard-open suggestions, contact actions, long values, dropdowns, notices, profile links and VoiceOver in both orientations. Check the known header and ACL discrepancies against expected field values. |
| State and performance | Determine how valid query context survives return navigation and data changes. Establish timings and resource use with realistic datasets and the agreed QA conditions. |
| Regression | Establish a Windows 11 Edge reference with the same accounts and data. Identify gaps between existing automated coverage and the acceptance criteria, especially browser navigation and real-device policy behavior. |

**Readiness verdict — READY FOR TECHNICAL ASSESSMENT.** The business scope and high-level direction are sufficiently defined to investigate feasibility. Security approval, technical feasibility, implementation authorization and release acceptance remain outstanding. If independent export enforcement cannot be demonstrated while preserving Windows behavior, report that gap for a product and security decision. Hiding controls alone cannot meet DEC-013.
