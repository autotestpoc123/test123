# Directory application design review — Round 1

**Reviewed 9 December 2026.** This review covers the Windows 11 and managed iPhone Edge design against commit `6f53b1e` and the working tree identified in the design. The existing Angular application can support one shared, horizontally scrollable table. Template inspection confirmed five group headers for four data cells and two personnel fields rendered as literal text. [Technical design](validated-design.md#L3)

## Findings

### DR-001 — Fresh sessions lack a verified sign-in entry point

- **Severity** — Blocker
- **Description** — The design assumes a managed device can start single sign-on and return to the requested record. The reviewed application no longer initiates that flow on its protected routes.
- **Supporting evidence** — The baseline used `AutoLoginPartialRoutesGuard` on seven directory routes. The working tree replaces each guard with `() => true`. Startup calls `checkAuth()`, and the Login button navigates to `/`. [Routes](../../src/app/app-routing.module.ts#L13) · [Startup](../../src/app/app.component.ts#L20) · [Login action](../../src/app/components/logout/logout.component.ts#L12) · [OIDC login behavior](https://www.angular-auth-oidc-client.com/docs/documentation/login-logout)
- **Potential impact** — A test with an existing session can pass while a fresh device fails to sign in or loses its original deep link.
- **Recommended resolution** — Restore explicit sign-in and deep-link return handling, or identify the deployed gateway that supplies both and verify its behavior. Require a clean-profile login, a real sign-out, and server-side denial for an unauthorized account.

### DR-002 — Filtered role exports have incompatible API contracts

- **Severity** — Blocker
- **Description** — The frontend and the companion backend proposal assign filtered workbook generation, authorization, and labeling to different components.
- **Supporting evidence** — The client fetches generic label metadata and generates the filtered workbook locally. That request carries no group or role. The backend proposal specifies a group- and role-scoped `POST`, while the executable mock test expects that request to return 404. The local writer adds label properties and implements no encryption. [Client service](../../src/app/service/group-members-export.service.ts#L21) · [Export branches](../../src/app/components/common/user-table/user-table.component.ts#L259) · [Backend proposal](../../group_filtered_excel_export_backend_design.md#L7) · [Mock expectation](../../mock-server/group-members-export.test.js#L38) · [Label properties](../../src/app/data/excel-label.ts#L22)
- **Potential impact** — A passing mock test leaves deployed compatibility unresolved. The metadata response cannot establish group-specific entitlement, enforce the member limit, or demonstrate any protection required beyond classification.
- **Recommended resolution** — Have the API and data owners select and version one contract. Specify who enforces group and role permissions, the authoritative member count, and the required file protection. Exercise allowed and denied exports against the deployed service and inspect the resulting workbook in an approved application.

### DR-003 — Directory history crosses the session boundary

- **Severity** — High
- **Description** — Recent directory records belong to shared browser storage keys and can be read before the app establishes the current identity.
- **Supporting evidence** — The services store user accounts and full group objects under the keys `user` and `group`. The home page reads those keys directly. The app shell gates the navigation bar on authentication, but renders the router outlet unconditionally. [User history writer](../../src/app/service/user.service.ts#L31) · [Group history writer](../../src/app/service/group.service.ts#L22) · [Local storage](../../src/app/service/local-storage.service.ts#L47) · [History reader](../../src/app/components/home-view/home-view.component.ts#L116) · [App shell](../../src/app/app.component.html#L2)
- **Potential impact** — A subsequent user of the same browser profile can see prior directory data even when the API correctly denies a fresh request.
- **Recommended resolution** — Read history only after establishing identity, scope it to that identity, and retain only the fields the recent-items view needs. Clear or migrate legacy unscoped entries. Test sign-out, session expiry, and switching between two accounts with populated history.

### DR-004 — Bearer-token routing lacks an origin check

- **Severity** — High
- **Description** — The interceptor decides where to attach the access token by matching substrings in the entire request URL.
- **Supporting evidence** — The predicate checks for `/api/` and excludes URLs containing `/version`. It does not compare the request's origin with the configured API origin before setting the authorization header. [Authorization interceptor](../../src/app/interceptor/oidc.authorization.interceptor.ts#L18)
- **Potential impact** — A request to an unrelated origin can qualify to receive the token. Deploying the intended API on the same origin leaves this predicate in effect.
- **Recommended resolution** — Resolve the request URL and compare its origin and API path with the approved base. Exempt the exact version endpoint. Cover approved API requests, the version endpoint, and unrelated origins in interceptor tests.

### DR-005 — Group notes bypass HTML sanitization

- **Severity** — High
- **Description** — The group detail view trusts HTML received from the API without an established upstream sanitization contract.
- **Supporting evidence** — The template binds `group.MailGroup.Notes` to `innerHTML` through `safeHtml`. The pipe calls `bypassSecurityTrustHtml` directly. [Group notes](../../src/app/components/group-view/group-view.component.html#L87) · [Trust bypass](../../src/app/pipes/safe-html.pipe.ts#L11) · [Angular security guidance](https://angular.dev/best-practices/security)
- **Potential impact** — If notes contain untrusted markup, it can alter content or links presented as part of the authenticated directory.
- **Recommended resolution** — Render notes as text or use Angular's sanitized HTML binding. Define the rich-text formatting the business needs and verify both its preservation and the removal of unsupported markup.

### DR-006 — Built API addresses and IIS routing can prevent device access

- **Severity** — High
- **Description** — The verified artifacts still target loopback, and the supplied SPA rewrite can mask an API routing error.
- **Supporting evidence** — The production bundle contained `http://localhost:8443`. The production-optimized QA bundle contained `http://localhost:7194`. Both packaged the IIS rule that rewrites unmatched paths to `/index.html`. The unfiltered export branch accepts any nonempty response blob. [Default API configuration](../../src/environments/environment.ts#L3) · [QA API configuration](../../src/environments/environment.qa.ts#L3) · [IIS rewrite](../../src/web.config#L5) · [Export response handling](../../src/app/components/common/user-table/user-table.component.ts#L272)
- **Potential impact** — On an iPhone the compiled address points to the phone. If a same-origin API request reaches the SPA fallback, version lookup can receive HTML and export can save an HTML response as an Excel file.
- **Recommended resolution** — Verify the device-reachable HTTPS API base in the delivered artifact and establish API routing precedence over the SPA fallback. Gate release on version JSON, correct authorization status codes, and successful validation of a workbook. Reject unexpected responses before saving.

### DR-007 — The packaged content security policy blocks photo rendering

- **Severity** — High
- **Description** — The photo service and the packaged image policy disagree about the URL scheme used to display a downloaded photo.
- **Supporting evidence** — The service creates a `blob:` URL for the JPEG. The packaged directive is `img-src 'self' data: https:`. A loopback check using that header and a synthetic JPEG in headless desktop Edge 158 produced an `img-src` violation and an image load error. [Photo service](../../src/app/service/user-photo.service.ts#L167) · [Image policy](../../src/web.config#L41) · [Avatar binding](../../src/app/components/common/user-avatar/user-avatar.component.html#L5) · [Full-size preview](../../src/app/components/user-view/user-view.component.html#L107)
- **Potential impact** — A successful photo request can still yield a missing avatar or an empty preview. Request counts alone would miss this failure.
- **Recommended resolution** — Use a rendering path compatible with the approved policy. Verify a decoded image with nonzero dimensions in both the row avatar and the full-size preview on desktop and managed iPhone Edge.

### DR-008 — Superseded requests can update the current view

- **Severity** — High
- **Description** — Full searches subscribe independently. The group detail component also retains its router subscription after the view is destroyed.
- **Supporting evidence** — In a controlled run, search B completed before search A. A's later response replaced B's rows while the current query remained B. The export filename uses that current query. The group detail component subscribes with a destruction subject but has no destruction hook to signal it. [Search subscription](../../src/app/components/home-view/home-view.component.ts#L91) · [Export filename](../../src/app/components/home-view/home-view.component.html#L7) · [Group lifecycle](../../src/app/components/group-view/group-view.component.ts#L31)
- **Potential impact** — The page can show or export the wrong records under the current search name. Leaving group detail can also leave request-producing subscriptions active.
- **Recommended resolution** — Tie requests to the current route parameters, discard superseded results, and release subscriptions on destruction. Invalidate pending saves when the group or account changes. Cover reversed response order and navigation before save.

### DR-009 — Group identity, roles, and owner counts lack a consistent mapping

- **Severity** — Medium
- **Description** — A column-binding fix alone cannot establish which group a row represents, whose role it shows, or how many owners it has.
- **Supporting evidence** — `MyRoles` is optional. Profile aggregation compares group display names when adding owned and moderated groups. Two different group addresses with the same name produced one row in a controlled run. All three mock groups display a positive owner count through the `Owners` fallback, while the spreadsheet mapping exports zero when `OwnersDN` is absent. [Role model](../../src/app/data/mail-group-full.ts#L13) · [Profile aggregation](../../src/app/components/user-view/user-view.component.ts#L115) · [Displayed owner count](../../src/app/components/common/group-table/group-table.component.html#L87) · [Exported owner count](../../src/app/components/common/group-table/group-table.component.ts#L174) · [Group fixtures](../../mock-server/fixtures/groups.json)
- **Potential impact** — Distinct groups can disappear from a profile, and a spreadsheet can disagree with the visible directory for the same group.
- **Recommended resolution** — Define whose role appears on another person's profile, merge by a stable group identifier, and share the owner-count rule between the table and spreadsheet. Test duplicate display names and each supported owner representation.

### DR-010 — Dataset replacement can leave a table on an empty page

- **Severity** — Medium
- **Description** — Sharing one filtered collection across rows, count, and pagination still leaves the current page out of range when the dataset shrinks.
- **Supporting evidence** — Replacing 16 groups on page two with one group left the count at one, zero rows visible, and the paginator hidden. The group paginator also supplies no numeric-button limit, while the personnel paginator sets `maxSize` to three. [Group input and state](../../src/app/components/common/group-table/group-table.component.ts#L99) · [Group paginator](../../src/app/components/common/group-table/group-table.component.html#L123) · [Personnel paginator](../../src/app/components/common/user-table/user-table.component.html#L236)
- **Potential impact** — Users can lose access to a valid result and to the control needed to return to it. Large result sets can also push pagination controls outside a narrow viewport.
- **Recommended resolution** — Reset or clamp the page when its dataset changes and bound the visible page links. Test replacement from page two and operation of a many-page result at 320 CSS pixels.

### DR-011 — Keyboard actions and Teams recipients have acceptance gaps

- **Severity** — Medium
- **Description** — The design's keyboard and special-character checks leave gaps in export, suggestion selection, and handoff to Teams.
- **Supporting evidence** — Personnel export uses an `aria-hidden` click target. The custom suggestion handler tracks a selected person and cycles the down-arrow index modulo ten. Both Teams links interpolate the mailbox directly into a query string. With the design's ampersand-address example, the parsed recipient is truncated. [Export controls](../../src/app/components/common/user-table/user-table.component.html#L19) · [Suggestion selection](../../src/app/components/common/navigation-bar/navigation-bar.component.ts#L147) · [Table Teams link](../../src/app/components/common/user-table/user-table.component.html#L193) · [Profile Teams link](../../src/app/components/profile-view/profile-view.component.html#L272)
- **Potential impact** — Keyboard or VoiceOver users can miss an action or group suggestion. A successful directory lookup can still hand the wrong recipient to Teams.
- **Recommended resolution** — Use named buttons and links, give people and groups one selection mechanism, and encode the mailbox as a query value. Test group-only and mixed suggestions, keyboard export, and the actual recipient delivered to Teams.

### DR-012 — Performance acceptance omits the unbounded group workbook

- **Severity** — Medium
- **Description** — Ordinary group export generates a workbook synchronously from the entire group array. Its workload is independent of the displayed page size and the role-report member limit.
- **Supporting evidence** — The group component passes every input group to the local Excel writer. The writer flattens the rows, builds a worksheet, and calls `XLSX.write` before saving. P4 measures filtering and first paint, while its export comparison checks row sets. [Group export](../../src/app/components/common/group-table/group-table.component.ts#L166) · [Workbook generation](../../src/app/service/download-excel.service.ts#L17) · [P4 criteria](validated-design.md#L82)
- **Potential impact** — A phone can pass table-interaction checks yet stall or fail during the largest supported group export.
- **Recommended resolution** — Add that export to P4. Agree on a representative maximum with the data owner, then measure time to file readiness and successful delivery on the oldest supported device. Use those results to decide whether an export limit or another generation path is warranted.

### DR-013 — The baseline commit alone cannot reproduce the reviewed artifact

- **Severity** — Low
- **Description** — The review baseline includes working-tree changes whose exact contents are not captured by the named commit.
- **Supporting evidence** — At review time Git reported the lockfile, the group-role export service, and relevant regression specs as untracked. The baseline commit also used a different route guard. [Baseline declaration](validated-design.md#L3) · [Role-export service](../../src/app/service/group-members-export.service.ts) · [Filter regression spec](../../src/app/components/common/user-table/user-table-filter.spec.ts) · [Release evidence requirements](validated-design.md#L86)
- **Potential impact** — CI, another reviewer, or a rollback can produce an artifact with different authentication behavior, dependencies, or tests.
- **Recommended resolution** — Record an immutable source revision or manifest, the effective configuration, and the artifact identifiers for the baseline, QA candidate, and rollback target.

## Verification and remaining work

- Both the production build and the production-optimized QA build (`qa,production`) passed. Both produced a 1.80 MB initial bundle against the 1.50 MB warning budget and reported a CommonJS warning for `file-saver`.
- All 135 Karma specs passed in headless desktop Edge. The separate mock export test also passed. Application Angular diagnostics and spec TypeScript diagnostics were clean. A separate standalone AOT check over the spec roots reported 144 template diagnostics. The configured Karma run uses JIT.
- The outstanding device and deployment checks are managed-iPhone SSO and account switching, authorization against the deployed API, policy-controlled Excel delivery, VoiceOver, and performance with representative data. [Design acceptance criteria](validated-design.md#L73)

## Recommendation

**Revise and resubmit.** Retain the shared-table approach. Resolve the authentication and export contracts, then revise acceptance criteria to cover the reproduced failures.
