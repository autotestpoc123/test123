# Directory on iPhone Edge — Technical Assessment

**Assessment date** 28 December 2026 · **Repository** `ui` · **Working tree based on** `6f53b1e` · **Verdict** **REQUIRES PROOF OF CONCEPT**

## 1. Executive Summary

**RECOMMENDATION** — Retain the shared Angular application for lookup, profiles, groups and contact actions. Use responsive layout for space and an authenticated application context for differences in behavior. Keep the existing Windows paths intact. Prefer server-authorized, server-produced mobile workbooks if an existing enterprise service can meet the selection and protection rules, or extend the owning API only where that capability is missing.

The [requirement matrix](#5-requirement-feasibility-matrix) identifies **22** requirements feasible with changes, **14** conditional on specified prerequisites, **17** requiring a proof of concept and **3** with insufficient evidence. These counts cover FRs and NFRs only. The three evidence gaps concern enterprise admission policy, workbook protection and the deployed device inventory.

The decisive question is whether the server can distinguish an otherwise eligible iPhone request from an equivalent Windows request on **every** export path. If both present the same trusted evidence, the server must make the same decision for both. Allowing both violates NFR-006. Denying both violates NFR-001/002/007. **Client-only enforcement is NOT FEASIBLE UNDER CURRENT CONSTRAINTS.** Availability of stronger enterprise evidence remains unknown. Prove this distinction first, including the default-off case and old clients.

| Decision area | Assessment | Basis |
|---|---|---|
| Lookup and read-only details | Feasible with focused UI changes, subject to device checks | The routed components, DTOs, filters, role lists, photos and most links exist. No new read API is justified by layout alone. |
| Session privacy and return | Conditional | History persists under shared browser keys. Router events reset filters. Identity must define continuity after SSO and restore. |
| Controlled export in release one | Requires proof of concept | Two tables generate workbooks in the browser. Role lists request files. The supplied API source establishes neither device assurance nor export enforcement. |
| Reachability, contact, accessibility and timing | Pending real-device evidence | Keyboard geometry, approved app handlers, VoiceOver, managed downloads and latency cannot be inferred from the templates. |

**VERIFIED FACT** — In isolated calls, filtering 100 groups to five still passed 100 rows to the workbook service. The role handler passed a nonempty HTML response to the stubbed save function. The tests used synthetic records and stubs. These results identify the Windows baseline and a validation gap. They do not establish deployed responses.

**PENDING VALIDATION** — The current tree cannot establish safety or capacity for the complete release. Default-off is mandatory. Shipping just the read experience would change DEC-007 and DEC-013 and requires an explicit business decision.

## 2. Assessment Scope

[Confirmed requirements](requirements.md) §§8–15 and decisions DEC-001 through DEC-023 take precedence over the [original proposal](proposal.md). The consolidated draft still awaits product sign-off. This assessment covers all 35 FRs, 21 NFRs, six business outcomes and their Windows constraints. AC-001 through AC-023 are specifications. AC-024 and AC-025 remain proposals. OQ-001 through OQ-018 are closed.

The review covers the current files, including existing staged, unstaged and untracked work. A checkout of the base commit alone will differ. I inspected the global and project `AGENTS.md`, `CLAUDE.md`, manifests, installed modules, live call sites, tests and deployment fragments. Current code takes precedence over historical notes, including the Angular 19 description in `CLAUDE.md`. No implementation, package installation, configuration change or live activation is part of this assessment.

| Evidence label | Meaning in this report |
|---|---|
| **VERIFIED FACT** | Present in this tree or observed in the bounded local checks in §14. Static evidence establishes code paths only. |
| **DOCUMENTED CAPABILITY** | Supported by the linked vendor, project or standards documentation. |
| **TECHNICAL ASSUMPTION** | A premise used to evaluate an option. It can change the decision. |
| **PENDING VALIDATION** | Requires an owner, environment, measurement or experiment that is still outstanding. |
| **RECOMMENDATION** | Engineering judgment for consideration. No approval or execution is implied. |

**Unavailable evidence** includes the complete Directory API project and release revision, actual controller inventory and API specification, data stores and access policies, deployment pipeline and environment overrides, enterprise identity and device configuration, security labeling service, fleet inventory, accessibility policy, representative QA data, network traces and managed devices. No production or QA system was accessed. No credentials or employee data are needed in this report.

## 3. Existing Architecture

**VERIFIED FACT** — `src/main.ts` bootstraps the non-standalone `AppModule` with `platformBrowserDynamic`. `src/app/app.module.ts` declares the shared views and pipes, enables zone-based change detection and supplies DI interceptors. `src/app/app.component.html` gates the navigation bar on authentication and renders notifications and a router outlet. Reactive state is predominantly component fields, RxJS streams, service instances, a shared `profile` object and browser storage.

```mermaid
flowchart LR
    A[AppModule and AppComponent] --> B[ConfigService and OIDC]
    B --> V[Version lookup and enterprise sign-in]
    A --> N[NavigationBarComponent]
    A --> R[Guarded business routes]
    R --> H[HomeView]
    R --> U[UserView and ProfileView]
    R --> G[GroupView]
    N --> T[Shared tables and filters]
    H --> T
    U --> T
    G --> T
    H --> L[LocalStorageService]
    T -->|People and group lists| X[DownloadExcelService and XLSX]
    T -->|Role event| G
    G -->|Role file request| S[Angular data services]
    N --> S
    H --> S
    U --> S
    S --> I[HttpClient and DI interceptors]
    I --> D[Configured API origin]
    G -->|Response Blob| F[FileSaver]
    X --> F
```

The diagram shows client dependencies. `D` denotes a configured destination. The Express mock and C# source fragments do not establish the deployed implementation. The following evidence keys identify the affected modules in §5. Component paths include adjacent templates and styles.

| Key | Repository evidence and current responsibility |
|---|---|
| E1 | `src/app/app-routing.module.ts` guards home, `search`, `search/:filter`, `user`, `user/:id`, `group`, `group/:id` and `advancedsearch` with `AutoLoginPartialRoutesGuard`. Callback, error and logout routes are public. Same-URL navigation uses `reload`. `SearchResultViewComponent` is declared but the search routes target `HomeViewComponent`. |
| E2 | `src/app/service/config.service.ts` → `ConfigService.loadConfig()` reads `Environment` from `URL_VERSION`. `src/app/auth/auth-config-http.module.ts` creates `StsConfigHttpLoader`. `src/app/auth/auth-config.qa.ts` and `auth-config.ts` select code flow, silent renewal and refresh tokens. `src/app/app.component.ts` calls `checkAuth()`, handles OIDC events and populates `src/app/service/auth.service.ts`. |
| E3 | `src/app/interceptor/oidc.authorization.interceptor.ts` and `src/app/interceptor/custom-request-interceptor.service.ts` supply token waiting, request headers, loading and error handling. `src/app/service/notification.service.ts` and `src/app/components/common/notification/` own notices. See §6. |
| E4 | `src/app/components/common/navigation-bar/navigation-bar.component.ts` and `.html` own the custom typeahead, category links, selected person and Enter handling. `src/app/service/search.service.ts` supplies `quickSearchEx()` and the people-only `quickSearch()` adapter. |
| E5 | `src/app/components/home-view/home-view.component.ts` selects history or full results, reads `filter`, `showPeople` and `showOthers`, and calls `loadSearchExResult()` or `loadHistory()`. The template supplies context-specific table inputs. |
| E6 | `src/app/components/common/user-table/user-table.component.ts` defines `UserTableComponent`, `ServerExportRole`, `onExportClick()`, `exportUser()` and `onClickUserRow()`. `src/app/pipes/filter-users.pipe.ts` defines `UserFilters` and `FilterUsersPipe.transform()`. |
| E7 | `src/app/components/common/group-table/group-table.component.ts` defines `GroupTableComponent.exportGroup()`. `src/app/pipes/filter-groups.pipe.ts` defines `GroupFilters` and `FilterGroupsPipe.transform()`. |
| E8 | `src/app/components/user-view/user-view.component.ts` loads self or another person, merges group lists in `populateMyGroups()` and owns the photo dialog. `src/app/components/profile-view/profile-view.component.ts` and `src/app/components/common/org-user-item/` implement details, phones and organization links. |
| E9 | `src/app/components/group-view/group-view.component.ts` owns `seeMoreClick()`, `canExportGroup`, `exportRole()` and `notifyExportError()`. Its template binds five independent role tables. `src/app/service/group.service.ts` defines `GroupExportRole`, `GroupExportSelection`, `getGroupByEmail()` and `exportGroupMembers()`. |
| E10 | `src/app/service/user.service.ts` and `group.service.ts` write through `src/app/service/local-storage.service.ts`. `setUserArrayObj()` and `setGroupArrayObj()` move revisits to the front. `src/app/data/profile.ts` exports a mutable singleton. `src/app/components/logout/logout.component.ts` offers navigation back to login. |
| E11 | `src/app/service/user-photo.service.ts` handles retrieval, queuing, caching and URL ownership. `src/app/components/common/user-avatar/user-avatar.component.ts` uses lazy observation or eager loading. `backendApi/photoController.cs` contains `PhotoController.GetPhoto()`. |
| E12 | `src/app/service/download-excel.service.ts` creates or saves workbooks. `src/app/data/excel-label.ts` handles optional metadata. `src/app/service/group-members-export.service.ts` is a separate GET and metadata helper with no active component caller found. |
| E13 | `src/app/data/constants.ts`, `id-validation.ts`, `quick-search-result.ts`, `user-full.ts` and `mail-group-full.ts` define URL assembly, ID checks and read models. `backendApi/Program.cs`, `backendApi/appsettings.json` and `mock-server/index.js` provide different, partial server evidence. |
| E14 | `src/index.html`, `src/styles.css`, `angular.json`, `src/environments/` and `src/web.config` establish the viewport, global overflow, bundle, API origin and intended IIS behavior. |

## 4. Technology Stack and Version Analysis

**VERIFIED FACT** — Compared `package.json`, `package-lock.json` and installed package manifests. Ranges in the manifest do not always equal the resolved versions.

| Layer | Evidence | Assessment |
|---|---|---|
| Angular | Core/common/compiler 21.2.25, CLI and application builder 21.2.29, Material/CDK 21.2.14 declared | Preserve NgModule, built-in template control flow, forms and `provideZoneChangeDetection()`. CDK clipboard is imported. Material installation does not imply Material tables. |
| Language and runtime | TypeScript 5.9.3, RxJS 7.8.2, Zone.js 0.15.1, local Node 24.14.1 | `tsconfig.json` enables strict checking and strict templates, ES2022 and bundler resolution. Retain typed DTO unions, narrow dynamic fields from `unknown` and use existing RxJS operators. |
| UI | Bootstrap 5.3.8, ng-bootstrap 20.0.0, ngx-bootstrap 21.2.2, angular-auth-oidc-client 19.0.2 | Installed peer ranges admit these Angular and RxJS versions. Typeahead, ng-bootstrap pagination/popovers and the globally loaded Bootstrap bundle have different interaction lifecycles. Test them together. |
| Files and utility packages | `xlsx` resolves to `@e965/xlsx` 0.20.3, FileSaver 2.0.5. The manifest includes typedjson, underscore, jQuery, print-js, datejs, Bootstrap Icons and Font Awesome. | Preserve formula-safe cell values, number strings, schemas and existing desktop downloads. No upgrade required by the proposed UI work. |
| Verification | Karma 6.4.4, Jasmine core 5.1.2, Chrome launcher, Node test runner and Express mock | `angular.json` uses the Karma builder. Test styles/scripts differ from production. Browser and managed-device coverage must be assessed separately. |
| .NET | Installed SDK 10.0.401. `tools/photo-thumbnail-cache-regression/Regression.csproj` and `tools/photo-thumbnail-compare/ThumbnailCompare.csproj` target `net8.0` with MagicScaler 0.15.0 and SkiaSharp 4.153.1. The comparison project also references ImageSharp 3.1.11. | **INSUFFICIENT EVIDENCE** for the API target framework, C# version, deployed runtime and NuGet graph. No API `.csproj` or solution was found. The photo tools cannot establish those versions. |

**DOCUMENTED CAPABILITY** — The installed Node, TypeScript and RxJS versions fit [Angular 21 compatibility ranges](https://angular.dev/reference/versions). Angular lists a 2025-10-20 browser baseline for v21. Device management, downloads and app handoffs still require separate checks.

**VERIFIED FACT** — `angular.json` builds to `dist/cod-fd-ui`, includes `src/web.config` and defaults to production with hashed output and initial bundle budgets of 1.5 MB warning and 2 MB error. `npm run deploy` only invokes a production build. IIS rules rewrite missing files/directories to `index.html`, disable index caching and specify CSP, HSTS and other headers. No CI workflow, pipeline definition, container deployment, environment substitution step or actual release topology was identified in the supplied tree.

**PENDING VALIDATION** — `environment.ts` sets `production: false` and HTTP localhost port 8443 even for the default build input. QA points to HTTP localhost 7194 and local to 7195. The configured UAT replacement `src/environments/environment.uat.ts` is absent. `proxy.config.json` targets HTTPS localhost 7195, while `mock-server/index.js` starts an HTTP listener. The start script does not select this proxy. On a phone, loopback denotes the phone. Obtain the real HTTPS artifact configuration, certificates, callback registration, origins, proxy rules and API routing before device trials. Do not infer that production actually uses these local values.

## 5. Requirement Feasibility Matrix

The [evidence keys in §3](#3-existing-architecture) name the affected modules. Each row gives existing support, the necessary change, limiting dependency and failure mode, relative complexity, validation and a feasibility judgment. **S** means a localized change, **M** coordinated work across components, **L** cross-cutting or external integration. Confidence estimates the strength of the judgment, independent of delivery effort. A high-confidence gap can still require a PoC. The final column references §§14 and 17 through the acceptance or experiment IDs.

**FEASIBLE AS IS** applies only to the bounded capability named. **FEASIBLE WITH CHANGES** has a known path in this stack. **CONDITIONALLY FEASIBLE** depends on a stated prerequisite. **REQUIRES PROOF OF CONCEPT** needs experimental evidence before selecting or accepting the approach. **NOT FEASIBLE UNDER CURRENT CONSTRAINTS** denotes a conflict such as client-only enforcement. **INSUFFICIENT EVIDENCE** denotes missing facts that prevent a more specific conclusion.

### Business outcomes

| ID | Requirement and current support | Required change | Dependency and risk | Size | Feasibility | Confidence | Validation |
|---|---|---|---|---|---|---|---|
| BR-001 | **Mobile access** · Guarded web app E1–E5 | Adapt navigation and session handling | Managed HTTPS and SSO may block access | L | CONDITIONALLY FEASIBLE | Medium | AC-002, AC-003 |
| BR-002 | **Find a colleague** · Search, profiles, links E4–E8 | Fit suggestions and validate contact targets | Ambiguous IDs or handlers can misdirect | M | REQUIRES PROOF OF CONCEPT | Medium | AC-001, AC-004, AC-005 |
| BR-003 | **Check group membership** · Membership and roles E7–E9 | Keep conditional data and touch disclosure | Withheld lists could appear empty | M | CONDITIONALLY FEASIBLE | Medium | AC-007, AC-008 |
| BR-004 | **Lookup parity** · Shared filters E4–E7 | Preserve all fields, filters and valid return pages | Completeness and field mapping determine parity | L | FEASIBLE WITH CHANGES | High | AC-003 through AC-006, AC-009 |
| BR-005 | **Independent export control** · Local and server paths E6, E7, E9, E12 | Govern every export independently of read | Device evidence, legacy routes and labels unresolved | L | REQUIRES PROOF OF CONCEPT | High | AC-012 through AC-018 |
| BR-006 | **Contact and resume** · Links and routed search E4–E9 | Bound contact taps and restore the right list quickly | Handler policy, device speed and session continuity | L | REQUIRES PROOF OF CONCEPT | Medium | AC-001, AC-009, AC-019, AC-020 |

### Contact and controlled export

| ID | Requirement and current support | Required change | Dependency, constraint and risk | Size | Feasibility | Confidence | Required validation |
|---|---|---|---|---|---|---|---|
| FR-001 | **Permitted contacts** · E6, E8 show account-specific contacts | Normalize optional fields and keep permitted values readable | API field authorization and scalar phones. Risk of missing or extra values | M | FEASIBLE WITH CHANGES | High | AC-001 with COD, global and missing data |
| FR-002 | **Email** · E6, E8 use `mailto:` | Require a valid permitted address and encode it correctly | Approved mail handler and alias accuracy | S | CONDITIONALLY FEASIBLE | Medium | AC-001 with special characters and disabled mail |
| FR-003 | **Teams** · E6, E8 check Teams flag and use `Mail` | Verify account mapping and approved deep link | Mail alias may differ from UPN. Wrong tenant or handler | M | REQUIRES PROOF OF CONCEPT | Medium | AC-001, POC-05 with alias differing from UPN |
| FR-004 | **Phone** · E6 dropdown and E8 links use `ciscotel:` | Normalize individual numbers and use approved dialer | Mobile scheme, extensions and policy may prevent handoff | M | REQUIRES PROOF OF CONCEPT | Medium | AC-001, POC-05 with scalar and multiple numbers |
| FR-005 | **First-release export** · E6, E7, E9, E12 have separate export paths | Deliver one controlled capability in release one | Independent denial and compliant delivery unproved | L | REQUIRES PROOF OF CONCEPT | High | AC-012 through AC-018, POC-01/02/03 |
| FR-006 | **Default off** · No mobile default found in E2, E6–E9 | Start disabled before resolution and on stale or missing mobile policy | Must identify platform without disabling Windows | M | CONDITIONALLY FEASIBLE | Medium | AC-012 cold start, timeout and resume |
| FR-007 | **Security approval** · E12 supports optional metadata only | Bind activation to approved controls and authorized operator | Security evidence and governance absent. Premature enablement | L | CONDITIONALLY FEASIBLE | Medium | AC-014, audit rejected activation, OQ-020 |
| FR-008 | **One switch** · E6/E7 icons and menus, E9 five roles | Use a single authoritative decision at all entries and execution paths | A missed handler or cached menu can drift | M | FEASIBLE WITH CHANGES | High | AC-012, AC-015, enumerate all contexts in §9 |
| FR-009 | **Existing eligibility** · E6 limits the export control by filtered count. E9 checks original total | Revalidate rights, available list and correct threshold at execution | Server count, field and role truth required. Filtering cannot lift a ban | L | CONDITIONALLY FEASIBLE | Medium | AC-016, AC-018, denied user and changed role |
| FR-010 | **Exact filtered export** · E6 filters, E7 exports source, E9 selects IDs | Use exact mobile matching identities for the active list | Stable keys and snapshot needed. Zero or stale selection must never widen | L | REQUIRES PROOF OF CONCEPT | High | AC-015, AC-017, POC-02, 100 → 5 |
| FR-011 | **All pages** · E6/E7 filter before slicing. E9 sends all selected IDs | Use the unsliced set and establish completeness | Hidden server caps or missing pages can truncate output | M | CONDITIONALLY FEASIBLE | Medium | AC-015 from both pages, above-limit probe in POC-02 |
| FR-012 | **Hide Create** · E8 shows Create group for non-global profiles | Omit mobile create action | Stable UI context required. Narrow Windows must retain it | S | FEASIBLE WITH CHANGES | High | AC-011, AC-023, self and other |
| FR-013 | **Hide Leave** · E7/E9 include Leave | Suppress list and detail branches including disabled variants | Existing mutually exclusive Email branch must not grant a new action | S | FEASIBLE WITH CHANGES | High | AC-011 static member and nonmember |
| FR-014 | **Exclude administration** · E9 has Join/Edit/Delete links and placeholders | Remove mobile administration controls and triggers | Preserve allowed read information and email across group types | S | FEASIBLE WITH CHANGES | High | AC-011 static, auto, global |
| FR-015 | **Hide disabled exports** · E5–E9 use independent display flags | Hide all export entries and empty menus reactively | Policy freshness and open views. Stale UI can expose entries | M | FEASIBLE WITH CHANGES | High | AC-012 switch off with open menu and restored tab |
| FR-016 | **Block local generation** · E6/E7 call E12 directly | Block mobile generation before serialization and prevent stale execution | Trustworthy context, already loaded code and revocation timing | L | REQUIRES PROOF OF CONCEPT | High | AC-012, POC-01 with instrumented writer and save calls |

### Session, profile, navigation and lists

| ID | Requirement and current support | Required change | Dependency, constraint and risk | Size | Feasibility | Confidence | Required validation |
|---|---|---|---|---|---|---|---|
| FR-017 | **Recent records** · E5/E10 read and deduplicate shared objects | Scope both feeds to the employee and load authorized summaries | Stable identity and safe rehydration. Risk of cross-user display | M | FEASIBLE WITH CHANGES | High | AC-010 revisit, duplicate and account switch |
| FR-018 | **Current login only** · E2/E10 persist beyond login | Bind history to a verifiable login instance and invalidate it on termination | OQ-023 and SSO continuity. Tab lifetime can exceed login | L | REQUIRES PROOF OF CONCEPT | High | AC-010, POC-04, same user new login |
| FR-019 | **Read-only profile** · E8 and E13 expose conditional `FullUser` sections | Reflow without dropping authorized fields | Account-specific optional fields and long values can be clipped | M | FEASIBLE WITH CHANGES | High | AC-007 compare every visible section by account |
| FR-020 | **Avatars and preview** · E8/E11 eager photo, lazy avatars and modal | Keep request ownership, add accessible focus and dismissal | Photo availability, cache lifetime, rotation and late results | M | FEASIBLE WITH CHANGES | High | AC-007, AC-022, missing photo and rapid navigation |
| FR-021 | **Reporting relationships** · E8 expands direct, co-direct and contingent lists | Use labeled controls with announced expanded state | Large trees and conditional relationships can degrade response | M | FEASIBLE WITH CHANGES | High | AC-007, AC-021, 10 vs 11 reports |
| FR-022 | **Linked colleagues** · E8 `OrgUserItemComponent` links via Mail or MSID | Keep fallback, suppress invalid links and retain origin | Stable ID and encoded routing. Duplicate names can misdirect | S | FEASIBLE WITH CHANGES | High | AC-007, AC-009 with nested profiles and missing Mail |
| FR-023 | **Groups and My Groups** · E8 merges membership, owner and moderator groups | Preserve permitted tabs and originating list on return | Name-based merging risks collisions. Existing new-tab behavior matters | M | CONDITIONALLY FEASIBLE | Medium | AC-007, AC-009, same-name groups and self |
| FR-024 | **Exclude profile maintenance** · E8 conditionally exposes Edit photo | Exclude edit and maintenance actions in mobile context | Distinguish informational links from maintenance. Keep preview | S | FEASIBLE WITH CHANGES | High | AC-011, AC-023 on own and other profiles |
| FR-025 | **Restore keyword** · E1/E4/E5 keep route keyword but clear input | Restore exact mobile keyword without synthetic resubmission | Deferred tab reset and same-URL reload can overwrite it | M | FEASIBLE WITH CHANGES | High | AC-009 with typed, pasted and category searches |
| FR-026 | **Restore filters** · E6/E7 reset filters on router events | Save typed filters by origin, table and role before reset | Concurrent tables, nested visits and new searches can mix state | M | FEASIBLE WITH CHANGES | High | AC-009 two filters per applicable table, Back/Forward |
| FR-027 | **Restore page** · E6/E7 own page and 15-row page size | Restore valid page after fresh results and filters | Ordering of data arrival and resets risks page 1 | M | FEASIBLE WITH CHANGES | High | AC-009 restore page 3, rotate and revisit |
| FR-028 | **Invalid page recovery** · E6/E7 setters do not clamp page | Clamp after filtering, keep criteria at zero | A temporary loading array could erase the intended page | S | FEASIBLE WITH CHANGES | High | AC-009 shrink to 1, then zero and refill |
| FR-029 | **All page columns** · E6/E7 render context-dependent columns | Keep full inventory and correct mobile cell mapping | Duplicate Title and differing ACL flags. Desktop corrections excluded | M | FEASIBLE WITH CHANGES | High | AC-003, AC-005 with distinct Title/Division and ACL cases |
| FR-030 | **Filter combinations** · E6/E7 combine filters before pagination | Preserve predicates and reset page on actual input changes | Paste, clear and composition can bypass keydown. Mutated filter objects | M | FEASIBLE WITH CHANGES | High | AC-005, AC-006 by ID and count, including blanks |
| FR-031 | **In-list field access** · E6/E7 expose values directly in tables | Wrap long text and keep every field reachable in place | Clipping or hidden columns could force detail navigation | M | FEASIBLE WITH CHANGES | High | AC-003, AC-021, inspect last column at large text |
| FR-032 | **Page permissions** · E4–E9 vary fields, actions and role visibility | Apply exclusions alongside page inputs and access rules | Server entitlements and absent fields. Shared defaults may widen access | M | CONDITIONALLY FEASIBLE | Medium | AC-005, AC-008, AC-011, AC-018 negative fixtures |
| FR-033 | **Local table scrolling** · E6/E7/E14 overflow on tables and ancestors | Bound one scroll area per table and align semantic cells | Nested scrolling and clipped phone menus on iOS | M | REQUIRES PROOF OF CONCEPT | Medium | AC-003, AC-006, POC-06 at both edges |
| FR-034 | **Responsive suggestions** · E4/E6 custom 800 px suggestions | Fit panel, anchor and height to visible area with keyboard | Library placement, wrapped names and selection races | M | REQUIRES PROOF OF CONCEPT | Medium | AC-004, POC-06 type, paste, rotate and select |
| FR-035 | **Group details and roles** · E4/E7/E9 group links, detail and five roles | Keep permitted lists, explanations and touch disclosure | Real role availability, delayed response and missing membership | M | CONDITIONALLY FEASIBLE | Medium | AC-004, AC-008, withheld and exactly 200 cases |

### Non-functional constraints

| ID | Requirement and current support | Required change | Dependency, constraint and risk | Size | Feasibility | Confidence | Required validation |
|---|---|---|---|---|---|---|---|
| NFR-001 | **Windows export parity** · E6/E7/E9/E12 desktop paths exist | Preserve contracts, eligibility and record sets | Actual desktop reference required. Shared filtering may alter output | M | CONDITIONALLY FEASIBLE | Medium | AC-013, AC-023 including original 100 |
| NFR-002 | **Switch isolation** · No mobile policy branch in E2/E9 | Isolate Windows from switch and mobile policy outages | Unknown origin may create false denials | L | REQUIRES PROOF OF CONCEPT | High | AC-013, AC-023, POC-01 with unavailable policy |
| NFR-003 | **Enterprise SSO** · E1/E2 guards and OIDC code flow | Reuse existing identity, validate QA redirects and renewal | Registered origins, browser cookies, identity policy and TLS | M | CONDITIONALLY FEASIBLE | Medium | AC-002, POC-04 sign-in, renewal and deep link |
| NFR-004 | **Existing admission rules** · E1 defers to enterprise sign-in | Leave admission unchanged and isolate export checks | Effective tenant/device rules unavailable | M | INSUFFICIENT EVIDENCE | Low | AC-002 policy-allowed and denied devices, compare identity logs |
| NFR-005 | **Read and export separation** · E1 guards routes, E9 checks size | Authorize each export separately from reading | API ownership and resource permissions. Risk of blocking read or granting file | L | CONDITIONALLY FEASIBLE | Medium | AC-002, AC-018 read-allowed/export-denied account |
| NFR-006 | **Independent server denial** · E9 expects GET and POST. E13 lacks server implementation | Enforce mobile denial at every file-producing boundary | Trusted device context and route inventory missing | L | REQUIRES PROOF OF CONCEPT | High | AC-013 direct authorized QA requests, POC-01 |
| NFR-007 | **Windows enforcement parity** · E9 uses shared role paths on Windows | Maintain trusted Windows decision independently | Same trusted inputs cannot produce opposite decisions | L | REQUIRES PROOF OF CONCEPT | High | AC-013, AC-023 matched accounts and policy transitions |
| NFR-008 | **Workbook protection** · E12 optional properties and mock labels | Apply and verify required classification and protection before delivery | No company rules, approved producer or validation evidence | L | INSUFFICIENT EVIDENCE | Low | AC-014, AC-017, POC-03 for every workbook class |
| NFR-009 | **Activation safeguards** · No approval check found in E2/E12 | Make unconfirmed, expired or failed controls ineligible | Security governance and reliable revocation required | M | CONDITIONALLY FEASIBLE | Medium | AC-014 negative approval, label and service cases |
| NFR-010 | **Purge on logout or expiry** · E2 logout routing and E10 persistent records | Invalidate reads, writes and rendered state on logout or expiry | SSO resume, suspended tabs, pending responses | L | REQUIRES PROOF OF CONCEPT | High | AC-010, POC-04 with back cache and cross-tab logout |
| NFR-011 | **Windows history** · E5/E10 desktop keys and ordering exist | Keep desktop history path and storage untouched | Context must precede read, write or cleanup. Avoid global clear | M | FEASIBLE WITH CHANGES | High | AC-023 revisit, restart and logout baseline |
| NFR-012 | **Supported fleet** · E14 viewport and framework baseline | Bind the test matrix to supported company inventory | Actual models, builds and device policy not supplied | M | INSUFFICIENT EVIDENCE | Low | AC-003, AC-021, AC-022 on §8 fleet |
| NFR-013 | **Both orientations** · E6/E7/E14 fluid grid with fixed children | Reflow on rotation without remounting tables | Visual viewport and browser chrome can obscure controls | M | REQUIRES PROOF OF CONCEPT | Medium | AC-003, AC-006 rotate with keyboard open |
| NFR-014 | **Windows experience** · E1–E12 shared components and styles | Scope layout and state differences and compare Windows | Existing UI discrepancies and narrow windows raise regression risk | L | CONDITIONALLY FEASIBLE | Medium | AC-023 recorded layouts, keyboard, mouse, files and links |
| NFR-015 | **Two-tap handoff** · E6/E8 direct links and phone menu | Keep direct handoff or one selector plus target | Menu nesting, missing handlers and confirmation boundary | M | REQUIRES PROOF OF CONCEPT | Medium | AC-001, POC-05 count taps per target |
| NFR-016 | **Suggestion latency** · E4 waits 500 ms before lookup via E3 | Measure last input to selectable results, remove measured delays | Only 1,500 ms nominally remains. Network and UI unknown | M | REQUIRES PROOF OF CONCEPT | Medium | AC-019, POC-07 at least 95% within 2,000 ms |
| NFR-017 | **Full-result latency** · E5/E6/E7 fetch and filter returned arrays | Measure submission to actionable results and bound repeated work | Payload, API cap, device memory and render time | L | REQUIRES PROOF OF CONCEPT | Medium | AC-020, POC-07 each observation within 3,000 ms |
| NFR-018 | **Timing origin** · E4 already sets 500 ms wait | Timestamp qualifying input and matching rendered selection | Network-only timing omits debounce. Avoid counting superseded queries | S | FEASIBLE WITH CHANGES | High | AC-019 verify clock boundaries against recording |
| NFR-019 | **Touch without hover** · E6–E9 include hover notices and click-only controls | Provide tap, dismissal, focus and state equivalents | Nested menus, tooltips and overlays can block operation | M | FEASIBLE WITH CHANGES | High | AC-021 all actions without hover |
| NFR-020 | **Text, labels and targets** · E4/E6–E9/E14 contain fixed sizes and unlabeled elements | Label controls, enlarge targets and allow text reflow | Mandatory sizes and zoom level unresolved | M | CONDITIONALLY FEASIBLE | Medium | AC-021, OQ-022, enlarged-text and hit-area audit |
| NFR-021 | **VoiceOver** · E4/E6–E9 partial semantics and dialog labels | Restore accessible focus, names, relationships and announcements | Actual VoiceOver, composite suggestions and company standards | L | REQUIRES PROOF OF CONCEPT | Medium | AC-022, POC-06, complete journeys without sight |

## 6. Frontend Technical Assessment

### Search ownership, events and recovery

**VERIFIED FACT** — E4 uses a custom ngx-bootstrap template with a 500 ms wait, a three-character UI minimum, up to ten people and ten groups and independent category links. `SearchService.quickSearchEx()` returns `EMPTY` for fewer than two characters. Its default limited request differs from E5's explicit `false`. On Enter, `onSearchKeyUp()` navigates to a selected person or clears the input and navigates to full search. The selection index wraps against ten in one direction even when fewer results exist. The group suggestions are links outside this person-selection logic.

**VERIFIED FACT** — In `node_modules/ngx-bootstrap/typeahead/fesm2022/ngx-bootstrap-typeahead.mjs`, `asyncActions()` debounces then switches subscriptions and `ngOnDestroy()` unsubscribes. Under-threshold `onInput()` hides the panel without emitting the same qualifying event. E4 constructs an observable that emits the current string per subscription and mutates category arrays inside `tap`. Its inner `switchMap` alone cannot cancel an earlier subscription. The interval before another debounced emission and deletion below the threshold both deserve stale-result checks.

E5 and E9 inspect `e.routerEvent instanceof NavigationEnd`. This matches the wrapper carried by Angular's `Scroll` event, unlike E8's direct `NavigationEnd` subscription. See `node_modules/@angular/router/fesm2022/_router_module-chunk.mjs` (`RouterScroller.scheduleScrollEvent`). Do not assume that a bare navigation event triggers those loaders. E5 unsubscribes from the router but does not bind the HTTP subscription in `loadSearchExResult()` to destruction. E9 uses `takeUntil` for destruction, but the subscribed detail request is not assigned to the `activeRouterSubscription` it cancels. Rapid changes on reused routes can leave competing requests. E4's nested login-user subscription can also outlive its owning navigation bar.

**RECOMMENDATION** — Own one latest-read stream per view and key it by route, query, category and authenticated context. Invalidate stale options immediately on edit, clear, navigation or session end. Keep a single debounce, cancel superseded reads, scope errors inside the latest read and tear down outer subscriptions with their owner. E8's `switchMap` plus `takeUntil` and preview version checks provide a precedent. Protect the history-writing `tap` as well as rendered state. Avoid issuing a second request merely to restore the search box. Explicitly handle short submissions, paste, input composition, rapid selection, failed requests, genuine no-match and retry. E4/E5 currently map errors to empty arrays, while E8/E9 can display failures as missing records. AC-025 proposes distinct feedback.

### HTTP contract and loading

**VERIFIED FACT** — `AppModule` registers `AuthInterceptor`, `OidcAuthorizationInterceptor` and `CustomInterceptor` in that order. The auth loader does not supply `secureRoutes` and the installed library's `interceptRequest` passes through with no configured routes. The application interceptor attaches a bearer token to URLs containing `/api/` except those containing `/version`. It defers token access and polls at most 20 times at 50 ms intervals when a token is missing. It can forward an unchanged request after the wait. Its `first` applies to token resolution. `switchMap` returns the downstream event stream. The installed `@angular/common/fesm2022/_module-chunk.mjs` provider falls back to `HttpXhrBackend` when no fetch provider is selected. `AppModule` uses `withInterceptorsFromDi()` with no explicit fetch feature.

`CustomInterceptor` bypasses configured photo URLs. For other methods, including POST, it sets no-cache headers, strips the internal `X-Skip-Error-Notification` marker, increments a counter and decrements it via `finalize`. It debounces `loadingSubj` by 10 ms and rethrows errors. The generic 403 case is silent and status 0 is labeled as login failure. `handleException()` is not in this active pipeline. A visible global spinner driven by that subject was not established. `CacheInterceptor` exists in `src/app/interceptor/cache.interceptor.ts` but is not registered in E3.

**DOCUMENTED CAPABILITY** — [Angular HTTP observables](https://angular.dev/guide/http/making-requests) cancel in-progress requests on unsubscription. [Angular interceptors](https://angular.dev/guide/http/interceptors) operate on a stream of HTTP events. An intermediary that takes the first downstream event can consume a Sent event and prematurely end a file or photo request.

**RECOMMENDATION** — Preserve the complete `Observable<HttpEvent<unknown>>` contract, including progress when requested, response headers, errors, completion and teardown. Keep policy evaluation out of the global response stream. Verify a sent event followed by a final response, concurrent cancellation, counter balance, skip-header removal, token delay and no changes to photo handling. Show accessible per-operation loading, retry and denial feedback. Do not assume the 302 branch sees identity redirects. Browsers may deliver the final HTML or a network failure. Search, details and role export show no dedicated timeout or retry policy. Measure before choosing deadlines. Allow deliberate retry of recoverable reads. Never auto-retry denied or selected exports, change POST to GET on failure, or reinterpret a timeout as no results.

### Table correctness, rendering and accessibility

**VERIFIED FACT** — Both pipes are impure. They iterate the source and rebuild filter entries inside the row predicate, then slice for the page. E6 invokes the pipe for counts, eligibility, rows and paging. E7 uses `@let filteredCount` but also filters for rows. Text controls use `keydown` and selects use `change`. Both tables subscribe to all router events and reset filters. E6 also rebuilds sorted City and Building sets. The data setters do not reconcile the current page against the new count.

**RECOMMENDATION** — Reuse the predicates, preserving case-insensitive substring matching, blank sentinels, title mapping, role membership and separate restriction/ACL semantics. Recompute on effective input and committed value changes, including paste and clear. Derive count, page slice and export selection from one consistent filtered set per table. A pure pipe or OnPush change alone would miss in-place `ngModel` mutations. Use immutable filter snapshots or explicit invalidation if profiling shows a need. Do not render duplicate desktop and mobile component trees, duplicate requests or build a second filter engine.

E6 emits an extra Title cell guarded by Division before the actual Division cell. E7 renders the ACL suffix from `IsRestricted`, while filtering and its workbook projection use `IsACLEnabled`. Validate mobile results against field identity with unequal values for each pair. Preserve the recorded desktop presentation pending separate agreement. CSS cannot repair the semantic cell count. Use a single header, filter and body table in a width-constrained region. Keep title, count, table action menu and pager outside. Allow ancestors to shrink, preserve vertical page scrolling and wrap long values. Verify the in-row phone menu at the bottom and right edges. If clipped, use a single accessible chooser outside the clipping region while preserving two taps.

The navigation header uses percentage blocks, a 150 px image and a 60% form. Limit the actual overlay and its anchor, including margins and visible height, while preserving the desktop 800 px presentation. Reflow detail grids such as E9's `col-3` sections. Use named links or buttons for clickable cells, icon actions, the `aria-hidden` group download span, report toggles, `seeMoreClick()`, clipboard and notice dismissal. Associate filters with columns, give each instance unique IDs, announce counts and busy states, preserve focus through paging, and manage focus on dialog entry, Tab and close as described in the [WAI modal dialog pattern](https://www.w3.org/WAI/ARIA/apg/patterns/dialog-modal/). Replace hover-only access to `openNoTextingPopover()` and informational tooltips with tap and explicit close. Retain mouse and keyboard operation. Test the real custom suggestion content against [WAI combobox guidance](https://www.w3.org/WAI/ARIA/apg/patterns/combobox/), including active item, category navigation and dismissal.

### Navigation, session and memory

**RECOMMENDATION** — Maintain small, session-bound origin records keyed by navigation entry, query/category, entity, active tab and table or role. Capture on committed interactions before router resets. On Back or Forward restore the visible keyword, then filters and page after the correct fresh result arrives. Preserve the prior page if valid, otherwise clamp to the last valid page. At zero, keep criteria and show an empty state. Treat a fresh query independently. Do not copy result arrays, tokens or personal details into new URLs or browser history. E8 currently sets `showGroupDetailInNewPage` on profile groups. Prefer same-tab mobile navigation if approved, or explicitly validate return after closing a second tab. Preserve Windows new-tab behavior. Exact scroll offsets are outside scope.

E10 writes full account or group objects under `user` and `group` with a limit of ten per kind. E5 parses these values directly. E2 redirects to logout on certain failures and `LogoutComponent.login()` navigates home. No authenticated-session purge was found. A mobile store should use minimal references, revalidate permissions before display and avoid a per-row request fan-out. Start with memory for a confirmed continuous SPA session. If identity requires survival across reloads, assess a session-bound store with verifiable continuity. Keep mobile reads and writes away from legacy keys and address pre-existing mobile copies before first display. Never globally clear browser storage, including OIDC or Windows keys. On logout, expiry or account change, invalidate the session generation, cancel pending work, remove mobile records and list contexts, clear rendered identities and prevent late writes. Recheck before showing restored pages or resuming another tab. A 403 alone does not establish session expiry.

**VERIFIED FACT** — E11 keys photos by lowercased MSID and optional size. It has a 400-entry LRU, one-hour normal freshness, 30-second transient negative caching, four total transports and at most three non-profile transports. The transport timeout is 15 seconds with a 20-second watchdog. It validates JPEG responses, shares in-flight work and defers URL revocation for retired, released entries. Preserve `retainPhoto()`, `releasePhoto()`, cancellation, the 48/256 sizing and lazy observer teardown. The entry count does not bound decoded image memory. Confirm that a changed session cannot show a prior user's content through retained views or a warm cache. Any change to cache scope or policy needs separate review.

## 7. Backend Technical Assessment

### What the repository establishes

**VERIFIED FACT** — `backendApi/Program.cs` is a registration fragment ending at `AddHealthChecks()`. It references `AddAuthenticationService`, `IGetCurrentUserService`, keyed COD/global user and mail group services, hosted global loaders, memory cache, `IPhotoThumbnailCache`, controllers and optional Swagger outside production. JSON options use case-insensitive input, no property naming policy and omission of nulls. Authentication implementation, endpoint mapping, middleware ordering, production exception handling, search and export queries, data freshness and production DTO definitions are unavailable. `backendApi/Faults.cs` and `ErrorCodes.cs` alone cannot establish the HTTP error contract.

`backendApi/photoController.cs` contains a synchronous versioned `PhotoController.GetPhoto(string msid, int? size)` with `[Authorize]` and `[RequiredScope("api")]`. It validates ID and width, looks up a file, returns 204 when absent, supports ETag/304 and private caching and uses `IPhotoThumbnailCache.GetOrCreate` for resized JPEGs. It has no action cancellation parameter. The similarly named `backendApi/PhotoControllers.cs` has a different route prefix and no GET action. The tool harness links the former file. Actual deployment is unverified. Neither file authorizes an export.

| Client path relative to `/api/v1.0/` | Repository contract | Remaining server evidence |
|---|---|---|
| GET `version/` | `ConfigService.loadConfig()` expects `Environment` and `Version`. Custom bearer injection skips it. | Verify anonymous bootstrap, expected environment, cold-start behavior and response integrity. Keep personal policy outside anonymous configuration. |
| GET `searchEx/` | `Keyword` and `EnableSizeLimit`. `QuickSearchResult` has optional `Users` and `MailGroups`. Missing users become an empty array. | Verify authorization, ordering, limits and truncation. `SearchConfig` lists 20 users, 20 groups and upper bound 1,000. No code proves how `false` affects that bound. The mock slices to ten per category when limited. |
| GET `users/{id}`, `groups/{id}` | E10/E9 run `isValidEmailOrId` and `encodeURIComponent`. `FullUser.UserAccount` and `MailGroupCodFull` or `MailGroupGlobalFull` carry account, relationship and optional role data. | Verify exact casing, missing vs empty lists, scalar vs array phones, encoded slash through proxy, stable IDs and server field restrictions. The `profile` constant does not establish another active profile API. |
| GET `photos/{msid}?size=…` | E11 expects JPEG or absence. The C# fragment also supports originals. | Confirm deployed route, size normalization, cache revalidation and permission changes. No photo upload is required. |
| GET `groups/{email}/export?role=…` | `GroupService.exportGroupMembers()` with `scope: 'all'` observes `HttpResponse<Blob>`. Roles are `member`, `owner`, `moderator`, `permittedsender`, `admin`. | Confirm deployed role eligibility, a valid file, error type and independent policy check. Express GET is a simulation. |
| POST to the same export path | `scope: 'selected'` sends JSON `{"userIds":[…]}`. E6 trims and deduplicates MSIDs. E9 rejects empty explicit selection. | Verify deployed POST, case semantics, identity validation and all-or-nothing handling. The local mock test expects 404. |
| GET `groups/export/label-metadata` | E12's separate `getLabelMetadata()` parses camelCase or PascalCase IDs and name. | No active consumer or deployed guarantee found. No server route for ordinary people or group-list workbooks is evidenced. |

**DOCUMENTED CAPABILITY** — [ASP.NET Core routing](https://learn.microsoft.com/en-us/aspnet/core/fundamentals/routing?view=aspnetcore-10.0#routing-with-special-characters) documents potential differences in decoding special path segments. The client round trips in §14 leave the IIS, gateway and API interpretation of `%2F` unresolved. Prefer an existing stable ID if a verified mapping is available. Any contract extension requires API-owner review and compatibility tests.

### Changes justified by the business rules

**RECOMMENDATION** — No new endpoint is justified solely by responsive layout, existing read actions, client paging or ordinary return navigation. Additional read support is conditional on evidence of capped results, unacceptable performance, missing correct contact identifiers or an identity requirement for server-backed session state. First obtain the actual server source and contracts.

**Server-side capability is required for NFR-006.** Whether this requires changes to the .NET application, a trusted gateway, or existing policy configuration is unresolved. An existing trusted enforcement layer covering every GET, POST, alias and file retrieval could satisfy denial. It cannot by itself validate locally generated files. Under the recommended option the server must also provide authorized workbook production for mobile search and profile lists. Reuse a verified producer where available. Otherwise the owning team would need additive capabilities. No route name or existing method is assumed.

| Proposed server responsibility | Minimum behavior and constraints |
|---|---|
| Independent authorization | Validate enterprise identity, intended audience, issuer, lifetime, scope and current resource permissions. Resolve trustworthy device context tied to this request and session. Admit reads under existing policy. Evaluate export separately on every path. Any intermediary decision requires a protected hop and no direct ungoverned origin access. |
| Selection contract | Accept only supported list context, group/profile identity as applicable, allowed role, normalized filters and a verifiable selection or snapshot reference. Preserve existing selected-ID POST and full-role GET for current consumers. Do not trust client totals, arbitrary workbook rows, labels or platform flags. |
| Business logic and data | Resolve the authorized source using the same predicates, role membership and order as the displayed list. Reconcile result version and exact identities before production. Reject invalid, missing, stale, overbroad or unavailable selections without silently dropping rows or widening to all. Recheck totals and field access. |
| Response and errors | Use a verified file format and safe filename, correct media type and private no-store delivery for new mobile files. Return a file only after policy, content and required protection checks succeed. Preserve existing consumer contracts. Proposed failures distinguish unauthenticated, forbidden, invalid selection, changed data and transient failure, with bounded safe messages and correlation IDs. |
| Cancellation and scale | Pass request cancellation through policy, data retrieval, generation where supported, labeling and delivery. Bound concurrent work and memory, stop between non-cancellable stages, discard partial output and clean up on cancellation. Avoid per-record directory calls. Measure shared cache/load-service effects and Windows contention. |
| Operations | Record decision reason, context assurance, policy revision, duration, counts, failure stage and cancellation with approved pseudonymous correlation. Exclude tokens, keywords, mail, phone values, IDs in raw URLs and workbook contents. Verify monitoring, switch audit, rollback and failure behavior across instances. |

**DOCUMENTED CAPABILITY** — [Microsoft identity access-token validation](https://learn.microsoft.com/en-us/entra/identity-platform/access-tokens), [ASP.NET Core resource-based authorization](https://learn.microsoft.com/en-us/aspnet/core/security/authorization/resource-based) and [request cancellation](https://learn.microsoft.com/en-us/aspnet/core/fundamentals/use-http-context#requestaborted) support these patterns. Their use by the Directory export implementation is **PENDING VALIDATION**.

## 8. Browser and Platform Compatibility

**DOCUMENTED CAPABILITY** — [Microsoft's Edge support policy](https://learn.microsoft.com/en-us/deployedge/microsoft-edge-supported-operating-systems) includes Windows 11 and the latest two major iOS releases at the time of use. The supported corporate set is the intersection of that moving window, supported Edge builds and actual company deployments. No specific iPhone model, OS build or Edge version is certified by this assessment.

**RECOMMENDATION** — Use the following QA matrix. Inventory must supply exact model, OS patch, Edge build, management profile, handler versions, text settings, measured CSS viewport and network path. Combine overlapping rows only when the same device actually represents both conditions. Add materially different deployed policy or browser combinations. Record unsupported combinations separately for product review.

| Cohort | Selection | Required coverage |
|---|---|---|
| M1 | Narrowest supported deployed iPhone, including the smallest usable keyboard-open area | Both orientations, full text enlargement, long data, suggestions, last column, menus, phone chooser and VoiceOver |
| M2 | Oldest supported deployed iOS/Edge combination on a representative lower-memory device | Both orientations, complete journeys, login, suspend/resume, sustained lists, repeated previews, eligible and denied files |
| M3 | Current supported deployed iPhone and Edge combination | Both orientations, approved apps, policy transitions, permissions, VoiceOver, timing and desktop-site mode if available |
| W1 | Managed Windows 11 Edge used for the reference | Same accounts and data at ordinary and narrow widths including phone-equivalent width, normal zoom and enlargement, mouse, Tab, arrows, Enter, return, menus and file comparison with switch in both states |

**PENDING VALIDATION** — M1–M3 require physical iPhones. Desktop responsive emulation is useful for overflow diagnosis. It cannot demonstrate device identity, browser chrome, soft keyboard, managed handlers, VoiceOver or file transfer.

| Surface | Documented behavior or constraint | Expected effect and required device check |
|---|---|---|
| Layout and touch | [Bootstrap responsive tables](https://getbootstrap.com/docs/5.3/content/tables/#responsive-tables) warn of menu clipping. The [visual viewport](https://developer.mozilla.org/en-US/docs/Web/API/VisualViewport) can shrink independently when the keyboard appears. | A width cap alone may leave suggestions offscreen. Check viewport offsets, scrolling, safe areas, zoom, portrait/landscape transitions and keyboard dismissal. Use viewport events only if CSS proves insufficient, with listener teardown. |
| Accessibility | [WCAG reflow](https://www.w3.org/WAI/WCAG22/Understanding/reflow.html) permits necessary two-dimensional table layout. [Resize text](https://www.w3.org/WAI/WCAG22/Understanding/resize-text.html) and [minimum target size](https://www.w3.org/WAI/WCAG22/Understanding/target-size-minimum.html) give reference checks of 200% and 24 by 24 CSS pixels with exceptions. | Proposed interim checks only. Reflow surrounding controls and individual text, retain all fields, verify names and state by ear. OQ-022 determines mandatory thresholds. |
| SSO and cookies | Microsoft documents [registered redirect URIs](https://learn.microsoft.com/en-us/entra/identity-platform/reply-url) and [SPA cookie restrictions](https://learn.microsoft.com/en-us/entra/identity-platform/reference-third-party-cookies-spas). E2 builds the redirect from the current origin plus `/auth` and passes a relative post-logout value. | Validate the actual resolved redirect and logout URIs, sign-in policy, broker transitions, first/third-party cookie restrictions, silent renewal, expiry and retry. Bearer API calls do not establish how the identity provider maintains its session. |
| Restore and storage | [Session storage](https://developer.mozilla.org/en-US/docs/Web/API/Window/sessionStorage) can survive reload and tab restoration. [pageshow](https://developer.mozilla.org/en-US/docs/Web/API/Window/pageshow_event) covers back/forward cache returns. | Never infer login continuity from storage presence. Test frozen tabs, browser restart, restored pages, token refresh, a new login by the same person and a different user. |
| Contact | [Teams chat deep links](https://learn.microsoft.com/en-us/microsoftteams/platform/concepts/build-and-test/deep-link-teams) describe UPN-based targeting. [Apple phone links](https://developer.apple.com/library/archive/featuredarticles/iPhoneURLScheme_Reference/PhoneLinks/PhoneLinks.html) describe `tel:` and possible confirmation. [Intune iOS controls](https://learn.microsoft.com/en-us/intune/app-management/protection/ref-settings-ios) can constrain dialers and app transfers. | Test existing schemes, the enterprise-approved Teams target and the approved phone handler. Never assume `Mail` equals UPN, substitute an unapproved dialer or claim application completion. Include absent handlers and disabled accounts. |
| Network and files | [FileSaver's iOS guidance](https://github.com/eligrey/FileSaver.js#ios) warns of user-interaction requirements and window behavior. Installed `node_modules/file-saver/src/FileSaver.js` has anchor, object URL and popup paths. [Intune transfer settings](https://learn.microsoft.com/en-us/intune/app-management/protection/ref-settings-ios) may constrain save, share and open. | Validate authenticated asynchronous Blob delivery, expired-login HTML, actual destination, filename, policy block, open and protection. Assess a fresh explicit user gesture after preparation if necessary. Never put bearer tokens in file URLs. No upload or photo-edit workflow is in scope. |

## 9. Existing Capability and Reuse Analysis

**VERIFIED FACT** — This inventory follows active callers. Reuse the components with their page inputs. A shared component's optional inputs do not establish an entitlement.

| Context | Current visible data and filters | Reuse and mobile boundary |
|---|---|---|
| Full people results | Name, Title, Division, City, Building Floor, MSID, Cost Center, Contact. Filter the first seven using Building for the building selector. | E5/E6. Preserve 15-row paging, all fields and matching identities. Ordinary Excel limit is 200 filtered people inclusive. Validate before execution as well as display. |
| Group results and available Groups/My Groups | Name, Description, My Role, Owners, Members, Managed, Restricted and permitted actions. Filters cover name, description, role, management and restriction. | E5/E7/E8. Preserve flags and permitted actions. Mobile export uses all filtered groups. No 200-group cap was identified. Windows exports the source list. |
| Group detail | Available Owners, Moderators, Permitted Senders, Members and Admins use E6. Only Permitted Senders and Members enable filters. | E9. Each populated role is independently selectable. Require an original known total of at most 200 members, including for a small owner list. Authorization is still required. |
| Suggestions and recent lists | E4 hides Building, MSID and Cost Center in its headerless people table and separately lists group names. E5 uses recent tables without search filters or export. | Preserve each subset and permitted contacts. No added export entry. Keep identity cues reachable without opening details. |
| Profiles and organization | Global accounts render the profile directly. Other accounts have Profile and Groups/My groups. E8 merges `MemberOf`, `OwnerOf` and `ModeratorOf` by group name for additional lists. | Retain the account distinction, role access, organization links, previews and information. Check same-name collisions against canonical identifiers before relying on these rows for export. |

**RECOMMENDATION** — Preserve modal and popover cleanup, stable menu identity, and `UserViewComponent`'s request-version protection. Share E8's scalar/array normalization concept with mobile contact rows. `src/app/data/user.ts` allows `PersonalMobilePhone` as a string or array. Iterating a scalar in E6 can split one number into characters. E6 also lacks the profile's explicit nonempty Mail check on some contact links. Validate both permissions and the final target. Suppressing Leave must not activate the mutually exclusive Email branch without an independent entitlement.

E9 shows an explanation when Members is absent and the count is at least 200. A supplied list and an absent list at exactly 200 are different cases. Do not synthesize withheld membership or infer zero. Retain any other available role with its own checks. Reject negative, fractional and non-finite totals on the mobile path. A number-only comparison does not cover all of them.

**VERIFIED FACT** — E12 flattens arrays, stores formula-like strings as literal text, and optionally writes custom workbook properties. Neither active table supplies the optional label. The separate `GroupMembersExportService.export()` has commented-out workbook validation and uses an HTTP context token, while the active path uses `GroupService` and a stripped skip-notification header. Its metadata parser and byte-level tests are useful references. They provide no proof of policy compliance or active response validation.

## 10. Solution Alternatives

**RECOMMENDATION** — Compare the following against the same first-release requirements. Every credible option requires a trusted server decision on existing export endpoints. A CSS breakpoint plus a UI toggle fails FR-016 and NFR-006. An affirmative client header or User-Agent alone does not resolve that constraint.

**A. Shared responsive UI with server-produced mobile files.** Retain existing desktop producers and contracts. Reuse the role export service if validated. Use an approved server producer for mobile people, group-search and profile-group workbooks, with a common authorization and protection decision across all file paths. This is the preferred extension of DEC-023.

**B. Shared responsive UI with mixed file production.** Keep local mobile list generation only if security explicitly accepts that producer and its protection controls. Obtain a fresh decision before generation, enforce it in every application writer and separately gate all server exports. This has less server work if acceptable. Offline or stale grants, synchronous serialization and managed destination controls make it harder to demonstrate revocation and compliance. A local writer cannot provide independent server control over its own bytes.

**C. Separate iPhone presentation with the server controls of A.** Reuse the identity, query and service layers with dedicated mobile views. This can isolate difficult touch interactions. It duplicates field and accessibility maintenance and would reopen DEC-023. Consider only if a shared presentation cannot pass the interaction proof.

## 11. Technical Trade-off Matrix

**TECHNICAL ASSUMPTION** — Relative comparisons assume the same trusted device distinction and available API ownership. Effort ratings are comparative judgments. Device performance has not been measured.

| Criterion | A · Shared, server files | B · Shared, mixed files | C · Separate views, server files |
|---|---|---|---|
| Requirement coverage | All in principle, subject to policy, data and device proof | Conditional on local protection and activation semantics | Same business scope as A, change to selected UI direction |
| Technical feasibility | Depends on trusted context and approved producer | Also depends on local generation assurance | Depends on A plus platform routing |
| Implementation complexity | Medium UI, high export integration | Medium UI, fewer new producers, two control surfaces | High UI and export effort |
| Architectural consistency | Existing routes and components, extends role-file pattern | Closest to current producer split | Shares services, duplicates presentation |
| Performance | Moves creation off phone, adds transfer and server load | More phone CPU, memory and UI blocking | Same transfer as A, more UI assets possible |
| Security | Central reauthorization and labeling before mobile delivery | Local generation harder to govern and audit | Same central controls as A, more navigation boundaries |
| Maintainability | Shared predicates and one mobile file policy | Local and server rules can diverge | Two presentations to keep in sync |
| Testability | Central denial and byte tests plus device checks | Also prove each client writer and stale open view | Duplicate view tests plus A's server tests |
| Browser compatibility | Must prove managed asynchronous delivery | Also prove local XLSX generation and save | More freedom for touch, same file constraints as A |
| Regression risk | Shared styles and legacy export gates | Shared desktop writer and cross-platform flag errors | Lower layout coupling, higher route and parity risk |
| Deployment impact | UI, enforcement and producer or enterprise integration | UI, enforcement and governance even if local files accepted | UI routing, enforcement and producer |
| Long-term technical debt | Lower if existing producer is reusable | Persistent two-path compliance and revocation logic | Highest presentation duplication |

## 12. Recommended Technical Approach

**RECOMMENDATION** — Choose A provisionally. Reuse the existing read model and let the API or an approved enforcement layer decide export eligibility. Verify the simplest available enterprise control before commissioning new .NET endpoints. If B fully satisfies company protection rules and proves revocation, reconsider it on integration cost. Neither option needs a separate mobile application for ordinary browsing.

```mermaid
flowchart TD
    R[Authenticated Directory session] --> L[Existing authorized reads]
    L --> T[Shared responsive lists and details]
    R --> C[Trusted platform and session context]
    C --> W[Verified Windows context]
    C --> M[Verified iPhone context]
    C --> U[Unresolved context]
    W --> D[Preserve desktop workflows and file contracts]
    M --> P{Approval, controls and one switch active?}
    P -->|No| O[Hide entries and prevent local creation]
    P -->|Yes| Q[Request exact eligible selection]
    U --> H[No inferred Windows exemption. Resolve OQ-021]
    Q --> G[Independent server export checks]
    D -->|Existing server file requests| G
    X[Direct and legacy server requests] --> G
    G -->|Denied or unresolved mobile policy| Z[No file]
    G -->|Authorized Windows| B[Baseline Windows response]
    G -->|Authorized iPhone| A[Reconcile selection and protect workbook]
    A --> F{Valid file and policy still permits release?}
    F -->|No| Z
    F -->|Yes| Y[Approved managed delivery]
```

This describes proposed decisions, without asserting that a trusted platform service exists. The server must independently resolve the caller for every request, irrespective of the UI branch.

| Situation | Required application and server outcome |
|---|---|
| Established Windows session | Preserve existing local generation, role requests, history, navigation and management entries. The mobile switch and its outages must have no effect. |
| Established iPhone, off or approval/controls missing | Keep authorized reads and filters. Hide all entries, prevent all local workbook generation, reject all server file requests and return zero file bytes. |
| Established iPhone, on and approved | Show only eligible actions. Independently reauthorize the exact source, role, fields, limits and protection. A permission failure or unavailable list yields no workbook. |
| Unresolved origin | Never infer Windows from missing mobile evidence. Proposed hold on export until assurance is resolved can also affect legitimate Windows users. OQ-021 and POC-01 must resolve this conflict before acceptance. No new sign-in restriction. |
| Policy changes with a view or request open | Refresh UI state on activation, resume and policy changes. Recheck at the command boundary and server release point. Cancel or discard stale responses. Obtain the permitted propagation window and in-flight cutoff from security. Already delivered bytes cannot be recalled by changing a switch. |

Use an authoritative default-off control with recorded approval, operator, change history and rollback. The UI should display the current authenticated decision from that control. Do not add a second independent toggle. The Windows local path must not become the fallback for unresolved iPhone requests. Guard both menu actions and underlying creation/save entry points, including views left open across a change. Require evidence for handling older cached bundles at rollout.

For each permitted mobile export, derive the full filtered set independently of the 15-row page. Preserve the original group total for all five roles. Preserve the workbook field sets from E6/E7 and obtain the server role schema. Check identity equality, duplicates, access changes and permitted fields against an agreed snapshot. If the source cannot be proven complete, request a refresh or fail explicitly. Zero matches never select the full source. OQ-019 decides whether a compliant empty workbook is allowed.

## 13. Dependency Analysis

| Dependency and owner | Evidence required | Consequence if unavailable |
|---|---|---|
| Identity, device and security teams | Authenticated, request-bound evidence of platform, coverage of legacy Windows callers, reliability under outages and SSO continuity | POC-01/04 cannot establish platform isolation or history lifetime. No acceptance of independent enforcement. |
| API and gateway owners | Deployed revision, framework, OpenAPI or equivalent contract, all file routes and callers, gateway trust boundary, resource checks, exact search limits and stable keys | Cannot certify direct denial, selection completeness or compatibility. Avoid inventing endpoints. |
| Security and operations | Approval authority, audited switch operator, labeling/protection rules, permitted destinations, file validator and revocation timing | Keep mobile export off. No live activation or compliance claim. |
| Release engineering | HTTPS QA SPA and API origins, release substitutions, TLS trust, redirect registration, CSP, CORS/preflight, rewrite order, rollback and CI evidence | Cannot use localhost settings to establish phone readiness. Verify API paths cannot be rewritten to the SPA shell. |
| Product, data owners and QA | Frozen authorized fixtures, expected IDs and workbook fields, Windows reference, no-match decision and allowed contact actions | Cannot reliably measure parity or distinguish a data defect from a UI regression. |
| Device, accessibility and QA teams | Supported fleet list, app handlers, VoiceOver criteria, measured network and workloads | Versions, timing and interaction outcomes remain unverified. |

Existing packages cover the proposed UI mechanisms. There is no evidence that upgrading Angular, replacing the table library, adding a global store or changing cache policy is necessary.

## 14. Impact and Regression Analysis

**VERIFIED FACT** — There are 19 `.spec.ts` files under `src`. The following matrix maps direct and indirect effects to existing tests and remaining checks. Test names indicate coverage intent only.

| Module | Existing Behavior | Proposed Impact | Risk Level | Required Regression Tests |
|---|---|---|---|---|
| App shell, E1–E3 | Guards, public callbacks, deferred bearer, global notifications | Distinguish authenticated session and export context without changing admission | High | `src/app/app-routing.module.spec.ts`, AC-002, renewal, denial, logout and slow-token cases |
| Shared HTTP consumers | All reads and role exports pass through DI. Photos bypass custom accounting. | Preserve events and teardown, isolate policy calls | High | `src/app/service/user-photo-http.spec.ts`, Sent → Response, 401/403, cancellation, loading counts, no leaked internal header |
| Navigation and home, E4/E5 | Typeahead, category navigation, delayed clear, route-driven full results | Fit panel, reject stale selections, restore mobile origins | High | `navigation-bar.profile-navigation.spec.ts`, `search.service.spec.ts`, `id-validation.spec.ts`, AC-004/009/019/020, clear below threshold and slow earlier response |
| People table and pipe, E6 | Seven filters, duplicated Title cell, 15-row paging, client export | Reconcile mobile columns, filters, phone values and eligibility | High | AC-001/003/005/006/015/016, page 3 shrink, paste and clear, 199/200/201 filtered rows, desktop field reference |
| Group table and pipe, E7 | Role/ACL filtering, conditional Leave, export of original array | Context-aware controls and mobile-only filtered output | High | `group-table.component.spec.ts`, `table-action-menu.spec.ts`, ACL vs Restricted combinations, 100 → 5 mobile vs 100 Windows, identical IDs across pages |
| User and organization, E8 | Self vs other, global vs COD, merged groups, hover, preview | Preserve tabs and contact access, hide maintenance, restore focus | Medium | `profile-view.component.spec.ts`, `user-view.component.spec.ts`, `user-view-photo.spec.ts`, AC-007/011/021/022, nested return and pre-existing Windows hover/reset |
| Group detail and role API, E9 | Populated lists, five menus, selected POST, full GET, pending-role lock | Recheck selection and policy, reject stale or invalid files | High | `group-view.component.spec.ts`, AC-008/012–018, missing count or IDs, duplicate IDs, denied roles, switch during request, back-to-back groups |
| History, login singleton and storage, E10 | Persistent, deduplicated account and group objects | Mobile-only session scope with purge and late-write protection | High | AC-010/023, history keys untouched on Windows, old mobile keys, renewed vs new login, multiple tabs, suspended page |
| Avatars, image HTTP and photo API, E11 | Lazy/eager consumers, bounded queue and retained object URLs | Indirect lifecycle effects from navigation and resizing | Medium | `user-avatar.component.spec.ts`, `user-photo.service.spec.ts`, rapid profile changes, 204, timeout, retry, eviction, no stale preview |
| Workbook services and API consumers, E12/E13 | Local XLSX, role Blob save, optional metadata | Preserve Windows output, enforce independent mobile protection | High | `download-excel.service.spec.ts`, `excel-label-export.spec.ts`, `group-members-export.service.spec.ts`, real GET/POST, labels, invalid payload, Windows and other existing callers |
| CSS, overlays and delivery, E14 | Root overflow, clipped ancestors, Bootstrap global JS, IIS rewrite | Localize scrolling and overlay changes | High | AC-003/006/021–023, keyboard open, last row dropdown, modal return focus, narrow Windows, deep links and API 404 without index rewrite |

### Actual verification in this assessment

| Check | Result | Interpretation |
|---|---|---|
| Installed `ngc` with `-p tsconfig.app.json --noEmit --incremental false` | Passed, exit 0 | Application TypeScript and Angular template check only. No bundling or browser execution. |
| Installed `tsc` with `-p tsconfig.spec.json --noEmit --incremental false` | Passed, exit 0 | TypeScript accepts the spec source. No Jasmine assertions executed. |
| Installed `ngc` with `-p tsconfig.spec.json --noEmit --incremental false` | **Failed**, exit 1 | NG8001/2/3/4 and TS2345, including unresolved `user-table` in the home template. Direct spec compilation lacks normal TestBed runtime scopes. |
| Read-only `@angular/compiler-cli` comparison using `performCompilation` | 266 diagnostics of error severity for spec roots alone. Including the app root in memory left 24, all in two test hosts. | 22 in `src/app/components/common/group-table/table-action-menu.spec.ts` and two in `src/app/components/common/navigation-bar/navigation-bar.profile-navigation.spec.ts`. Both declare hosts via TestBed. This comparison narrows the scope issue. It cannot determine Karma pass/fail. |
| `node --test mock-server/group-members-export.test.js` | **1 passed, 0 failed** | Loopback Express integration test exercises five GET roles, 199/200 acceptance, 201 denial, mock metadata, literal text, phone arrays and an expected 404 for POST. It proves no deployed behavior. |
| Isolated client calls in Node with installed TypeScript transpilation in memory | Three synthetic IDs passed `isValidEmailOrId`, `HttpParams` query round trips and `DefaultUrlSerializer` segment round trips | Covered `abs'test tester user`, `test/sale@abc.com.cn` and `tester&market@abc.com.cn`. Still require actual lookup, suggestion and detail IDs in QA. |
| Direct E6/E7 calls with synthetic arrays and a stubbed workbook service | 16 matches split 15 + 1. Page 2 passed 16 people and emitted 16 selected role IDs. Group name plus role matched five of 100 but passed all 100. | Demonstrates the selection difference without creating a real file. No DOM or device evidence. |
| Direct handler and data replacement checks | E6 passed 201 unfiltered people when called without its template. Replacing page 3 with a one-row source left page 3 and zero sliced rows. | The ordinary people limit is a display check in this path. A data setter alone cannot guarantee a valid page. No claim about a fully rendered pager. |
| E9 with synthetic counts, stubbed HTTP and save spy | `canExportGroup` accepted 199, 200 and −1, rejected 201, missing and string `"200"`. A 200 HTML Blob reached `saveBlob` once. | Strengthen malformed-count and file checks on the proposed path. No live endpoint or actual save was involved. |

**PENDING VALIDATION** — The additional `GroupMembersExportService` specs expect malformed HTTP 200 files to be rejected, yet its validator and pipe are commented out. This is a source/test discrepancy. The active E9 path checks only nonzero size. Existing Angular HTTP fakes, mock GETs and `tools/photo-thumbnail-cache-regression/Program.cs` do not exercise live Directory security. No end-to-end device suite or API export integration project was found.

To keep the assessment limited to one document, verification used no-emit compiler checks, in-memory calls and the existing loopback test. The production build, Karma suite, .NET harnesses and real-device checks were not run. A future authorized regression run should include `npm run build`, `npm test -- --watch=false` with a configured browser, the API owner's integration suite and the paired Windows/iPhone scenarios. Preserve pre-existing failures as separate evidence.

## 15. Security and Performance Considerations

### Security boundaries

**DOCUMENTED CAPABILITY** — Microsoft's [Conditional Access conditions](https://learn.microsoft.com/en-us/entra/identity/conditional-access/concept-conditional-access-conditions) describe platform information derived from modifiable user-agent data as unverified. [Purview sensitivity labels](https://learn.microsoft.com/en-us/purview/sensitivity-labels) can include encryption and markings. Neither a device-looking string nor a workbook property demonstrates the required assurance.

**RECOMMENDATION** — Require identity and API owners to show how the request, session and device are bound to an authoritative decision. A general bearer token, a compliant-device flag applying to both platforms, width, touch capability, a route name or a client-supplied header alone cannot establish the distinction. Include legacy paths, cached links and any later file retrieval. A separate mobile URL does not solve this if the old export origin remains reachable under the same permissions. Restrict platform-dependent UI behavior to an established context, including at startup, so a mobile client cannot silently enter the local desktop writer.

Include only authorized columns and the exact eligible records. Apply the required protection to the entire workbook. Verify labels with an approved validator or managed Office client for each actual file format, including encrypted containers if required. A ZIP marker, MIME string or `MSIP_Label_*` properties alone are inadequate. Preserve literal formula-like text, phone plus signs, leading zeros, multiple numbers and safe filenames. No unrestricted fallback. Read access necessarily supplies some data to a browser. These controls govern Directory's file features. They cannot promise that a user with read access can never transcribe information outside the application.

**VERIFIED FACT** — E9 renders Notes through `[innerHTML]` and `src/app/pipes/safe-html.pipe.ts` calls `bypassSecurityTrustHtml`. E3 matches URLs by substring and can log HTTP errors. `mock-server/index.js` logs request URLs. These observations establish review surfaces, without establishing exploitation or production logging. Follow [Angular security guidance](https://angular.dev/best-practices/security) and verify trusted content provenance or sanitization, approved API origins, redacted logs, restricted CORS and absence of sensitive error content. Keep CSP and existing identity controls intact. Confirm `connect-src`, preflight for Authorization, Cache-Control, Pragma and JSON POST, and any required exposure of response headers in the actual deployment.

### Performance and measurement protocol

**TECHNICAL ASSUMPTION** — Response size, network latency and device memory are unknown. Fifteen rendered rows do not bound retained arrays, repeated impure pipe scans, option sorting or export memory. E8's name-based group merge repeatedly scans existing rows. E12 can hold the original array, projections, flattened records, worksheet, serialized buffer and Blob. A server producer reduces phone serialization pressure but still requires delivery buffers and bounded server resources.

**RECOMMENDATION** — The following is a proposed reproducible QA protocol for owner agreement. It adds no product capacity limit or service-level percentile.

| Dimension | Proposed protocol and pass rule |
|---|---|
| Conditions | Use the same release-like HTTPS QA build, frozen synthetic dataset and account permissions on §8 cohorts. Primary path is controlled corporate Wi-Fi through the normal enterprise access path. Record actual median and tail round-trip time, throughput, loss, VPN/proxy state, server load, browser build and cache state. Repeat a separate travel/cellular path where permitted. Agree which paths count before sampling. |
| Workload | Include similar and long names, the three punctuation fixtures, mixed people/groups, both categories alone, 0/1/15/16, multi-page sets of at least 31, 199/200/201, large authorized groups, deep reports and the largest representative query. Probe below, at and above the configured 1,000 upper bound with the API owner. Measure actual returned totals and bytes. No assumed entitlement to 1,001 rows. |
| Suggestions | Per agreed device/orientation/network cell, use 100 completed eligible input trials with known matches, for example 20 distinct queries × five runs including first and repeated use. Start at the last qualifying input event, including the 500 ms debounce. Stop at the first rendered, enabled, correctly identified selectable result, verified by interaction. At least 95 of 100 must finish within 2,000 ms. Keep eligible failures/timeouts in the denominator. Report deliberately superseded input separately. |
| Full search | Per cell, propose 30 observations across ten representative workloads × three runs. Measure submission to a correct rendered result that can be selected or filtered. Record every duration and failure. Each agreed full-result observation must meet 3,000 ms. Do not transfer the 95% suggestion rule. Exercise empty/error recovery separately. |
| Instrumentation | Use monotonic browser/QA timings correlated with a visual or interaction trace, identifying input, dispatch, API time, parse, filtering, paint and action readiness. Include any real token wait. Measure first authenticated use and warm repeats separately. A nominal 500 ms debounce leaves 1,500 ms. A full one-second token wait on the critical path would leave about 500 ms for everything else. |
| Resource checks | Repeat 20 search → filter → detail → preview → return cycles and the largest authorized export. Record requests, canceled work, long tasks, retained DOM/Blob URLs, process memory where observable, foreground reloads, server memory, queue times and Windows latency under agreed concurrent load. Treat crashes, missing data, stale output and reproducible unbounded retention as failures. Agree numeric resource budgets from evidence. |

If workload cost exceeds targets, first isolate transport, redundant queries, filtering and rendering. Consider server paging or query changes only after proving they preserve the complete matching set and export semantics. Do not silently reduce columns, filter options or eligible data.

## 16. Technical Risk Register

Probability and impact are qualitative judgments before mitigation. **Confirmed** identifies an observed limitation of the assessed tree or check. **Potential** identifies a failure that has not been observed in the target environment. Unknown probability is intentional when an external control is missing from the evidence. Blocking status names the decision affected. Non-blocking items still require regression checks.

| ID | Description and basis | Root cause | Probability | Impact | Mitigation | Validation | Status |
|---|---|---|---|---|---|---|---|
| R01 | Potential indistinguishable iPhone and Windows requests | No trusted platform evidence supplied | Unknown | Critical | Demonstrate independent request-bound assurance covering all routes | POC-01, AC-013 | Blocking for release design |
| R02 | Potential Windows denial or mobile exposure on outage or switch change | Unknown classification, stale grants and response timing | Medium | Critical | Independent Windows branch, default-off mobile, audited revision and agreed cutoff | POC-01, OQ-021 | Blocking for enforcement |
| R03 | Confirmed multiple ungated client paths | E6/E7 write locally and E6 limit is in markup | High | High | One decision across UI and command boundaries, no local mobile generation in A | AC-012 with open views and writer spies | Blocking for default-off acceptance |
| R04 | Confirmed mock cannot demonstrate selected POST | Mock implements only GET, API source absent | Unknown in QA | High | Obtain real contract and verify selected IDs, never retry as full | POC-02 | Blocking for selected export |
| R05 | Confirmed wrong mobile selection if E7 reused unchanged | Group export passes original array | High | High | Separate mobile filtered selection from desktop source | AC-015 and AC-023, 100 → 5 | Blocking for mobile file correctness |
| R06 | Potential incomplete or unauthorized workbook | Server caps, name collisions, stale IDs, role or count changes | Medium | Critical | Authoritative source, exact identity reconciliation, reject ambiguous selections | POC-02, AC-016/018 | Blocking for export |
| R07 | Confirmed nonempty HTML accepted by E9, actual protection unknown | Size-only save check and optional properties | High with bad response | Critical | Producer checks and approved protection validation before release | POC-03, AC-014/017 | Blocking for compliant delivery |
| R08 | Potential iOS save or share failure | Asynchronous Blob, lost gesture or managed destination policy | Medium | High | Prove approved delivery and explicit user gesture if needed | POC-03 on managed devices | Blocking for enabled workflow |
| R09 | Confirmed persistent recent records | Shared local keys, late writes, no session purge found | High | Critical | Bind to login, prevent old writes, purge and recheck restored views | POC-04, AC-010 | Blocking for privacy |
| R10 | Confirmed local device-test configuration gap | Loopback origins, missing deployment substitutions and UAT file | High with supplied settings | High | Obtain actual QA release configuration, verify redirects and preflight | POC-04 and deployment review | Blocking for device validation |
| R11 | Potential wrong contact or excessive taps | Mail/UPN mismatch, scalar phone iteration, dialer and app policy | Medium | High | Normalize, validate targets and confirm managed handlers | POC-05 | Blocking for contact acceptance |
| R12 | Confirmed field inconsistencies and hover dependency | Duplicate cell, ACL flag mismatch and mouse-driven disclosures | High | High | Field-level mobile reference, semantic touch controls, preserve desktop | POC-06, AC-003/021/022 | Blocking for mobile parity |
| R13 | Potential stale results or wrong return context | Competing subscriptions, router resets and invalid page after replacement | High | High | Latest-read ownership, origin snapshots, clamp after data | POC-08, AC-009 | Blocking for return journey |
| R14 | Potential missed timing or memory pressure | Full arrays, repeated filtering, images and file buffers | Medium | High | Measure phases, remove demonstrated excess work, bound concurrency | POC-07, AC-019/020 | Blocking for timing sign-off |
| R15 | Potential desktop regression | Shared templates, CSS and Windows-specific file behavior | Medium | High | Record desktop baseline and compare both switch states | AC-023, POC-08 | Blocking for release |
| R16 | Potential unsafe group notes or sensitive telemetry | E9 trusts HTML, request errors may contain sensitive URLs | Unknown | High | Validate trust boundary and log redaction with security | Content provenance and sanitized QA telemetry review | Blocking if trust cannot be established |
| R17 | Confirmed standalone spec-compiler diagnostics and inactive file checks | TestBed host scope and dormant validator discrepancy | High for direct check | Medium | Obtain actual Karma baseline and classify pre-existing failures | §14 and normal CI run | Non-blocking for feasibility, resolve before acceptance |
| R18 | Potential image churn during navigation | More frequent view replacement and retained image URLs | Medium | Medium | Preserve queue, lazy loading and reference ownership | E11 tests and POC-07 cycle trace | Non-blocking for design |

## 17. Required Proofs of Concept

**PENDING VALIDATION** — These are proposed experiments. No result is claimed. Use approved non-production identities, synthetic records and isolated QA policy controls. A successful UI check cannot substitute for independent API evidence. Missing prerequisites leave an experiment unresolved.

| ID | Technical hypothesis and reason | Minimum experiment | Required environment | Expected result | Pass/fail criteria | Effect on design |
|---|---|---|---|---|---|---|
| POC-01 | Existing enterprise context can distinguish both platforms for every file request. E13 offers no proof. | Inventory legacy, alternate and proposed delivery paths. Pair the same eligible account on iPhone and Windows. Exercise actual GET, selected POST and retrieval independent of the UI. Check missing context, unavailable policy, mobile desktop-site mode, old/open tabs, off→on→off and a change during generation. Observe writer calls and decision records. | Security-approved QA gateway/API and identity logs, managed M1–M3 and W1, audited test switch | Server distinguishes trusted context, denies off requests and preserves Windows and reads | Pass only with documented trust source, zero mobile file bytes, zero local workbook calls and no visible entries while off, no Windows deviation and agreed OQ-021 behavior. A 404 for an unimplemented route is inconclusive. | First decision. Failure rules out all options under current controls. Seek stronger evidence or a formal requirement decision. |
| POC-02 | The API can reconstruct exactly the authorized unsliced selection. Caps and deployed POST are unknown. | Compare expected IDs and output for full and selected roles, search and profile groups, 16 matches from each page, 100 filtered to five, totals 199/200/201 and unknown, equal names, duplicate/missing IDs, changed permissions, withheld lists and search limit probes. | Actual QA contracts, approved enabled context, canonical expected IDs, role and field fixtures | Exact eligible rows and fields, no widening on error | Pass if every identity and count matches, Windows retains 100, all five roles honor original totals, ordinary people honor filtered totals, and invalid or stale selections yield no broader file. No-match handling follows OQ-019. | Reuse proven routes. Otherwise require additive selection or snapshot support before committing to A. |
| POC-03 | Protected files can reach only approved destinations. The client currently accepts arbitrary nonempty bytes. | Generate each workbook class and all roles. Open through permitted managed apps, inspect labels, protection, formula-like values, leading zeros and multiple numbers. Exercise denied destination, canceled save, missing protection, HTML/JSON, empty and corrupted files, slow asynchronous response. | Security's actual QA label policy, approved validator and Office clients, managed iPhone Edge, approved storage and restricted test account | Compliant usable file or safe denial | Pass if all eligible files open with correct content and required protection, unauthorized transfer is prevented and no invalid or unprotected file is delivered. Fail on fallback or unsupported handoff. | Select viable producer and delivery mechanism. Failure keeps activation off and requires a revised delivery choice. |
| POC-04 | Enterprise SSO can identify a continuing login and terminate mobile state safely. | Exercise allowed and denied starts, deep link, callback, refresh, expiry, logout, account change, same-user re-login, another tab, suspended Back, kill/reopen and delayed history writes. | Real HTTPS QA registration and managed policies, two accounts, identity owner, M1–M3 and W1 | Only an authenticated continuing session sees its own recent records | Pass on AC-002/010 with no stale frame, reappearing record or prior-user data, no admission change and unchanged Windows history. Classify reopen with OQ-023 first. | Choose memory or verified session-backed continuity. Require identity support if a new login is indistinguishable. |
| POC-05 | All permitted contact handoffs fit two taps on actual devices. | From each applicable visible record, try mail, Teams and every number, including a single string, multiple work/personal numbers, punctuation, alternate UPN, no handler and policy denial. | Managed iPhones, actual approved mail/Teams/phone configuration and test destinations | Correct app target, no prohibited action | Pass if each available permitted destination is handed off in at most two Directory taps, including menus, in both orientations. Verify recipient without sending messages or placing calls. Fail on an ambiguous or incorrect target. | Choose approved link forms or obtain verified target data. Escalate unavailable required handlers. |
| POC-06 | Shared tables and suggestions remain operable with touch and VoiceOver. | Evaluate representative shared-view prototypes with long values, equal names, keyboard open, rotation, enlargement, edge scrolling, last-row phone menu, hover notices, dialog close and the complete AC-022 journey. | M1–M3, real VoiceOver, agreed text and target rules, matched Windows reference | Local horizontal movement and accessible operation without loss of data | Pass AC-003/004/006/007/008/021/022 with all fields aligned, no sideways page movement, both categories selectable, no clipped action or focus trap and correct entity IDs. | Retain A if successful. Isolate problematic overlays first. Reopen DEC-023 only for demonstrated shared-view failure. |
| POC-07 | Query deadlines and sustained memory behavior hold at representative loads. | Run the timed and repeated-cycle protocol in §15, capturing backend and UI phases under normal and slow-token conditions. | Release-like QA data, agreed network/load, M1–M3 and W1, redacted measurement tools | Actionable results within the deadlines and stable repeated operation | Pass at least 95/100 eligible suggestions within 2 s including wait and every agreed full result within 3 s. Fail for missed thresholds, crashes or sustained unbounded retention. Report individual full times. | Locate UI, network or API constraint before choosing optimization or requesting a scope decision. |
| POC-08 | Mobile list context can survive nested navigation without changing Windows. | Use keyword, mixed categories, two filters and page 3. Open profile → group → member, return through each context, test same-URL reload, new tab, delayed older responses, missing results and shrink to one page. Compare desktop with switch both ways. | QA route harness and actual Edge history, matched accounts, controlled delayed responses and Windows recordings | Correct mobile origin restored, Windows unchanged | Pass AC-005/009/011/023 including original page 3, page 1 after shrink, preserved filters, no state bleed and intact desktop keyboard, widths, actions and output. | Validate entry-keyed state. Revisit tab ownership if a separate mobile tab cannot restore reliably. |

## 18. Unverified Assumptions

| Classification | Assumption | What would invalidate it |
|---|---|---|
| **TECHNICAL ASSUMPTION** | Existing enterprise infrastructure can provide trustworthy per-request platform context while preserving Windows access. | Only descriptive browser signals or indistinguishable credentials are available, or legitimate Windows users lose access during outages. POC-01. |
| **TECHNICAL ASSUMPTION** | The current API or an approved extension can prove complete, stable and authorized selections. | Silent truncation, unavailable selected POST, unstable keys or inability to reconcile changed data. POC-02. |
| **TECHNICAL ASSUMPTION** | A workbook producer and permitted iOS destination can meet the security team's rules. | Unsupported protection, missing approval or no managed transfer path. POC-03. |
| **TECHNICAL ASSUMPTION** | Identity can identify a continuing session across the supported resume cases. | No reliable distinction between renewal, restart and new SSO login. POC-04. |
| **TECHNICAL ASSUMPTION** | Existing links or approved equivalents target the intended identities and phone numbers on the fleet. | Missing handler, unsupported scheme, alias mismatch or policy denial for a required action. POC-05. |
| **TECHNICAL ASSUMPTION** | The deployed data and Windows behavior correspond to the working tree. | Different release versions, account permissions, overrides, membership thresholds or actual browser behavior. Capture the reference before comparing. |
| **PENDING VALIDATION** | Ten recent people and ten recent groups, newest first and deduplicated, is a proposed mobile default. | Product selects another count/order or identity requires a different continuity model. The session boundary remains mandatory. |
| **PENDING VALIDATION** | Proposed device, workload, sample and accessibility checks represent the deployment. | Fleet inventory, company standards, measured QA conditions or real workloads differ. Confirm the test matrix before collecting acceptance evidence. |

## 19. Required Requirement Clarifications

No closed discovery decision is reopened by default. The following items need a recorded answer.

| ID | Owner | Decision and recommended position | Effect |
|---|---|---|---|
| OQ-019 | Product owner | Suppress zero-match exports or permit a protected empty workbook? Prefer suppression with a clear-filter action, as proposed by AC-024. Never fall back to unfiltered output. | Determines zero-result controls, API response and tests. |
| OQ-020 | Security and operations | Specify the label, encryption, markings, permitted destinations and proof of compliance for every workbook class. Name the approver and switch operator. Require an auditable approval and disable path. | Mandatory before activation. Determines whether option B is even eligible. |
| OQ-021 | Security, identity and API owners | Define how to resolve unknown platform, policy outage, stale open views and in-flight switch changes. Specify maximum propagation and the point of no return. Prefer positive Windows identification and renewed authorization before mobile release. | Mandatory before accepting enforcement. Neither blanket denial of unidentified Windows users nor implicit Windows access satisfies both rules. |
| OQ-022 | Accessibility owner and QA | Which standards, text scales, target sizes, exceptions and VoiceOver journeys are mandatory? Use §8 as a proposed starting point. | Establishes measurable AC-021/022 checks. |
| OQ-023 | Identity owner | What proves that a reopened tab belongs to the same authenticated session? Identify renewal, expiry, logout and new SSO boundaries. Suppress prior state until continuity is proven. | Determines whether memory alone suffices and what must survive a reload. |

**RECOMMENDATION** — Product and QA should confirm the proposed recent-list default, AC-025 recovery behavior and the test protocol in §15. Count selections made inside Directory toward the two taps. Record the handoff boundary for OS prompts and organization entries that currently link only to a profile. Confirm the authoritative group identity where names collide and retain the supplied desktop baseline for discrepancies. These are test and data clarifications, without authorization to change desktop behavior.

If POC-01 shows indistinguishable requests, the simultaneous denial and preservation requirement is **NOT FEASIBLE UNDER CURRENT CONSTRAINTS**. First consider a trusted enterprise decision at an existing protected gateway or API while preserving the current admission rules. If no such distinction can be established, product and security must explicitly choose whether to defer the release, revise the first-release export scope with a separately enforceable safe boundary, or change the Windows compatibility requirement. A hidden button, a disabled default or postponing activation alone cannot satisfy independent denial.

## 20. Technical Readiness Assessment

**Final verdict — REQUIRES PROOF OF CONCEPT**

| Decision | Readiness |
|---|---|
| Reuse of Angular stack and existing read contracts | Supported by repository evidence for further evaluation. No framework migration or unconditional read-API change is justified. |
| End-to-end solution design | Conditional on trusted enforcement, preservation of Windows behavior, session continuity and a viable protected delivery path. |
| Device and performance acceptance | Outstanding. Collect the matched Windows baseline, physical-device evidence and timing observations in §§8, 15 and 17. |
| Implementation, rollout and mobile activation | No authorization is implied. Mobile export must remain off until all applicable controls and approval are demonstrated. |

**Recommended next decision** — Have the identity, security and API owners establish the trust evidence and complete the paired-platform denial experiment in POC-01. In parallel, obtain the actual HTTPS QA configuration, fleet inventory, API release contracts, Windows baseline and answers to OQ-019 through OQ-023. Review the outcome against DEC-007, DEC-013 and DEC-023 before selecting a final design. The remaining proofs determine whether the preferred shared presentation, exact selection, session model and managed delivery meet acceptance.
