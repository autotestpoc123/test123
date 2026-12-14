# Independent design review of the directory on Windows 11 and iPhone Edge

13 December 2026 · Working-tree assessment · For product, identity, API, endpoint, release and QA owners

## 1. Executive summary

**Keep the shared Angular application. Revise the acceptance contract before treating the design as ready for delivery.** The proposed table wrappers, shared filters and targeted input changes fit this application. The highest priority is to establish which UI and API are being extended. Neither local candidate builds. The managed sign-in path and authorization to deliver protected workbooks remain unproved. A front-end-only commitment would leave both business outcomes outside the team's control.

| Decision | Independent verdict | Decisive evidence |
| --- | --- | --- |
| Technical Feasibility | **Conditionally Feasible** | Shared components and existing libraries cover much of the UI. Managed identity, authoritative exports and device delivery need deployed evidence. |
| Design Readiness | **Requires Revision** | The design records approval while its own prerequisite identity and report decisions remain open. It also needs explicit parity rules for roles, external actions and resume. |
| Jira Backlog Readiness | **Ready with Prerequisite Spikes** | The baseline, support matrix, sign-in and export investigations have concrete exit tests. Keep dependent stories conditional. |
| Implementation Readiness | **Blocked** | The supplied tree fails production and optimized QA compilation. There is no demonstrated equivalent buildable release baseline. Independent investigation, fixtures and evidence collection can proceed. |

[Findings](#findings) · [Risk register](#risks) · [Validation activities](#validation) · [Test results](#results) · [Decision](#decision)

The recorded user approval stands. This review does not authorize changes in desktop behavior. I did not consult historical reviews, resolution matrices or previous model reports. I assessed the [approved design](approved-design.md) against the current files, checked the [business proposal](proposal.md) and [operative validation plan](validation-plan.md), and consulted the linked external documentation below. The [draft export interface](../../group_filtered_excel_export_backend_design.md#L23) was treated as a proposal only.

**How to read the evidence.** D means approved-design.md, V means validation-plan.md and Prop means proposal.md. Numbers after these labels are file lines. R1–R9 are the requirements in section 3. Source paths are relative to the repository root, or to `src/app/` for application code. For example, `user-table.ts` below abbreviates `components/common/user-table/user-table.component.ts`. The same convention applies to other component extensions and to top-level views under `components/`. Lines are one-based. For the two components that changed during review, use the 20:35 China time snapshot identified in section 12 unless explicitly labeled initial. `OIDC` line references point to `node_modules/angular-auth-oidc-client/fesm2022/angular-auth-oidc-client.mjs`.

| Mark | Evidence status |
| --- | --- |
| S | Verified from source code, configuration or installed package implementation |
| Dox | Verified from documentation linked beside the claim. Product guidance is bounded by platform, version and tenant. |
| T | Verified through executed tests or local checks, with scope in section 12 |
| I | Reasonable inference or review judgment, including consequences and recommendations |
| P | Pending validation. No deployment, policy or user outcome is inferred from the presence of code. |

## 2. Current design strengths

- **A concrete desktop invariant.** D9–11, 85–95 and V94–107 keep every existing column and filter, constrain horizontal motion to the table, and compare ordered results as well as appearance. Retain the 15-row page, independent table instances, keyboard escape and 1 CSS pixel root overflow tolerance.
- **Distinct report semantics.** D37–59 correctly separates ordinary people, ordinary groups and group roles, distinguishes total membership from filtered rows, and acknowledges that a missing Members table may be intentional. The clicked selection remains stable while a filter changes.
- **Useful security boundaries.** D20–32, 75–80 separate the issuer and subject from business fields, a renewed session from a new login, and application cache reuse from HTTP authorization. They demand late-result suppression, removal of the HTML trust bypass and explicit authorization of file delivery.
- **Proportionate fallback decisions.** D79, 85, 111–115 favor measured image and overlay choices, optimized QA, real devices and recoverable artifacts. Keep those decisions. The validation plan already contains negative tests, a second-click save experiment and memory alternatives. The findings distinguish missing decisions from safeguards already specified.

## 3. Requirements coverage assessment

The following requirement keys are local to this review. “Covered” describes design intent. No row constitutes platform certification.

| Key and business outcome | Design coverage | Remaining acceptance decision |
| --- | --- | --- |
| R1 • Supported estate and Windows parity | Partial. D9, Prop19–31, V94,105 require Windows 11 and managed iPhone Edge, oldest/current phones and shared data. | Record actual supported combinations, channels, update policy and known-good Windows results. Use 320 CSS px as a stress case alongside the actual devices. |
| R2 • Enterprise entry, deep links and exit | Substantial, conditional. D18–28, V21–34 address SPA and gateway initiation, environment checks, callback, 401/403 and logout. | Choose one initiator and cloud registration. Define MFA, renewal, resume, device denial, multi-tab and post-logout behavior. |
| R3 • Session isolation, storage, photos and notes | Substantial, conditional. D30–32,75–80, V39–58 define per-viewer state and release. | Sign off token storage separately from history. Define unavailable storage, restoration, photo revalidation and safe note formatting. |
| R4 • Suggestions, full results, history and details | Partial. D87–95, Prop21, V63–66 cover punctuation, both categories, view flags and input methods. | Freeze empty, short, no-match, error, retry, same-route and back-navigation behavior. Include direct profile, organization and group entry points. |
| R5 • Data tables, forms and accessible interaction | Strong geometry and filtering. D85–95, V94–107 include orientation, VoiceOver and keyboards. | Add field names, touch target checks, notification visibility, dialog focus containment and restoration, group option inventory and action eligibility. |
| R6 • Group identity, role meaning and counts | Partial. D64–70, V110–118 define canonical keys, viewed subject and missing counts. | Reconcile all role options, action subject, ACL and management fields. Define unknown versus no role and downstream Excel compatibility. |
| R7 • Exports, authorization and delivery | Partial. D37–59, V121–133 give detailed boundaries. | Select a deployed contract, per-family protection, recipient application, supported role combinations and response checks. Resolve unknown totals and full-report freshness. |
| R8 • Contacts and external workflows | Partial. D89,93, V61–67 cover Teams and some gestures. | Record required handlers, correct destination identities, policy-denied outcomes and which external handoffs are business critical. |
| R9 • Reliability, performance, deployment and recovery | Partial. D109–115,129, V70–89,133 define comparative measures and restoration. | Establish a passing input set, measured tolerances, failure handling and a QA-to-release mapping. |

**Proposed scope boundary for owner confirmation.** Preserve all Windows business entries from the actual deployed reference, including profile Groups opening a new tab, organization expansion, descriptions and help, contact actions, group requests and all existing report choices. Test each required phone workflow through its approved handoff. Opening another service and completing that service's transaction have different owners. Record the required endpoint of each test. No new advanced search engine, uploader, PDF viewer, printing flow, offline directory, unmanaged phone support, iPad or alternate browser certification is implied. Include an existing dependency if the production inventory shows it is used. Do not silently retire a Windows feature because the local template is incomplete.

## 4. Technical feasibility and current implementation

### Baseline and dependencies

**S/T.** HEAD was `6f53b1e78f92c11f785cce22c30759ccab5742aa`. The workspace already contained staged, unstaged and untracked inputs, including the lockfile, design and specs. HEAD alone cannot reproduce it. D13's historical input count and external commit pair do not identify this build. The approved file SHA-256 was `02818edc2ed36553dcbb77832dcc02bf5c921e5b1d0e28bdae5679da99dcdb4c`.

I compared direct dependencies in [package.json](../../package.json#L15), [package-lock.json](../../package-lock.json) and installed manifests. Resolved lock and installed direct versions agreed. The environment used Node 24.14.1 and npm 11.11.0.

| Area | Actual versions and implications |
| --- | --- |
| Angular | Core, router, compiler, compiler-cli, forms, browser packages, animations and localize 21.2.25. CLI and build-angular 21.2.29. CDK and Material 21.2.14. |
| Language and runtime | TypeScript 5.9.3, RxJS 7.8.2, Zone.js 0.15.1. `tsconfig.json:4–26` enables strict checks, strict templates and ES2022. [Angular compatibility](https://angular.dev/reference/versions) and inspected peer ranges support retaining this stack. |
| UI | Bootstrap 5.3.8, ng-bootstrap 20.0.0, ngx-bootstrap 21.2.2, Popper core 2.11.8, legacy popper.js 1.16.1, jQuery 3.7.1, Bootstrap Icons 1.13.1, Font Awesome 4.7.0. Multiple installed packages do not imply multiple active controllers on each element. |
| Identity, data and files | angular-auth-oidc-client 19.0.2, `xlsx` aliased to @e965/xlsx 0.20.3, file-saver 2.0.5, print-js 1.6.0, typedjson 1.8.0, underscore 1.13.8, datejs 0.0.2, date-fns 3.6.0. |
| Test infrastructure | Karma 6.4.4, karma-chrome-launcher 3.2.0, karma-jasmine 5.1.0, jasmine-core 5.1.2, Express 4.22.1 for the mock. |

### Runtime paths to preserve

| S • Entry and evidence | Existing behavior and recommended reuse |
| --- | --- |
| [Bootstrap](../../src/main.ts#L7), [AppModule](../../src/app/app.module.ts#L44) 44–100, [router](../../src/app/app-routing.module.ts#L13) 13–78 | Client-rendered NgModule application, explicitly declared components, forms, ng-bootstrap, ngx-bootstrap Typeahead, CDK Clipboard, DI interceptors. The eight business entries are `/`, `/search`, `/search/:filter`, `/user`, `/user/:id`, `/group`, `/group/:id` and `/advancedsearch`. Preserve four public auth/status routes. |
| [Home](../../src/app/components/home-view/home-view.component.ts#L39) 39–71,91–142, `home-view.html:3–24`, `service/search.service.ts:16–37` | Home owns history and full search. `SearchResultViewComponent` is declared but is not the routed search component. Full results use `EnableSizeLimit=false`. Suggestions default to true. History hides filters and downloads. |
| `navigation-bar.html:19–84`, `navigation-bar.ts:43–109,120–196` | Async typeahead, 500 ms and three characters, custom mixed panel, up to ten of each type, two View all links with opposite flags. Suggested people hide Building, MSID and Cost Center. The service independently returns EMPTY below two characters. |
| `user-view.ts:48–140`, `user-view.html:52–79`, `profile-view.ts:30–46`, `common/org-user-item/org-user-item.component.html:1–16` under `components/` | Self and other profiles share detail loading. Bootstrap tabs expose profile and groups. Reports, co-reports and contingents can collapse above ten. Reuse existing organization links and avatars. |
| `group-view.ts:31–85`, `group-view.html:30–90,185–249` | Email, static group service requests, informational alternatives, settings and conditional role tables. Admins are gated on Global groups. `/group` without an ID has no fetch in this handler. Confirm the expected empty entry with product. |
| `advanced-search-view.ts:9–11` and `.html:1–32`, `user-view.html:6–12`, `angular.json:48–60` | Advanced search contains placeholder tab content. Edit photo is an external placeholder link in this snapshot. Print.js is bundled. Searches of active app code found no native file upload, FormData workflow, PDF/document viewer or print invocation. The adjacent import utilities are not evidence of browser upload. |

**S/P.** No mapped production UI/API binaries, enterprise accounts, tenant policies, server traces, usable phone session or physical iPhone were available for this assessment. `backendApi/Program.cs:4–63` is a service-registration fragment. The adjacent `../api/src/FirmwideDirectory.API` tree contains project and import material, with no corresponding directory/export controller or complete authentication pipeline located. The local API project reference to ASP.NET Core and SharpZipLib 1.4.2 does not establish the deployed framework or services. No live API or production attempt was made.

## 5. Browser compatibility assessment

**Dox/T.** Microsoft documents [Chromium-based Edge on desktop](https://learn.microsoft.com/en-us/microsoft-edge/web-platform/site-impacting-changes). Its [iOS engineering description](https://blogs.windows.com/msedgedev/2017/10/05/microsoft-edge-ios-android-developer/) identifies WKWebView and WebKit. That description dates to 2017. Apple permits entitled alternatives in the [EU from iOS 17.4](https://developer.apple.com/support/alternative-browser-engines/) and [Japan from iOS 26.2](https://developer.apple.com/support/alternative-browser-engines-jp/). These rules do not establish that Edge has switched engines. Use WebKit as the iPhone test hypothesis. Confirm the distributed Edge build, OS, region and vendor engine information with endpoint management. Where exact engine evidence is unavailable, mark it unknown and test required capabilities directly. A desktop user-agent override cannot establish this.

[Microsoft's OS policy](https://learn.microsoft.com/en-us/deployedge/microsoft-edge-supported-operating-systems) rolls with the latest two iOS major versions. [Angular 21's browser baseline](https://angular.dev/reference/versions#browser-support) is 2025-10-20. Running the installed builder's `getSupportedBrowsers(process.cwd(), console)` returned minimum entries `edge 111` and `ios_saf 16.4` in their respective families. See `@angular-devkit/build-angular/node_modules/@angular/build/src/utils/supported-browsers.js:15–35` under `node_modules`. Those are tooling targets. Neither establishes a supported enterprise Edge app version.

**Recommended release matrix (P).** Record Windows 11 build, Edge channel and exact oldest approved and current patches, standard zoom and zoomed layout. For each in-scope iOS major, record the actual oldest approved and current model/OS patch/Edge app combinations, including the narrowest and lowest-memory devices, distribution region, management mode, policy revision, keyboard and network. Deduplicate identical combinations. If only one combination is managed, document that explicit limit. Retest critical journeys after a major OS/browser, gateway or policy change. Do not publish an unbounded “iOS Edge supported” claim.

| Area | Desktop and iPhone implications, with documented limits | Required evidence on the application |
| --- | --- | --- |
| JavaScript and APIs | Both must load the optimized modules and globals. The CLI target cannot supply missing browser APIs or policy grants. `user-avatar.ts:61–85` already falls back to eager load without IntersectionObserver. | Inspect actual cold boot, Web Crypto during PKCE, observer loading, object URLs, storage failure and active request count. Avoid browser-name branches and speculative polyfills. |
| CSS, scrolling, touch and keyboard | `src/index.html:6–8` sets the base and device viewport. `src/styles.css:26–49` scrolls the root and clips descendants. [Bootstrap 5.3](https://getbootstrap.com/docs/5.3/content/tables/#responsive-tables) warns of menu clipping. [Visual viewport](https://developer.mozilla.org/en-US/docs/Web/API/VisualViewport) height can change under the keyboard independently of layout. | Keep vertical page scroll, local horizontal table scroll, wrapping and zoom. Measure focused fields, suggestion panel, safe edges and close controls in both orientations with browser chrome and keyboard present. Use viewport events only for a demonstrated positioning gap. |
| Pointer, hover and accessibility | Mouse hover, Tab and right-click remain useful on Windows. [Native touch panning and zoom](https://developer.mozilla.org/en-US/docs/Web/CSS/Reference/Properties/touch-action) can take over a pointer gesture. No active application context-menu dependency was found. | Keep real links and native menus where appropriate. Never require hover, long press, dragging or right-click as the sole action. Test diagonal scrolling and activation with touch, keyboard and VoiceOver. Use [WCAG 2.2](https://www.w3.org/TR/WCAG22/) 1.4.10, 2.1.1, 2.4.7, 2.4.11 and 2.5.8 as proposed checks, including 24×24 CSS px targets or documented exceptions. |
| Clipboard and permissions | CDK 21.2.14 uses a temporary selection and `execCommand('copy')` in `@angular/cdk/fesm2022/clipboard.mjs:4–35`. [Async Clipboard](https://developer.mozilla.org/en-US/docs/Web/API/Clipboard_API) has distinct activation and permission behavior across engines. [Managed transfer rules](https://learn.microsoft.com/en-us/intune/app-management/protection/ref-settings-ios) can restrict paste independently. | Verify copy result and actual permitted destination separately, plus denied paste. Keep readable values and announce failure. `src/web.config:32` denies several device APIs including camera. Verify delivered permissions. No need to request broader grants. |
| Files, previews and printing | [File inputs](https://developer.mozilla.org/en-US/docs/Web/HTML/Reference/Elements/input/file) depend on a picker. No corresponding app flow was found. Preview here is protected JPEG. `object-src 'none'` in `src/web.config:41` also makes embedded object-based preview an unsafe assumption. | Validate real JPEG decode and workbook opening in the approved app. If external photo edit or a document handoff is required, test its picker, cancel, allowed source, denied target and return on device. Do not claim inline PDF or Office support from desktop behavior. |
| Download, new tab and protocol redirects | [FileSaver guidance](https://github.com/eligrey/FileSaver.js#ios) flags iOS activation restrictions. Installed `file-saver/src/FileSaver.js:79–106,130–162` includes a deferred anchor click and popup fallback. [Popup gating](https://developer.mozilla.org/en-US/docs/Web/API/Window/open#description) and managed open-in controls differ from an ordinary link. | Test direct and delayed exports, repeated taps, cancelled save, wrong content, return from another app and unavailable handlers. A successful Blob, new tab or library call does not establish a delivered file. |
| Storage, cookies and lifecycle | [WebKit's tracking policy](https://webkit.org/blog/10218/full-third-party-cookie-blocking-and-more/) cautions against dependence on third-party cookies. Exact managed Edge settings remain P. [beforeunload](https://developer.mozilla.org/en-US/docs/Web/API/Window/beforeunload_event) is unreliable on mobile. [pageshow](https://developer.mozilla.org/en-US/docs/Web/API/Window/pageshow_event) includes restoration. | Verify first-party redirect, refresh, storage denial/eviction, tab suspension, lock, restored page, process restart and loss of connectivity. Recheck identity before protected work on restore. |

## 6. Authentication and enterprise integration

### What runs today

1. **S • Configuration.** `data/constants.ts:2–9` builds version, search, photo and directory URLs from the environment. Both `src/environments/environment.qa.ts:2–3` and `environment.ts:2–3` set `production: false` and HTTP localhost, ports 7194 and 8443 respectively. On a phone, loopback addresses the phone. The three-part path through `service/config.service.ts:22–52`, `auth/auth-config-http.module.ts:10–49` and `auth/auth-config.qa.ts:5–21` takes the environment from the version response. Missing values can error, unknown values fall back to production, and a recognized but wrong environment is accepted. The version string is not checked there. A localhost-style scope identifier alone does not tell us the network endpoint or prove a wrong audience.
2. **S • Login.** `app-routing.module.ts:13–70` returns true for all eight business guards. `app.component.html:1–7` conditions just the navigation bar. `app.component.ts:20–54` calls `checkAuth()`, copies an access token and business account field, then observes selected auth events. `navigation-bar.ts:43–54` and `user-view.ts:74–84` also call `checkAuth()`. `auth.component.ts:11–17` has an empty init. No active explicit SPA login launch was found on those paths. That cannot identify a deployed upstream gateway.
3. **S • Token and renewal.** QA requests code flow, offline access, silent renewal and refresh tokens with `autoUserInfo: false`. OIDC 1295–1296,1656–1661,1702–1714 implements a refresh-token choice and S256 PKCE. OIDC 246–273,322–330,1086–1088,2359–2374,5884–5896 and `app.module.ts:97–100` persist access and authentication results, including a refresh token if issued, in localStorage. `service/auth.service.ts:6–25` keeps another in-memory copy with no expiry or session generation. No issued token or lifetime was inspected.
4. **S • Dispatch.** DI order is library AuthInterceptor, OidcAuthorizationInterceptor, CustomInterceptor (`app.module.ts:81–100`). The loader supplies no `secureRoutes`, so the library's empty-list path passes through (OIDC 5859–5881). The custom authorizer uses substring matches, polls 20 × 50 ms, then sends even if no token arrived (`interceptor/oidc.authorization.interceptor.ts:14–46`). Its Promise and `lastValueFrom` own the inner subscription. A consumer unsubscribe cannot by itself stop that wait or the inner HTTP operation. [Angular's cancellation behavior](https://v21.angular.dev/guide/http/making-requests#http-observables) applies when teardown reaches HttpClient.
5. **S • Errors and exit.** `interceptor/custom-request-interceptor.service.ts:19–46,69–98` adds Cache-Control and Pragma on non-photo requests, bypasses global export alerts, rethrows photo errors, has a quiet 403 branch, handles 302 and calls status 0 a login failure. A browser may deliver final HTML or a network error after a redirect. The root navigates to logout on selected failures. `logout.component.ts:10–15` sends Login to `/`. No explicit provider logout or coordinated data retirement was found there. The cookie helper (`service/cookie.service.ts:17–24`) has no identified auth caller. It cannot establish gateway cookie attributes.

### Recommended decision and constraints

**I/P • Prefer one SPA-initiated top-level code flow** if the identity owner can demonstrate it. Confirm the deployment manifest before trusting the public version response. Keep callback and status routes public. Let one verified result drive the shell, guard, profile and dispatch. Verify that [partial-route auto-login](https://www.angular-auth-oidc-client.com/docs/documentation/auto-login) and library navigation consume one validated internal URL. OIDC 1241–1273,3144–3159,4660–4663,5738–5768 can save, remove and navigate it. Test default navigation as well as saved links before adding any parallel redirect store. Use registered absolute HTTPS login and [post-logout callbacks](https://openid.net/specs/openid-connect-rpinitiated-1_0.html#RedirectionAfterLogout) with the actual base path. Keep the Router landing route local.

**I/P • Gateway initiation is viable only with an explicit handoff.** Document who challenges, owns callback/session/CSRF and revocation, and how the SPA obtains a verified principal and authorized API access. If using a gateway session instead of a browser bearer, require the corresponding authenticated session endpoint and server-side resource enforcement. Do not run both login orchestrators. Inventory site, origin, path, lifetime, Secure, HttpOnly and [SameSite](https://developer.mozilla.org/en-US/docs/Web/HTTP/Reference/Headers/Set-Cookie) per cookie. Exercise actual redirect methods and credential mode. No weakening of cookie, TLS, MFA or conditional access controls is justified.

**Dox/P • Validate the cloud and managed identity.** QA uses a [Microsoft Entra China authority](https://learn.microsoft.com/en-us/entra/identity-platform/authentication-national-cloud). Verify the separate registration, issuer, tenant, API audience and consent with that cloud's operator. Confirm actual MDM/MAM provider and [regional availability](https://learn.microsoft.com/en-us/intune/fundamentals/china). For the documented [Edge app-based Conditional Access and SSO path](https://learn.microsoft.com/en-us/intune/app-management/configuration/configure-edge-ios-android), check iOS Authenticator registration, work profile, compliance and [browser conditions](https://learn.microsoft.com/en-us/entra/identity/conditional-access/concept-conditional-access-conditions). The tenant’s actual settings remain unverified.

**Dox/P • Establish renewal and exit semantics.** Validate [SPA code-flow registration](https://learn.microsoft.com/en-us/entra/identity-platform/v2-oauth2-auth-code-flow), state, nonce and PKCE. Review QA's refresh nonce option and time tolerance with identity. The [Entra SPA refresh-token guidance](https://learn.microsoft.com/en-us/entra/identity-platform/refresh-tokens) documents an original 24-hour window for `spa` redirects, including replacement tokens. Verify applicability and shorter policy challenges. Do not encode that value as an access-token lifetime. Ask the IdP to document applicable [refresh-token replay controls](https://www.rfc-editor.org/rfc/rfc9700.html#section-4.14). Separate local invalidation, gateway termination, provider sign-out and residual token validity. If immediate API invalidation is required, obtain server-side evidence. Clearing the UI cannot guarantee it.

## 7. Architecture and alternative solutions

| Criterion | A • Adapt existing components in place | B • Extract only failing presentation controls |
| --- | --- | --- |
| Technical feasibility | High for table wrappers, wrapping, real buttons and component-local state. | High for a shared suggestion list, inline contact disclosure or modal where library behavior demonstrably conflicts. |
| Requirements coverage | Preserves columns, input semantics, Windows entry points and business services. Verify overlay position. | Same data contract. Can remove dependence on a floating panel or conflicting event ownership. |
| Implementation complexity | Lower. CSS and a few explicit state transitions in current templates. | Moderate. Requires input, output, focus and lifetime contracts, plus call-site adaptations. |
| Maintainability | Lowest initial footprint. Keep one matching function per table. | Better isolation if multiple call sites need an identical fix. Adds a component boundary. |
| Security | Existing protected paths still need the decisions in section 6. | Same obligations. Pass only required view data, with no token storage in controls. |
| Backward compatibility | Easiest to compare with the known desktop behavior, especially native links. | More risk of changing desktop keyboard order and menus. Require equivalence tests. |
| Testing effort | Shared scenario matrix plus viewport and real-device checks. | Same matrix plus control contracts, host integration and edge-case focus tests. |
| Deployment impact | Same Angular bundle and pipeline. Identity and API sign-offs remain. | Same release unit. Recheck initial bundle and component style budgets. |
| Long-term ownership | One team and one rendering path. | Justified when it removes repeated workarounds. Otherwise higher maintenance cost. |

**Layout details.** At narrow widths, let the quarter/half/quarter header in `navigation-bar.html:9–20,86–104` wrap. Bound the existing 800px suggestions panel by the visible width and available height. Stack the fixed `col-3` group blocks (`group-view.html:88–134`) and allow contact labels and long values to wrap independently. Preserve the desktop four-column arrangement. Keep native headings, filter controls and body cells in one table, outside controls stationary, and an accessible name on each scrollable wrapper. Set breakpoints from observed clipping. A fixed header or new touch handler is unnecessary without a demonstrated requirement.

**Recommendation.** Start with A. Introduce B per failing control only after reproducing the problem in the target build. For example, test the existing ng-bootstrap body container on a clipped last-row menu, then try an inline disclosure if anchoring fails. Keep a small delivery boundary in the existing Excel service if asynchronous save needs an explicit second action. There is no demonstrated need for a separate mobile application, platform service hierarchy, framework migration, new component library or global store.

<a id="findings"></a>

## 8. Prioritized design findings

Each entry gives the design lines, related requirement, severity, blocking class and exact validation activity in section 11. **A** blocks independent design approval. **B** blocks the named implementation stream. **C** requires implementation-stage validation before release. **D** is accepted or deferred within a specified boundary. Severity reflects consequence, independently of timing. The recommendations and potential consequences are I. An S observation is local, even where the approved design already describes a remedy.

<a id="f01"></a>

### F01 · The named baseline cannot currently serve as the regression reference

**Critical · B · D11–13,109–115,129 · R1/R9 · [Q0](#q0)**

**S/T.** Production and optimized QA both report NG5002 in [group-table HTML](../../src/app/components/common/group-table/group-table.component.html#L26) lines 26 and 139 and [navigation HTML](../../src/app/components/common/navigation-bar/navigation-bar.component.html#L146) line 146. Both also reject `onImageLoad` in `user-avatar.html:7`. During this review the avatar and people table TypeScript files changed independently of my work. The initial `trace` diagnostic disappeared. At the repeated check, [user-table.ts:18–45](../../src/app/components/common/user-table/user-table.component.ts#L18) defines `ServerExportRole` and a `serverExport` output. Its template still references `serverExportRole` and `exporting` at lines 19–27, the class body still expects `groupExport`, `canExport` and missing services at lines 227–277, and `group-view.html:192,200,209,217,226` still binds `groupExport` (NG8002). The full suite stops during compilation of the table and its export spec.

**Impact and action.** No runnable local candidate can establish the desktop interaction baseline or prove optimized QA behavior. Prefer a release-owned, reproducible working set matched to the actual deployment. Otherwise resolve the discrepancies as separately authorized baseline work and rerun both builds and the complete suite. Review the malformed MSID rendering at `user-table.html:177` even though it was not separately diagnosed. Do not attribute these failures to the deployed application.

<a id="f02"></a>

### F02 · The identity decision is still a design prerequisite

**High · A · D18–28,100–113, DR-001/006 · R2/R9 · [Q1](#q1)**

**S/P.** The loader, routes and callback evidence in section 6 agrees with V23–34. `src/web.config:5–12` rewrites non-files and non-directories to the shell with no explicit API exclusion. `angular.json:64–133` combines optimization and environment replacements but supplies no reachable enterprise QA address. The independent manifest, single initiator and both devices' equivalent protected reads have not been shown.

**Impact and action.** Successful rendering at a gateway can coexist with no usable API session. Choose one flow under section 6 and amend the readiness record to distinguish recorded approval from operational evidence. Prove authorization, logout and deep links through the actual topology before choosing the dependent implementation. For separate origins validate [CORS](https://developer.mozilla.org/en-US/docs/Web/HTTP/Guides/CORS) including the custom cache headers, IdP HTTP requests and exposed response headers if consumed. An already authorized same-origin proxy is a fallback.

<a id="f03"></a>

### F03 · Role export requires an enforceable decision and a feasible test matrix

**High · A · D37–59,105–109, DR-002 · R7 · [Q2](#q2)**

**S/T/P.** [UserTableComponent](../../src/app/components/common/user-table/user-table.component.ts#L254) 254–279 still contains branches for role GET when unfiltered and generic label metadata with local generation when filtered. F01 prevents treating either branch as runnable in this snapshot. [GroupMembersExportService](../../src/app/service/group-members-export.service.ts#L21) 21–36 sends no group, role or selection to the metadata endpoint. `mock-server/group-members-export.test.js:7–39` deliberately expects POST 404. `group-view.ts:54–65` falls back through route ID to display name, treats absent count inputs as zero and exposes Admins only for Global. `data/mail-group-global-full.ts:7–15` declares Admins. `data/mail-group-cod-full.ts:8–13` does not.

**Impact and action.** A label alone cannot decide the caller's export right. A blanket positive test for both directory types × five roles may require unsupported data. Have API and data owners sign an applicability grid including explicit rejection or non-applicability for unsupported cells, unknown total, stale or partial expansion and group-key resolution. Never silently use name as identity. Confirm authoritative group size and stable row IDs before agreeing to the proposed POST. Prefer existing verified scoped service behavior. Accept local generation only with written equivalent authority and protection. Preserve the two filterable roles and treat missing detail at 200 separately. Contract choice gates design. Real file delivery gates release.

<a id="f04"></a>

### F04 · Authorization state and return navigation share storage across tabs

**High · B · D20–32, CM-004 · R2/R3 · [Q3](#q3)**

**S/Dox.** In addition to section 6, OIDC 1377–1411 and 1241–1273 store nonce, state, verifier and redirect against the same configuration. The app overrides the [library's default storage](https://www.angular-auth-oidc-client.com/docs/documentation/custom-storage). Browser [storage events](https://developer.mozilla.org/en-US/docs/Web/API/Window/storage_event) reach other same-origin tabs. `user-view.html:77–79` explicitly requests a new group tab. No coordinated application recovery on restore was found.

**Impact and action.** Two pending sign-ins could overwrite the intended record or invalidate a callback. A sleeping tab could retain an old in-memory principal. Require an identity/security decision on localStorage lifetime and script exposure, separate from history retention. First test library behavior with simultaneous tabs. Serialize interactive sign-in or isolate per-tab transaction state through a supported storage configuration if needed. Preserve logout propagation and test the new-tab experience. Keep all protocol validation. Never copy tokens into URLs, diagnostic reports or new ad hoc stores.

<a id="f05"></a>

### F05 · Waiting, cancellation and error handling need one request policy

**High · B · D28–32, R2-02 · R2/R4/R9 · [Q4](#q4)**

**S/Dox.** The interceptor chain in section 6 decouples Angular cancellation from final dispatch. OIDC 1945–1985 also uses HttpClient. The custom substring test has no parsed origin, port, method or path boundary. The current error path logs raw errors and treats connectivity as login failure. V81–89 usefully require zero old dispatches.

**Impact and action.** A cancelled action could continue waiting or dispatch with a different session. Network loss, expiry and permission denial require different recovery. Keep one owner of directory bearer attachment and preserve observable teardown through the final handler. Match the signed destination and exact public version GET. Keep discovery, token exchange and other approved protocol calls independent of directory authorization. Check generation before send and side effects. Handle one bounded renewal per current session, distinguish 401, 403, offline and wrong content, redact diagnostics and avoid automatic export replay. Verify the final request with both registered interceptors before considering removal of redundant behavior.

<a id="f06"></a>

### F06 · History failures and note rendering intersect with credential persistence

**High · B · D30–32,75–80, DR-003/005 · R3 · [Q5](#q5)**

**S/Dox.** [LocalStorageService](../../src/app/service/local-storage.service.ts#L17) 17–85,100–104 stores whole account/group inputs and parses without recovery. `service/user.service.ts:18–36` and `service/group.service.ts:18–26` write inside HTTP taps. `home-view.ts:116–136` parses before display. `group-view.html:90` still calls [SafeHtmlPipe](../../src/app/pipes/safe-html.pipe.ts#L11), which uses `bypassSecurityTrustHtml`. See [Angular security](https://angular.dev/best-practices/security) and [OWASP storage guidance](https://cheatsheetseries.owasp.org/cheatsheets/HTML5_Security_Cheat_Sheet.html#local-storage).

**Impact and action.** A failed history write can turn a valid detail response into an error. Trusting directory HTML bypasses a framework safeguard in a credential-bearing origin. No deployed exploit or exposure is asserted. Retain D80's plain text or normal Angular sanitization, verify permitted links and formatting, and require that change before live directory data is accepted. Use minimal owner-approved history fields and handle denied, full or malformed optional storage independently. If permitted, fall back to session-only history. Fail closed when identity storage itself cannot be validated.

<a id="f07"></a>

### F07 · Photo cache correctness needs evidence across both cache layers

**High · B · D75–79, DR-007 · R3/R9 · [Q6](#q6)**

**S/T.** [UserPhotoService](../../src/app/service/user-photo.service.ts#L8) 8–14,41–106,138–211,252–320 uses a 400-entry bound, four concurrent requests, a one-hour normal lifetime, 30-second transient negative interval and five-second revocation delay. 204, 404 and 403 can resolve to null with the normal lifetime. The key lacks viewer identity. Memory misses already send `Cache-Control: no-cache`. `backendApi/photoController.cs:12–16,107–162` shows authorization, private caching and conditional 304, with 3600 seconds configured in `backendApi/appsettings.json:13`. `PhotoControllers.cs:12–18` has a different route template. Neither proves deployed behavior.

**Impact and action.** A valid cached image or denial can survive the wrong viewer or a rights change. Preserve LRU, priority, retained references and existing HTTP revalidation. Specify the approved same-session revocation window. Ensure authorization precedes reuse including 304. [Private caching](https://www.rfc-editor.org/rfc/rfc9111.html#section-5.2.2.7) alone cannot implement viewer isolation. `src/web.config:41` does not list blob explicitly. Test the actual [image policy](https://developer.mozilla.org/en-US/docs/Web/HTTP/Reference/Headers/Content-Security-Policy/img-src) and decode before selecting the approved fallback. Reuse D78's session reset, keeping terminal destruction separate.

<a id="f08"></a>

### F08 · Role display, filtering and actions need distinct, complete rules

**High · B · D9,64–70,89, DR-009 · R1/R6 · [Q7](#q7)**

**S.** [Group table](../../src/app/components/common/group-table/group-table.component.html#L53) 53–64 offers Member, Owner, Admin, Moderator, Permitted Sender, blank and clear. D69 and V117 enumerate a narrower subset. Lines 98–135 track Mail, render `MyRole`, test `MyRoles` for an action, display `MembershipAdmin` but branch on `MemberShipAdmin` and derive the ACL suffix from `IsRestricted`. [FilterGroupsPipe](../../src/app/pipes/filter-groups.pipe.ts#L39) 39–63 uses `IsACLEnabled` and `MyRoles`. `group-table.ts:166–182` uses the ACL field but defaults absent owner DNs to zero. `user-view.ts:111–139` uses optional LoginID equality and name-based aggregation. `data/user-full.ts:26–29` supplies only three relationship arrays.

**Impact and action.** Correctly merging the viewed person's roles into a single field could incorrectly influence the viewer's action. A filtered ACL row can differ from its displayed classification. Preserve the complete option list pending product reconciliation against the running Windows build. Separate viewed subject, viewer membership, and server-authorized operations. Require nonempty verified identity for self-only controls. Apply D68's canonical key, unknown handling and D70's owner-count rules consistently. Record how unknown roles participate in blank filtering, and distinguish an unprovided relationship from a proven absence. If an option lacks authoritative data, obtain a compatibility decision before changing it.

<a id="f09"></a>

### F09 · Ordinary workbooks also need explicit delivery and protection decisions

**High · B · D9,45–49,59,128 · R7/R9 · [Q8](#q8)**

**S/Dox.** `user-table.ts:23–26,227–252` includes personal telephone fields. `group-table.ts:166–182` exports the whole input even after filtering. These calls omit the optional label argument. [DownloadExcelService](../../src/app/service/download-excel.service.ts#L17) 17–25,51–66 neutralizes text formulas and wraps bytes as XLSX. `data/excel-label.ts:22–33` explicitly describes metadata. Role GET in `user-table.ts:267–270` checks only size before rewrapping. [Intune iOS transfer and save policies](https://learn.microsoft.com/en-us/intune/app-management/protection/ref-settings-ios) distinguish allowed destinations.

**Impact and action.** D45 has stronger controls for role reports than D59 specifies for the other two. A generic local report can contain more people or fields than the visible selection suggests. Sign a separate protection and destination rule for each family, including explicit permission for any unlabelled output. Tell users ordinary group export covers all inputs. Check original status, MIME and approved envelope before rewrapping. Verify protected content in the authorized client or service validation harness, without trying to decrypt it in the SPA. Use a ready-to-save action if activation expires. If equivalent local protection cannot be demonstrated, hold the affected path for an authorized service solution.

<a id="f10"></a>

### F10 · Contact actions need a recipient and handler contract

**High · B · D89,93,124, DR-011 · R8 · [Q9](#q9)**

**S/Dox.** `user-table.html:187–217` and `profile-view.html:159–207,240–272,375–390` use mailto, `ciscotel://` and a Teams URL built from Mail. [Teams chat links](https://learn.microsoft.com/en-us/microsoftteams/platform/concepts/build-and-test/deep-link-teams) document a `users` value based on Entra UserPrincipalName. `data/user.ts:7–20` has optional Mail and GlobalMail. No guarantee that either equals the intended Teams account was found. `group-view.html:30–80` includes service requests and informational actions, `profile-view.html:306–307,354–355` links to a locator, and `navigation-bar.html:86–104` links outside the directory.

**Impact and action.** Correct URL encoding alone cannot establish who receives a chat, whether a call opens or whether a restricted contact method is allowed. Obtain the directory-to-handler mapping and mandated versus optional actions before promising parity. Preserve existing approved handlers. Encode the agreed query value once. Do not substitute a personal dialer, messaging client or unapproved web destination. The contract blocks dependent integration. Installed-client verification remains a C-stage test.

<a id="f11"></a>

### F11 · Route reuse and teardown can affect data correctness as well as latency

**High · C · D28–32,91–95, CM-005 · R3/R4/R9 · [Q4](#q4)/[Q10](#q10)**

**S.** [GroupViewComponent](../../src/app/components/group-view/group-view.component.ts#L19) 19–44,67–90 subscribes to router events and HTTP with a destruction subject but has no destroy hook or emission. The subscription it explicitly cancels is not assigned the HTTP subscription. `home-view.ts:39–71,91–142` independently subscribes per full search and maps errors to empty results. `user-view.ts:48–102` has component teardown but concurrent detail reads can finish in reverse order. Service history writes precede component assignment. These handlers use `e.routerEvent instanceof NavigationEnd`, a nested event exposed by Angular Scroll (`@angular/router/types/_router_module-chunk.d.ts:144,564–576`).

**Impact and action.** Re-entering groups could accumulate listeners, stale requests and history writes. Slow results could overwrite current rows or masquerade as no matches. Verify request counts under real routing. Prefer one typed route/query stream per active view with lifecycle teardown, latest-read cancellation and context checks before service writes, errors or save. Preserve intentional same-URL reload. Explicitly settle empty and one-character searches, timeouts, retry and no-result states. Do not infer the number of duplicates from source alone.

<a id="f12"></a>

### F12 · Wide-table acceptance needs keyboard, focus and feedback coverage beyond scrolling

**Medium · C · D85–95, CM-003/005 · R4/R5 · [Q10](#q10)**

**S/Dox.** `user-table.html:19–43,103–136,187–217` uses clickable icons hidden from assistive technology, table cells and Bootstrap dropdowns. `group-table.html:17–56` has similar menu triggers and static filter IDs. `profile-view.html:88–122,203–217,245–260` uses clickable containers, manual mouse enter/leave and copy spans. `profile-view.ts:75–76` styles both clipboard outcomes as success. `user-view.html:52–79,101–107` points one tab at `MyGroups` instead of the `groups` panel and has a custom dialog with Escape handling (`user-view.ts:189–195`) but no observed focus trap/return. `notification.component.scss:3–35` under `components/common/notification` fixes a 300px body 100px from the right with clipped height. Its template lines 1–20 use div dismissal controls.

**Impact and action.** A correct root width can coexist with clipped denial notices or inaccessible contact and report actions. Use named links/buttons, labeled filters, instance IDs, keyboard and touch disclosure with hover retained, visible focus and an announced result. Follow the [modal focus pattern](https://www.w3.org/WAI/ARIA/apg/patterns/dialog-modal/) or reuse the existing modal library. Test focus when a trigger disappears as well as normal return. Adapt actual notification and popover geometry. Retain browser zoom.

<a id="f13"></a>

### F13 · Input handling and filter costs require executable parity tests

**Medium · C · D85–95, R2-04 · R4/R5/R9 · [Q10](#q10)/[Q11](#q11)**

**S.** `navigation-bar.ts:120–191` uses a modulo-ten index and selected user. `navigation-bar.html:22–29,39–84` also enables ngx-bootstrap typeahead. Its installed `typeahead/fesm2022/ngx-bootstrap-typeahead.mjs:1499–1536,1636–1653,1840–1852` handles keyboard events itself. The two table templates bind text changes to keydown and invoke impure pipes for counting and paging (`pipes/filter-users.pipe.ts:21–51`, `pipes/filter-groups.pipe.ts:18–77`). `user-table.ts:137–146` and `group-table.ts:121–126` reset filters on router events.

**Impact and action.** Group-only selection, IME, paste and small result sets need a single active-item owner. Multiple scans can amplify cost on unbounded full search. Implement D95's one ordered result per effective change with explicit refresh on changed contents. Keep separate page slices and export snapshots. Reuse existing matching rules. Measure before introducing a worker or changing pagination.

<a id="f14"></a>

### F14 · The release baseline and support envelope need a reproducible record

**Medium · C · D9–13,109–115,129, DR-013 · R1/R9 · [Q0](#q0)/[Q11](#q11)/[Q12](#q12)**

**S/T/P.** `angular.json:36–81,109–133,163–178` loads global production assets and scripts but the test target has only application styles and no global scripts. The QA-only build disables optimization. `src/main.ts:7–15` uses a separate environment flag for log suppression. `src/web.config:29–49` declares browser headers and an index cache policy. None identifies delivered assets, effective response headers, approved devices or rollback artifacts.

**Impact and action.** A green isolated spec cannot establish menu behavior, production header compatibility or Windows parity. Freeze the matrix in section 5 and release artifacts independently. Compare actual optimized output, console behavior, external styles, API routing, stale tabs and rollback with the same build and configuration evidence. Reuse retained archives and the existing release process.

## 9. Recommended design improvements

1. **Reconcile the approval record.** D5,100,109 preserve user approval. V9,15,27–34,137 still require early identity evidence and an export decision. Attach a date, owner, candidate identifier and result to each gate. Keep security and business decisions distinct from implementation checks.
2. **Record the Windows reference before changing common behavior.** For every visible route and entry, capture columns, filter values, action visibility, tab/gesture behavior, export rows and approved differences. Resolve the role options, ID types, unknown counts, ACL and external destinations against this reference. Do not perpetuate local template errors as acceptance criteria.
3. **Define one session lifecycle.** While identity is unknown, display only public content. For an active identity, bind operations to the issuer, stable subject and login generation. During renewal allow only bounded waits for that generation. On logout, invalidation or switch, retire references and pending work before a new login. On restore, withhold protected UI and dispatch until validity is established. An offline signal alone does not prove logout. Audit retained data when access changes within the same login.
4. **Keep table behavior explicit.** Match once on committed data/filter changes. Use displayed role subject for filtering and viewer authority for actions. Use the complete matched set for people and filtered roles, and the complete input for ordinary groups. Bind delayed work to the clicked entity, role, generation and output name. For unfiltered role GET, define whether the authoritative snapshot is at click or service evaluation. If exact click equality is required through a membership change, require an existing version check or reject and refresh.
5. **Assign ownership of each boundary.** Frontend owns responsive behavior, a single auth consumer, dispatch, safe rendering and pending-file lifetime. Directory and API owners own IDs, count/role meaning, policy enforcement and response contracts. Identity/gateway and network owners own registration, transport, session and denial behavior. Endpoint and data owners own permitted storage and delivery. QA and release own evidence and recovery.

<a id="risks"></a>

## 10. Risk register

The finding IDs are also the risk IDs. A/B/C classify when a decision is needed. An unresolved mandatory C test still stops release. “Pending” indicates missing evidence, not an observed field failure.

| ID | Risk and class | Accountable owner | State and release condition |
| --- | --- | --- | --- |
| [F01](#f01) | B • Unbuildable reference | UI, release | Failed locally. Q0 required before building shared changes on this tree. |
| [F02](#f02) | A • Wrong environment or no usable authorization | Identity, gateway, network, release | Pending Q1, including both physical access paths. |
| [F03](#f03) | A • Incorrect or unauthorized role report | API, directory, data | Pending Q2 signed decision. Q2 service and Q8 delivery success before release. |
| [F04](#f04) | B • Competing login, persistent credentials or stale tab | Identity, security, UI | Pending Q3 before session implementation. |
| [F05](#f05) | B • Old dispatch or failed recovery | UI, API | Source gap. Q4 before integrating protected callers. |
| [F06](#f06) | B • Excessive history, failed reads or trusted markup | Data, security, UI | Pending policy and Q5 before persistence or live notes. |
| [F07](#f07) | B • Old images, denied decode or retained memory | UI, API, endpoint | Q6 before choosing image representation and reset behavior. |
| [F08](#f08) | B • Wrong subject, action, export value or merged group | Directory, product, data | Q7 before changing projection or workbook schema. |
| [F09](#f09) | B • Unapproved workbook or unreachable delivery | Data, endpoint, API | Policy and minimal delivery proof Q8 before selecting the path. Repeat with full files. |
| [F10](#f10) | B • Wrong person or unavailable mandated handler | Product, directory, endpoint | Require mapping before integration. Q9 on final clients before release. |
| [F11](#f11) | C • Late or duplicate results | UI, QA | Pending Q4 and Q10 on routed components. |
| [F12](#f12) | C • Unreachable interactions and notices | UI, accessibility QA | Pending Q10 with input devices. |
| [F13](#f13) | C • Selection errors or repeated scans | UI, QA | Pending Q10/Q11 with representative rows. |
| [F14](#f14) | C • Unsupported combination, performance drift or failed restoration | Release, QA | Pending Q0 matrix, Q11 tolerances and Q12 recovery. |
| D01 | D • Extra horizontal travel with all columns | Product | D9,124 and `user-table.html:35–122`. Accept only after Q10 confirms independent scrolling and access. Reopen on any unreachable action. |
| D02 | D • Initial loss of unowned recent items | Data, product | D30,125 and `service/local-storage.service.ts:17–85`. Retire only the two legacy lists after Q5 verifies scope. Never guess their owner. |
| D03 | D • Unconfirmed additional workflows | Product | Section 4 evidence for external edit, advanced search and absent upload/preview. Defer new functionality only after Q0 confirms the existing business boundary. |

<a id="validation"></a>

## 11. Required POCs and validation activities

Each activity inherits the owner and dependency in section 10. Numerical criteria below are acceptance targets. Observed results appear in section 12. Keep V18–137 as the detailed procedure. “Both” means Windows 11 Edge and physical managed iPhone Edge on the registered enterprise QA network. Use synthetic records and dedicated permitted/restricted accounts. Capture release/configuration IDs, actual device and app versions, policy revision, fixture version, timestamps, input modality, expected/actual results and owner disposition. Retain sanitized statuses and opaque test identifiers. Exclude secrets, tokens, raw cookies, real directory data and unredacted traces.

<a id="q0"></a>

### Q0 · Baseline and device inventory — F01, F14, D03

- **Environment and evidence.** Release-owned source or immutable UI/API artifacts, exact dependencies, deployment manifest, approved device list and working Windows reference. Inventory application routes, external handoffs, report columns and existing acceptance cases. Retain build logs and hashes.
- **Pass.** Both optimized builds exit 0, the full configured suite completes with no failures, and every required Windows workflow has a reproducible fixture and expected result. Product signs supported combinations and any exclusions. Identify all intended changes explicitly.
- **Failure and fallback.** Any compilation error, missing reference or unknown supported workflow prevents a parity claim. Obtain the mapped release baseline or authorize separate repairs. Do not overwrite the current staged or unstaged work. Other evidence gathering can continue.

<a id="q1"></a>

### Q1 · Network, identity and topology — F02, P1

- **Environment and evidence.** Both with clean work profiles, actual DNS, VPN or per-app tunnel if required, proxy, certificates, ports, registration, effective headers, valid and restricted users. Record sanitized redirect sequence, preflight/response statuses and API-side decisions. Try SPA first unless enterprise policy mandates gateway initiation.
- **Pass.** Exact version GET returns 200 with the independently expected version/environment. Missing, unknown and valid-but-wrong inputs produce zero wrong-issuer and protected calls. One initiator, no loop, one completed callback, exact restored path/query/fragment or correct default, one authorized read of the expected record. API owner demonstrates 401, 403 and unknown API 404 with expected types. Reload a path containing the encoded slash. UI deep links return the shell, API errors never do. Verify cross-origin OPTIONS where required, including Authorization, Cache-Control, Pragma and JSON Content-Type, and actual error responses.
- **Failure and fallback.** Loopback, certificate/network block, wrong account, dropped encoding, HTML substituted for API data or double initiation fails. Correct registration or routing, or prove the approved alternate gateway/proxy contract end to end. Block architecture sign-off pending the same evidence.

<a id="q2"></a>

### Q2 · Role contract and authoritative service — F03, P3

- **Environment and evidence.** API-owned versioned controller/policy or equivalent deployed contract, synthetic COD and Global groups and the five roles owner, moderator, permittedsender, member and admin. Record applicable/unsupported pairs, snapshot time, canonical IDs, authorized totals, response types, label/rights and denial semantics. Agree any POST request-size limit separately from the group limit.
- **Pass.** A signed contract unblocks dependent planning. At integration, for each applicable pair test full GET and the authorized filtered service path. Allow 199/200 with rights, deny 201 even for one row, and fail safely when authority or identity cannot be established. Distinguish absent details from an empty group. Verify total 200 with no Members table, zero Members export controls and other eligible tables intact. In the UI only Members and Permitted Senders need filtered paths. Check duplicate, missing, changed and out-of-role IDs, exact order and cross-page selection. No unauthorized, partial or fallback files. One user-facing error per failed action.
- **Failure and fallback.** Unknown authority, missing key coverage or partial success blocks the affected path. Reuse a compliant existing service or obtain an authorized contract change. A local path requires D49's equivalent evidence. Do not infer server capabilities from mock success.

<a id="q3"></a>

### Q3 · SSO, expiry, simultaneous tabs and restoration — F04, P1

- **Environment and evidence.** Both, separate clean and returning sessions, two tabs with different deep links, two accounts, approved broker and MFA challenges, noncompliant/denied policy fixture, real or controlled expiry. Record sanitized IdP decisions, cookie attributes, storage category and event sequence. Include wrong/cancelled callback, storage unavailable, concurrent renewal, phone lock, background expiry, process termination and restored navigation.
- **Pass.** Each transaction restores only its intended route or fails closed to a recoverable state. Zero protected data while unverified, zero loops or stale effects after A→B and A→logout→A. Same-session renewal preserves context. One explicit sign-out results in one termination flow. Back, reload, restored and other tabs expose no former identity or protected file. The public expired-session page neither restarts sign-out nor silently reopens the session. Verify the signed residual API access rule independently.
- **Failure and fallback.** On conflict or unverified restoration, withhold private state, abandon the old transaction and use approved interactive re-entry. Revisit storage or gateway ownership with identity. Do not bypass MFA or enable broad third-party cookies.

<a id="q4"></a>

### Q4 · Dispatch, cancellation and failures — F05, F11, P1

- **Environment and evidence.** Angular test injector with the actual interceptor order, fake time, controlled final handler and delayed backend. Repeat on both with authorized slow/error fixtures, interrupted network and foreground return. Log per-operation counts and placeholder session IDs.
- **Pass.** Same-generation renewal sends once. Unknown, timed-out, cancelled-before-send, replaced or logged-out sessions send zero old requests. Zero directory credentials outside the approved HTTPS origin, port and API path or on public version GET. Verify the last handler in addition to the interceptor spy. For already dispatched work expect zero late UI, history, file or error side effects after context loss. Exercise 401, 403, 404, status 0, timeout, HTML, 5xx and retry. One understandable outcome, loading state settles, no export replay and no stale success.
- **Failure and fallback.** Duplicate work, old credentials or stuck progress stops integration. Preserve cancellation end to end, invalidate old work and require a fresh authorized action. If the network is unavailable, present retry without showing cached private results from an unverified session.

<a id="q5"></a>

### Q5 · History and safe notes — F06, D02, P1

- **Environment and evidence.** Both with two tabs, late profile reads, a legacy history copy, unrelated sentinel key, malformed, quota-full and denied optional storage, two accounts, sanitized rich-text and plain-text samples. Inspect retained field names and rendered semantics.
- **Pass.** Each list after eleven unique visits and a repeat has ten unique entries in recency order under the agreed policy. No foreign, unsigned or expired fields. No old account display, write or profile assignment. Legacy deletion touches exactly the two unowned lists and leaves the sentinel. Optional history failure leaves authorized detail usable. No trusted bypass or active content from notes. Permitted formatting and links match approved examples.
- **Failure and fallback.** Suspend persistence, use approved session-only history or omit optional history pending a product decision. Render text if approved. Revalidate after restoring storage. Never clear all origin data as a migration shortcut.

<a id="q6"></a>

### Q6 · Protected image representation and lifetime — F07, P2

- **Environment and evidence.** Both including oldest phone, actual layered CSP, controlled 48/256 JPEGs, A allowed and B alternatively denied/allowed on the same target, server authorization and conditional request traces. Capture decode dimensions, outstanding tasks, retained URLs and device memory or the preapproved V58 proxy.
- **Pass.** Positive natural dimensions and correct image for each size. On a new viewer's cold app-cache lookup, one authorized retrieval per concurrent target/size, even with warm HTTP cache. Denied B gets no old body or image. Test 204, 403, 404, transient error, unexpected MIME, late decode, open preview, renewal and switch. After V56's 20 cycles and the agreed cleanup interval, zero old references, conversions, late publications or system terminations. Stay within signed peak and settled budgets.
- **Failure and fallback.** Fix session isolation and revalidation first. Retain object URLs if allowed. If decode or policy fails, test approved in-memory JPEG data URLs or authorized same-origin delivery under identical budgets. Keep scripts restricted. Never put credentials in an image URL.

<a id="q7"></a>

### Q7 · Directory meaning and workbook compatibility — F08, P2/P3

- **Environment and evidence.** Signed data dictionary, known Windows result, both with search, own profile, another person's profile and history. Use same names/different addresses, aliases, absent keys, differing viewer roles, missing LoginIDs and independently varied restricted/ACL flags. Include an existing downstream spreadsheet consumer.
- **Pass.** Expected distinct rows, role unions and labels, filter membership for all five named choices plus blank/clear, correct action owner and only routable links. Confirm behavior when Global relationships are omitted (`group-view.html:243–249`). For empty DN array with two fallback owners, fallback-only two, fallback-only empty and both missing, expect 0, 2, 0 and signed unknown representation in UI/file. Also check nonempty DN precedence and actual numeric types. No unintended consumer changes.
- **Failure and fallback.** Keep unverified records distinct and unavailable actions inert. Require a directory mapping or versioned compatibility decision for changed cells. Do not infer membership from UI labels.

<a id="q8"></a>

### Q8 · Workbook protection and real delivery — F03, F09, P3/P4

- **Environment and evidence.** Both with data-owner policy for each family, approved spreadsheet app, restricted destination, cold and delayed responses, sample protected files and a policy-approved verification tool. Capture allowed/blocked outcomes, actual open result, protection evidence and a cell-level comparison using synthetic values.
- **Pass.** Ordinary people export all matches across pages up to 200, none above it. Ordinary groups include the entire input regardless of filter. Role files follow Q2. Verify name, date, columns, row IDs/order, multiline and multivalue fields, formula-like text and leading plus signs. Verify protection, authorized opening and denied sharing. Under duplicate taps, produce one intended file. A later filter edit retains the clicked snapshot. Account, route, role or group change before delivery invalidates it. Empty, HTML, JSON, wrong MIME, malformed or insufficiently protected responses deliver zero files.
- **Failure and fallback.** If a delayed save loses activation, test a short-lived, explicit Save button that rechecks context and discards expired data. If managed policy still prevents delivery, escalate to data/endpoint owners for an approved destination or service flow. No automatic unprotected fallback. Once a file is handed off, document the recipient application's responsibility for enforcement.

<a id="q9"></a>

### Q9 · Client handoff and clipboard — F10, P2

- **Environment and evidence.** Both with installed and unavailable/blocked handlers, permitted and denied destinations, aliases where Mail differs from UPN, ampersand and plus addresses and multiple phone values. Include external group requests, locator, edit-photo and help links confirmed by Q0. Inspect draft targets and destination origin without placing calls, sending messages or submitting requests.
- **Pass.** Each required action reaches exactly the expected account, number or sanctioned service once. Both Teams entries target one intended other person. Permitted paste yields the exact value. Denied transfer remains blocked, with accurate feedback for observable failures. No Texting guidance works by touch and keyboard. Return preserves valid context or triggers Q3.
- **Failure and fallback.** Stop wrong-recipient paths. Verify handler registration and use a sanctioned alternative only after approval. Readable contact information can satisfy an explicitly optional action. A blocked mandatory workflow remains failed.

<a id="q10"></a>

### Q10 · Windows parity and accessible mobile interaction — F11–F13, D01, P2

- **Environment and evidence.** Known-good and candidate Windows Edge with mouse, hover, Tab, Enter, Escape and zoom. Controlled 320/375/390 CSS px layouts, then both phone extremes in portrait and landscape with touch, actual keyboard, external keyboard and VoiceOver. Use V94's 16+ rows, simultaneous role tables, long content and empty, one-row and multi-page results. Capture focus order, announcements, selected IDs, counts, page, root/table widths and screenshots.
- **Pass.** Root `scrollWidth ≤ clientWidth + 1px`, no displaced non-table content, aligned headings, last action usable, normal page scroll and exit in both tab directions. Named fields and scrollers, visible focus, usable targets per section 5, no obscured notice or unreachable close. Test one/last-row phone menu, popover dismissal, organization expansion, tabs, return focus and long group settings. Start on page two for each text/select filter, clear and combine them. One changed filter resets only its own page. Preserve values on rotate, keyboard close, popup and same-context refresh. Clamp shrinking pages. Expected IDs, values and counts must match.
- **Search pass.** Type and paste `abs'test tester user`, `test/sale@abc.com.cn` and `tester&market@abc.com.cn`. No suggestions below three characters. Check 500 ms debounce with controlled time, both limits and View all flags, IME confirmation, Escape, mixed and group-only lists, no active item and one navigation per choice. Test rapid A then B, back/forward, direct refresh, empty and one-character queries and retry. No stale rows, wrong details or false “no matches” on error.
- **Failure and fallback.** Any lost action, record mismatch, focus trap outside a modal or desktop regression fails. Correct the specific wrapper or control. Use approach B only for observed constraints. Rerun on both platforms.

<a id="q11"></a>

### Q11 · Performance and reliability — F11, F13, F14, P4

- **Environment and evidence.** Have product, data and QA agree in advance on sizes, field widths, repetitions, comparison statistic, numeric tolerances and measurement tool. Use matched builds, devices, network and fixtures. Include cold and warm starts, throttled/interrupted service, repeated group navigation, maximal search and ordinary group workbook on the oldest device. Retain samples and request timelines.
- **Pass.** Compare TTFB, first content and first usable results, filter-to-paint, input responsiveness, request counts, photo memory, file preparation and time to open against the signed reference and budgets. Per V107, at most one full filter evaluation per committed change per instance, zero extra for paging, scrolling, unrelated router events or overlays. Zero extra search requests from table filtering. Repeated route visits do not multiply current requests. No terminated tabs, duplicate saves or missing rows.
- **Failure and fallback.** Absent tolerances or instruments mean pending. Exceeded thresholds mean failed. Profile the bottleneck, fix repeated work first, then evaluate server generation or background processing only if needed. Product approval is required before imposing a new limit.

<a id="q12"></a>

### Q12 · Candidate delivery and rollback — F14, P1/P4

- **Environment and evidence.** Isolated QA matching real IIS/gateway behavior, three retrievable UI/API/configuration sets for current production, candidate and known-good rollback, digests and release logs. Verify the deployment base path, public shell, external resources, CSP, Permissions-Policy, COOP/CORP, caching, redirect headers and effective environment.
- **Pass.** All three sets match their recorded hashes. Candidate and restored reference pass the applicable entry, denial, search, photo and report smoke tests. Deep links and API response types survive refresh, previously open tabs recover, and rollback works with migrated history and the corresponding API contract. Record elapsed recovery against the agreed operational target.
- **Failure and fallback.** Missing artifacts, stale mixed assets or a failed restore stop release. Retrieve the last verified complete set, reconcile configuration and rehearse again. A fresh local rebuild cannot establish the identity of a previously deployed package.

<a id="results"></a>

## 12. Recommended testing strategy and executed checks

### Local evidence from this review

The host reported Windows client 25H2 build 26200, corresponding to [Windows 11](https://learn.microsoft.com/en-us/windows/release-health/windows11-release-information). The selected Edge executable reported 158.0.4370.33. Karma identified Edge 158.0.0.0 and labeled the OS Windows 10. The host build and executable version are recorded separately from the runner string. This machine has not been established as an enterprise reference device.

| T • Check | Observed result | What it establishes |
| --- | --- | --- |
| `npm run build` and `npm run build -- --configuration=qa,production` with separate fresh temporary output paths and `--progress=false` | Both exited 1 twice. Initial run had three NG5002 and four TS2339 diagnostics. The repeated run retained all three template parsing failures, with avatar and changed table contract errors in F01. An initial sandbox directory denial was retried with normal file access. | Current working files fail both candidate configurations. No valid bundle sizes or UI measurements were obtained. |
| `npm test -- --watch=false --browsers=ChromeHeadless --progress=false` with CHROME_BIN set to Edge | Exit 1 on both runs before specs ran. Initial TS2339 at `user-avatar.component.ts:73` concerned `trace`. On repeat, `user-table-export.spec.ts:22–139` and `user-table.component.ts:228–277` reported missing members and typing errors. Initially narrowing only via `--include` still failed because `tsconfig.spec.json:8–11` includes the full spec tree. | Full Angular suite blocked. Compilation stopped before assertion execution. |
| Isolated Karma run in the same Edge executable | **75 passed**. Temporary external tsconfig extended the repository spec config, set type roots to the installed @types and included only `src/app/{service,data,pipes}/*.spec.ts` plus source declarations. Used matching three CLI include globs. Initial sandbox GPU launch failed. Normal OS access succeeded. | Seven existing spec files covering services, ID checks and date pipe. No component templates, real sign-in, actual server authorization or file delivery were tested by this run. |
| `node --test mock-server/group-members-export.test.js` | **1 passed**. In-process Express on loopback. | The fixture's GET metadata and five role reports, 199/200/201 cases, workbook text properties and expected POST 404. It provides no enterprise authorization evidence. |
| Angular 21.2.25 DefaultUrlSerializer in Node | **18 round trips passed**. Three proposal strings × search/user/group path segments × with/without the leading slash. Checked decoded segments, two query flags and a fragment. | Local URL serialization only. No domain validation, router activation, proxy decoding or identity callback was exercised. |

**Reproducibility.** Files changed during the assessment. I made no edits to application source. The repeated production build, optimized QA build and full Karma command each started and ended with the same 139-input SHA-256, `2b3551ce0cf20449fe405e2bbfccfa1ae07af5e463b74ff1efe2d6c3397f968b`, at 20:35 China time. This fixes the scope of those results even if the working tree changes again. The isolated 75-test result preceded those repeats and excluded the changing component files. The hash covers angular.json, package.json, package-lock.json, tsconfig.json, tsconfig.app.json, tsconfig.spec.json and files under src except src/.claude with lowercase extensions ts, js, html, css, scss, json, ico, svg, config, png, jpg or jpeg. Sort forward-slash relative names in JS default order. Hash the UTF-8 concatenation of each name, one space, lowercase SHA-256 of raw file bytes and LF. This narrower input inventory is separate from D13 and excludes generated output. No previously reported build or digest is relied upon.

### Coverage and next tests

**S.** Sixteen `.spec.ts` files were present under `src/app`. Useful starting points include `service/search.service.spec.ts:19–47`, `data/id-validation.spec.ts:4–52`, `service/user-photo.service.spec.ts:585–717`, `user-view.component.spec.ts:37`, `user-table-filter.spec.ts:30–60`, `user-table-export.spec.ts:27–131` and `table-action-menu.spec.ts:16–80` in the relevant component directories. The last builds a host with two group and two user tables, but hides group headers. Its menu assertions select Bootstrap data attributes. Preserve outcome checks if one widget moves to ng-bootstrap. The filtered export tests explicitly permit missing identifiers and local metadata. Change their contract only after Q2. No project-owned automated browser journey or CI device run was identified in the inspected tree.

| Layer | Next evidence required |
| --- | --- |
| Angular unit and component | After Q0 run all existing specs. Add exact environment, single auth result, cancellation/expiry, generation, storage and late-effect cases. Exercise the two group filter sets, typed active suggestion, IME, wrong response types, correct ACL, viewer versus subject and menu focus. |
| Integration | Use real DI ordering, controlled HttpClient backend, router reuse and prescribed account transitions. Verify the mock contract and actual API independently. Exercise callback and protected reads at the real proxy with enterprise policy. |
| End-to-end | Use the existing approved browser runner or a recorded manual run on the optimized deployed app. Compare known-good and candidate Windows first. Then exercise both managed iPhone extremes. Vary slow responses, interruptions, background, cancelled login, authorization denial and rollback. |
| Simulation | Use narrow desktop layouts for root width, long data, hit areas, table reach and basic keyboard smoke. They cannot validate iOS rendering, physical touch, keyboard obstruction, VoiceOver, broker/SSO, real cache restoration, mobile pressure, managed open-in or external app return. |

**Performance evidence.** No runtime slowdown, memory leak rate, download latency or enterprise network reliability was measured. Eager module imports, global scripts, full-result filtering, repeated root event subscriptions, retained photo objects and synchronous worksheet construction are mechanisms to measure. `angular.json:70–80` defines initial warning/error limits of 1.5/2 MB and component-style limits of 5/10 kB. They are build budgets only. The 15-row slice limits rendered table rows without bounding API payload or workbook memory. Distinguish service response, client rendering, device handoff and application opening in Q11.

## 13. Design simplification opportunities

- Keep the two domain tables and their existing callers. Do not create a generic grid, parallel phone templates or duplicate hidden tables. Add a local scroll container and one accessible action controller per trigger. `@ng-bootstrap/ng-bootstrap/fesm2022/ng-bootstrap-ng-bootstrap-dropdown.mjs:214,368–371` already supports a body container.
- Keep one identity bootstrap and one directory credential decision. Remove consumer-level repeat auth checks only after Q3 proves the replacement. Preserve library-managed protocol state and separate public endpoints. Do not introduce a new backend gateway solely to obtain a different layout.
- Reuse the current photo queue, reference accounting, LRU and conditional requests. Avoid unconditional Base64 conversion, global cache clearing on rotation or broad CSP relaxation.
- Keep local spreadsheet generation for signed use cases. Reuse a suitable deployed service before adding POST. Avoid dual-path retries, client reimplementation of file rights, speculative worker infrastructure or a silent cap on ordinary group export.
- Limit refactoring to independently evidenced failures. Do not migrate NgModule, replace all forms, remove global libraries based on a source search alone, introduce state libraries or upgrade packages for this review.

<a id="decision"></a>

## 14. Final readiness assessment

| Decision | Verdict | What would change it |
| --- | --- | --- |
| Technical Feasibility | **Conditionally Feasible** | Q1 must demonstrate managed identity and authorized access. Q2, Q6, Q8 and Q9 must show a permitted way to deliver required data, images, files and actions on supported devices. UI adaptation alone cannot prove this. |
| Design Readiness | **Requires Revision** | Resolve F02 and F03 with the signed identity path and one report contract. Add the explicit support, parity, persistence, interruption and external handoff decisions to an approved amendment. Keep B and C work scoped to its own milestones. |
| Jira Backlog Readiness | **Ready with Prerequisite Spikes** | Q0–Q3 and the data, device and policy checks have owners and pass/fail criteria. Sequence dependent stories after their decisions. No tickets were created. |
| Implementation Readiness | **Blocked** | Obtain Q0's reproducible baseline first. Then allow independent UI changes against frozen Windows fixtures while each protected or data-dependent stream waits for its own A/B evidence. |

**Release criterion.** Claim support only for named combinations with a mapped build, signed business scope and policy, passed P1–P4 evidence on Windows and physical managed iPhones, no unresolved required regression or data-boundary failure, and a successful recovery rehearsal. Unsupported or untested combinations remain outside that claim. This review supplies local compiler, unit, mock and serialization evidence. Enterprise acceptance remains open.
