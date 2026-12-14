# Validation plan for the Windows 11 and managed iPhone Edge candidate

**Proposed revision 1 · 13 December 2026 · Human approval pending**

This plan supplements the [10 December plan](validation-plan.md) for [candidate C01–C11](design-gpt63-candidate.md). Q0–Q12 retain the [independent review](gpt63-independent-design-review.md#L328) numbering. The [reconciliation](gpt63-review-reconciliation.md) controls evidence attribution. **No deployed acceptance scenario is closed by this document.**

## Evidence

All observations in this register are local unless stated otherwise. Repository paths below start at the project root. The 13 December working tree was HEAD `6f53b1e78f92c11f785cce22c30759ccab5742aa` plus local changes. The [139-input fingerprint](gpt63-independent-design-review.md#L447) before and after each Angular command was `c675c865c4caa6fe3cf5ab146089514e7040c14dab955767651664039a63aa0b`. The [152-input method](review-resolution-round-1.md#L114) returned `2609464b18cf8807978cbf0cad57a6e979fd0fcde15c6fc9c0ebf453a287ebcb`. Compare only identical methods. No link to deployed binaries was supplied.

| Exercise repeated during candidate preparation | Result | Boundary |
| --- | --- | --- |
| `npm run build` and `npm run build -- --configuration=qa,production` with progress disabled and distinct fresh temporary outputs | Both failed, exit 1. NG5002 in group table HTML 26/139 and navigation HTML 146. Missing avatar `onImageLoad` at HTML 7. NG8002 at five `groupExport` bindings in group view HTML 192/200/209/217/226. | Q0 failed for these inputs. Other errors can surface after parser repair. |
| `npm test -- --watch=false --browsers=ChromeHeadless --progress=false` with `CHROME_BIN` set to Edge | Exit 1 before spec execution. User table export/filter spec constructors have four arguments versus five. Export spec expects `groupExport` and `canExport`. | No current full-suite pass. Retain existing tests and reconcile the contract first. |
| `node --test mock-server/group-members-export.test.js` | 1/1 passed. GET metadata, five roles and 199/200/201 boundary cases. The mock expects POST 404. | Local fixture only. Q2 and Q8 pending. |
| In-memory TypeScript and Angular probes | All three proposal values accepted by the actual `isValidEmailOrId`. Three `HttpParams` keyword round trips and 18 serializer cases passed (three values × search/user/group × leading slash present/removed, both flags and fragment). Angular template AST identified line 177 in user table HTML as literal Text. | Supports route fixtures and a rendered MSID assertion. No proxy, IdP, component rendering or API was exercised. |

[Earlier results](gpt63-review-reconciliation.md#L53) include 135/135 older desktop specs, 75 later isolated tests, synthetic desktop JPEG controls, reversed-response and 16→1 paging failures, same-name merge and Owners count discrepancies. Reuse their scenarios. They cannot certify this snapshot. The five original field studies DR-006/003/007/011/013 are still pending.

## Execution and release rules

| When | Evidence and dependency | Exit |
| --- | --- | --- |
| Reference selection | H0 for candidate adoption. Q0 with H1. Approved existing QA or isolated prototypes may supply early evidence while the checkout is blocked. | Only a mapped buildable set can serve as the integration and regression baseline. |
| Original class A dependencies | Q1 supports DR-001/006 and H2. Q2 contract supports DR-002 and H5. | Signed decisions plus the Q1 minimum field proof precede dependent integration. Earlier design approval stands. DR-002 also blocks release through actual Q2/Q8 success. |
| Class B per affected work | Q3–Q7, Q8 policy and delivery prototype. Q9 only for an unresolved recipient mapping or changed handler. | Do not select an unproven credential, persistence, photo, data or delivery path. Independent fixtures and layout work can proceed on a verified baseline. |
| Integration and release | P1 identity and requests Q1/Q3–Q5, P2 records and interactions Q6/Q7/Q9/Q10, P3 role and file Q2/Q8, P4 performance Q11. Q12 recovery. | Repeat prototype cases on the release candidate. All mandatory cells pass, decisions signed, failed cases rerun, rollback rehearsed. No blanket waiver through design approval. |

**Record for every run.** Store case ID and variant, C/F/DR references, executor and time, immutable UI/API/configuration IDs, policy and environment, browser/OS/model, orientation/input and network, fixture revision, exact expected and observed values, redacted evidence location, result, owner and retest version. Use approved QA identities and synthetic data. Never store tokens, cookie contents, client secrets, personal data or identifiable workbooks in logs or Jira. Collect decisions, counts and pseudonymous identifiers.

- **Pending** includes unavailable environment, absent owner decision or unobservable result. **Failed** means a measured violation. **Passed** requires the stated evidence for the exact version. A deliberately denied capability passes only its negative control. A required positive path must pass separately.
- For any unsupported combination record the signed reason, expected response and negative proof. No silent skipped cells. Evidence from another revision needs explicit equivalence or a rerun. Simulated widths and headless runs cannot prove mobile SSO, keyboard, VoiceOver, background behavior, real application handoff or memory pressure.
- Use the paired Windows reference and candidate with identical fixtures first. Then run the same expected results on each managed phone combination. Capture actual app-visible geometry with keyboard shown and hidden. Where browser or device telemetry is restricted, agree an observable substitute before testing. Otherwise leave pending.

## Q0. Reference, compilation and support matrix

**Release, frontend, product and endpoint · C01/C11 · F01/F14 · H1**

1. Retrieve a known-good Windows release, mapped code plus approved local deltas if any, lockfile, Node/npm versions, API and configuration. Register separate hashes for reference, candidate and recovery. Reproduce both optimized builds and run all configured specs and mock checks above. Require exit 0, zero failures, no removed coverage to hide errors. Record budgets, warnings, dependency and test counts. Verify emitted QA environment and assets.
2. Record Windows 11 build, Edge channel and approved patches, supported iOS majors, oldest/current managed models, lowest-memory and narrowest device, OS/Edge patch, region, engine evidence, management, policy revision, receiving apps and network. Freeze existing route and external-link inventory, expected column order, clicks, focus, visible filters, view flags, role controls, permissions, ordered IDs, file schema and intentional exceptions with product.
3. Capture reference workflows with native Windows Edge. Compare candidate results in Q9/Q10 and exports in Q2/Q8. If the Windows reference cannot be identified or no mapped set builds, stop integration. Request release-owned inputs or a separately authorized focused baseline repair. A failing checkout cannot authorize a new API or dropping a workflow.

## Q1. Deployment and single sign-in owner

**Identity, gateway, release, network and QA · C05/C11 · F02 · DR-001, DR-006 · H2**

Use clean Windows and managed iPhone profiles on the enterprise network. Determine the sole initiator in writing. Confirm the actual national cloud, approved broker registration and MDM/MAM capabilities for this tenant, including managed and policy-denied controls. Record trusted manifest values independently from the response, including UI and API origins with ports, app base, expected environment/version, issuer, client, audience and registered callbacks. Capture the redacted redirect sequence, TLS/trust result and API authorization decisions.

| Probe | Pass |
| --- | --- |
| Correct manifest, exact version GET. Then isolate missing field, unknown environment, wrong known environment, invalid version and unavailable response. | Expected environment starts once. Every negative case stops with a configuration diagnosis, zero wrong-provider interactions and zero protected requests. |
| Same-origin route priority or the selected cross-origin network topology | Deep refresh returns the app. API success, 401, 403 and unknown API produce the contracted API statuses/bodies without shell fallback. When required, preflight and actual response permit the exact origin, method and headers, including access to contracted file metadata. |
| Default entry and deep link with query/fragment | One owner and one successful interactive flow where prompted. Default returns to a valid internal page. Deep link restores the same record and flags once, then consumes the return state. Exact HTTPS callbacks and exit return include the deployment prefix. No loop, external redirect or pre-auth private content. |
| Managed SSO, MFA, policy denial and explicit logout | Authorized user reads the expected record. Unauthenticated API yields 401, authenticated unentitled read 403. No API grant on denied policy. One explicit exit terminates the local session and invokes the approved logout path once. A gateway option also demonstrates verified SPA identity and API handoff. |

The minimum early evidence is the signed topology and owner plus actual clean managed-device and Windows entry, deep return, authorized read, 401/403 and exit. Repeat everything through the final proxy. On failure correct registrations, trust, environment or route precedence and retest. An approved same-origin proxy is an option if separate delivery is impossible. Hold identity integration until proven.

## Q2. Role authorization and execution path

**API, data, directory, frontend and QA · C04/C10 · F03 · DR-002 · H5**

**Decision first.** Obtain the deployed versioned API/service policy or equivalent signed specification. Record rights distinct from reading, role applicability, canonical person/group keys and comparison, snapshot time, membership changes, count authority, expansion and body limits, error mapping, protection, approved destinations and single permitted path. If local generation is requested, require the equivalence evidence in [approved design line 49](approved-design.md#L49). The mock alone cannot settle this.

| Layer | Fixtures and assertions |
| --- | --- |
| Rendered group parent and real table | Use data for all five menus. Trigger full export separately for each. Only Members and Permitted Senders offer filters. Exercise their single and combined filters with matches spanning pages. Observe the actual event receiver, final requests and file sink. One click yields one operation. If server-generated, zero ordinary writer calls. Exercise the standalone icon where provided. Missing scope, listener or active selection cannot reach an ordinary download. |
| Service contract | Record COD and Global × owner, moderator, permittedsender, member, admin × full and selected operations (20 decision cells). For each applicable operation test authorized totals 199, 200 and 201 plus unauthenticated and forbidden accounts. Verify service-side enforcement even without UI controls. When the approved selected path is local, verify the actual authorization and protection authority for that path. For unsupported cells obtain signed behavior and denial evidence. |
| Count and completeness | Allow 199/200 with all conditions met. Deny 201 even with one selected match. At exactly 200 with missing or empty Members show the notice and zero Members controls. Other eligible roles remain available. Check complete details separately. Unknown total, truncated relationships or a body limit cannot yield a partial success. Require exact full data or explicit failure. |
| Snapshot | Compare ordered unique keys across all pages with the decoded workbook. Test normalized duplicates, null, empty, whitespace, changed role or membership, stale total and ambiguous group. For an ID contract reject the entire invalid selection. For an approved alternative require its signed equivalent handling. No widening, silent omission or empty file. |
| Race and failure | Double tap while pending, then edit a filter and complete. Expect one operation and the captured set. Repeat with switch of group, role context, account or page departure. Expect zero stale handoffs. Each current failure yields one accessible message. Validate service-specific denials and Q8 file checks. |

Stop the affected path if the contract or any required authorization outcome is absent. Reuse a verified service or obtain approval for an extension. No retry via another generation mode.

## Q3. Concurrent login, renewal and resume

**Identity, security, endpoint and frontend · C05/C06 · F04 · H2**

- On both platforms with the installed OIDC client and real QA registration, compare clean and returning sessions. Use two tabs, distinct deep links, A and B, reversed MFA completion, cancelled and invalid callbacks, expired credentials, offline return and policy denial. Record protocol event order, storage class and cookie attributes without values. Verify library code/PKCE, state and nonce checks, provider decision and signed persistence/renewal rules.
- Force same-session renewal, expiry, A→B and A→logout→A while a second tab is suspended. Lock/unlock, back/forward restore, reload and restart the browser. Include local sign-out with unavailable provider. Record first private render, account and request sequence after return.
- Pass if each transaction restores only its intended route once or safely requests re-entry on conflict, normal authorized flows complete, no old data appears, no protected action runs before verification and one renewal serves concurrent surviving operations. Same-session context survives. Fresh sign-in gets a fresh generation. Logout is reflected in all active and restored tabs. Distinguish local exit from a failed remote termination.
- On ambiguity withhold private state and restart interactively. Stop dependent storage or session changes until a library-supported alternative or approved gateway handoff passes the same tests. Require H2 before any migration.

## Q4. Request, route and error ownership

**Frontend and API QA · C03/C06 · F05/F11 · DR-004, DR-008, R2-02**

Use Jasmine controlled clocks, both registered authorization interceptors in actual order, the error interceptor and a final HTTP spy. Record only count, placeholder credential presence and synthetic generation. Follow with the optimized app and controlled QA delay.

| Sequence | Observable result |
| --- | --- |
| Verified A renews successfully. Simultaneous reads wait. | Each valid surviving operation sent exactly once under A. No competing renewal or duplicate bearer. |
| While waiting, unsubscribe, time out, sign out, invalidate, switch to B or reauthenticate A. Release the token. | Zero downstream sends for each old wait. A subsequent B action sends once under B. Unverified actions send zero. |
| Approved API, exact public GET, non-API path, same host different port, unrelated destination and provider request | Only the approved protected API receives the directory credential. No anonymous dispatch of a protected request. |
| Slow query A, fast B, repeat A. Reuse the same group component for two records. Destroy, re-enter and complete old reads. | Only the latest sequence updates rows, count, loading, errors, details, history, title or filename. Zero late writes or files. Repeated entry does not accumulate active listeners or extra requests. |
| Offline/status 0, timeout, 401, 403, server fault and redirected HTML | One appropriate current notice or approved placeholder. No false empty results, automatic export retry, unauthorized file, login loop or sign-out on a mere permission denial. |

If a case fails, repair the request owner, cancellation or final context check before integrating that path. Once a request has left the browser, measure stale side effects separately from cancellation.

## Q5. History, identity display and notes

**Data, endpoint, security and QA · C07 · F06 · DR-003, DR-005 · H3**

Use two same-origin tabs, two accounts, eleven unique records per category, repeats, two legacy lists and a sentinel unrelated key. Obtain a signed field allowlist and retention period. Test startup, upgrade, switch, logout, expiry and same-account re-entry. Complete A's profile request after B's profile. Exercise malformed JSON, invalid shape, storage denied, quota exceeded, expired records and an unavailable identity store independently.

Require zero private history reads, displays or writes before verified identity, excluding approved targeted legacy deletion. Only the two legacy keys retire at upgrade. Sentinel intact, zero cross-viewer results or late assignments, ten unique records per category in expected recency order and repeat moved to front. Both service and navigation profile, avatar and self determination reflect only the current identity. Optional write failure preserves the authorized detail. Identity failure withholds private content. Compare stored fields and expiry with H3. If persistence is prohibited, propose session-only behavior for approval and repeat.

Render representative notes and links in group detail. Verify expected text, line breaks and accepted formatting, no execution or unapproved navigation, and no bypass on the binding. If safe HTML cannot preserve required content, obtain approval for text or a narrower content contract. Do not restore unchecked trust.

## Q6. Protected JPEG and cache lifecycle

**Frontend, API, endpoint and QA · C08 · F07 · DR-007, R2-01 · H3/H7**

1. Capture all effective CSP headers on the candidate. Use known authorized 48 and 256 JPEGs on both platforms. Test object URLs first. For permitted images require matching content with both natural dimensions positive. Missing, forbidden, malformed and non-image responses produce only the agreed placeholder or closed preview.
2. Warm both sizes in memory and HTTP under A. Leave requests queued, in flight and converting. Switch to B and finish A. Require zero visible A pixels, stale cache writes, published conversions or reuse by B. Verify B permitted and denied, conditional response authorization including 304, same-account re-entry and within-session grant/revocation within the signed time window. Same-session renewal and rotation must not refetch still-valid hits.
3. On the oldest and lowest-memory configurations repeat scroll, open, close, change record and switch accounts for 20 cycles. Verify the existing queue limit of four and cache limit of 400, same-key deduplication, no surviving obsolete tasks or view references after the agreed cleanup interval. Record object URL creation/release balance, peak and settled usage. If process metrics are unavailable, preapprove numerical proxies such as reachable encoded bytes, live references and pressure events.
4. Any wrong viewer, decode failure or exceeded budget stops adoption. Fix ownership first. For a policy or decode failure repeat using the permitted in-memory JPEG alternative. Escalate any same-origin delivery change and rerun under the final policy.

## Q7. Directory and report projection

**Directory, API, reporting and product · C04 · F08 · DR-009 · H4**

Record a signed data dictionary with namespace, canonical keys, comparison, rename/alias mapping, subject, eligible actions and field meanings. Use matching Windows and phone fixtures for self, another profile, ordinary search and history. Assert displayed values, filter results, detail URLs, tracking stability, actions and ordinary workbook output together.

- Same name with different verified keys yields two rows. Verified alias and repeated relationships for one subject yield one row with the expected union. Two unresolved keys remain distinct. Unroutable entries expose no misleading link. Empty login IDs cannot confer self status.
- Give viewer and subject different roles. Test Member, Owner, Admin, Moderator, Permitted Sender, blank and clear independently. Check unknown or incomplete Global relations. Require signed subject labels and exactly the signed action eligibility. No role in a table can grant export.
- Use differing restricted and ACL flags and the signed membership administration spelling. Match UI, each predicate and spreadsheet fields to their own approved data.
- Check DN empty with two fallback owners, DN absent with two, fallback empty, both absent and nonempty DN taking priority. Expect 0, 2, 0, blank and DN length respectively. Known counts numeric. Verify actual consuming-tool import.

An unresolved key stays distinct. Hold dependent mapping or schema changes until the directory resolves ambiguity or reporting approves a versioned compatibility rule.

## Q8. Protection, exact files and managed handoff

**Data, API, security and endpoint · C10 · F03/F09 · H5/H6**

Freeze each family’s expected columns, name/date, cell types, order, label, protection, permitted recipient application, restricted target and maximum pending time. Use minimum representative samples before choosing delivery and full candidate files before release.

- Ordinary people at 0, 1, 199, 200 and 201 matches, including a filtered subset across pages. Require all ordered matches for 1–200 and zero files otherwise. Ordinary groups use a proper subset filter on page 2 and still export the complete source. Reconcile role rows with Q2.
- Verify workbook structure under the approved format, expected MIME, exact filename, array-valued phones, leading zeros, plus signs and formula-like text stored as inert text. Verify classifications and required rights with approved tools, including actual opening by the allowed app and rejection of disallowed transfer. Metadata alone cannot certify encryption or access control.
- Feed a failed, empty, truncated, wrong-type, HTML, JSON, protection-missing or stale response. Require zero attempted handoffs. Test immediate and delayed generation, cancel, timeout, repeat tap, switching to another app and returning. One permitted gesture sequence produces one correct workbook. Cancellation produces no subsequent automatic save. If activation expires, test a single explicit Save gesture with renewed context checks and expiry. A target blocked by policy receives no file.

If either authorized use or required denial is unproven, hold that family. Seek an approved endpoint or generator change. Never redirect to unmanaged storage.

## Q9. Contact and clipboard interoperability

**Directory, product and endpoint · C09 · F10, F12 · DR-011 · H4/H6**

On Windows and actual managed phones use registered, absent and policy-denied handlers. From both the table and Profile try ampersand, plus and Mail ≠ UPN addresses. Inspect the actual Teams compose participant without sending. Require exactly one intended other participant. Check email recipient, work/corporate/personal phone targets including scalar and multiple values, No Texting behavior, external new-tab destinations and return to the original session. Verify targets without placing calls or changing records.

Test copy, permitted paste of the exact value, denied copy and blocked transfer independently. Fail on wrong target, truncated value, inaccessible controls or false success. Confirm blocked paths with endpoint policy evidence. Hold incorrect mappings for H4 and obtain H6 for any replacement handler. A denied path cannot stand in for the required permitted case.

## Q10. Functional, responsive and accessible parity

**Product, accessibility QA and frontend · C01–C04/C09 · F11, F12, F13 · DR-010, DR-011, CM-003, CM-005, R2-04**

Freeze at least 16 distinct rows per paginated fixture, late-page City and Building values, two known intersections, dissimilar employee fields, a single and last row, long data and two simultaneous filterable role tables. Record ordered IDs and totals before running. Compare Windows normal and zoomed views, simulated widths and physical managed phones in both orientations.

| Exercise | Required evidence |
| --- | --- |
| Search | Type and paste `abs'test tester user`, `test/sale@abc.com.cn` and `tester&market@abc.com.cn`. Check suggestion, full result, both View all flags, detail and deep refresh through the deployed proxy. Assert exactly the expected records, identifiers and query values. Test empty history entry, one and two characters, then three with a controlled 500 ms delay. No premature suggestion, retain size limit, show at most ten per type and use unlimited full-result request. |
| Selection | People only, groups only, mixed, few, none, IME, arrows, Escape, Tab, touch, mouse, Enter with and without an active item. Read-out matches active category and item. One intent causes one navigation, no premature composition submit or duplicated handlers. |
| Table geometry | At 320 CSS px require root `scrollWidth ≤ clientWidth + 1px`. At all tested sizes require no page sideways scrolling, aligned headers/filters/cells, last column reachable and operable, stable heading/actions/pagination, vertical page movement and table-only horizontal movement. Test diagonal touch, zoom, named region, visible focus, keyboard entry, pan and exit in both directions. |
| Data and filters | Check each C03 column and real MSID value. Start from page 2 for each available text and select filter. Type, paste or choose, clear and compare count and ordered IDs over all pages. Combine two known conditions, rotate, pan, open and close keyboard, clear separately. Preserve all values and results through viewport changes. No lost option on valid refresh. |
| Pagination and isolation | 15 rows per page, first/last and valid page retained on refresh, 16→1 clamped, empty→populated, fresh context reset. Context-preserving navigation keeps state. Changing one role table leaves the other untouched. IDs unique and focus returns to the right trigger. |
| Beyond tables | Brand, account, suggestions, Profile tabs, long contact values, metadata, external links, alerts, actual dialogs, image close and menu on a single/last row. No overlap that blocks a task. Test Windows hover and alternate clicks, phone touch, external keyboard and VoiceOver. Check C02 target size or documented exception, labels, focus return, no trap outside an active modal, and readable success/error distinctions. |

Retain screenshots or recordings with synthetic data, measured widths, focus path, selected IDs and request counts. Any unreachable required action, lost data, wrong record, desktop regression or duplicate activation fails. Adjust the smallest affected layout, input owner or overlay and rerun the same matrix.

## Q11. Reliability and performance

**Product, QA and frontend · C03/C08/C10/C11 · F11/F13/F14 · DR-012 · H7**

Before execution sign a measurement sheet for each metric. Record fixture rows and field widths, network profile, hardware, cold/warm state, reference, unit, sample count, aggregation, absolute limit and allowable regression where applicable. Measure same-device paired runs. Where no working phone reference exists, preapprove an absolute device limit. Missing numerical acceptance criteria leave the metric pending. No performance values are inferred from source.

- Compare cold response time, first contentful paint or approved equivalent, usable search time, filter commit to paint, API and JPEG requests, peak and settled image use. Include interrupted network, retry, suspension and renewal. No lost accepted input or unsolicited repeated operation.
- Instrument the full unpaged matcher for two instances. At most one pass per affected instance per committed effective filter or data change, including paste, IME, role projection and in-place content refresh. Zero additional passes for paging, rotation, scroll, overlay and unrelated router events. Zero new directory requests for local table filters. Verify exact IDs alongside counts.
- On the oldest phone and Windows run the largest signed ordinary group workbook. Measure click to ready, ready to approved opening, responsiveness, memory pressure and exact row count. Compare to the signed limits. Recheck optimized build warnings and errors.

Exceeding any agreed limit fails. Isolate CPU, network, memory or generation cost and retest a targeted correction. Any new row limit, worker or server generation decision requires evidence and approval.

## Q12. Release provenance and recovery

**Release, QA and identity · C11 · F14 · DR-013 · H7**

Retrieve three archives independently from the release store. For current production, candidate and known-good rollback, match 3/3 byte manifests and associated configurations, source/build provenance, API compatibility, routing, public base, identity registrations and effective headers. Check external CSS and strict CSP at cold start. Investigate differing hashes per file. A rebuilt artifact needs its own identity.

In isolated QA deploy the candidate, run the smoke set, then restore archived rollback bytes with approved matching QA configuration. Include a migrated profile. Record timestamps, digests, data and identity compatibility, and operator. Require restoration within the signed target with zero unauthorized or stale exposure. Repeat sign-in/out, allow/deny, deep refresh, CSS/CSP, search, photos and authorized file opening. Require all checks to pass without production credentials or production data.

Missing artifacts, security-incompatible rollback or failing smoke tests block release. Retain the working recovery copy and rerun after correction. Release and product must explicitly sign the executed evidence set, support matrix and outstanding residual risks before claiming support.
