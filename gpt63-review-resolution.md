# Consolidated design review resolution

**13 December 2026 · Proposed dispositions for human approval**

Read with the [candidate](design-gpt63-candidate.md), [change summary](gpt63-design-change-summary.md) and [updated validation plan](validation-plan-gpt63.md). Each row disposes of a recommendation. **Acceptance means the rule belongs in the design.** It supplies no implementation, sign-off or device evidence. “Requires Validation” preserves a conditional decision until its evidence exists. “Deferred” postpones optional work. “Rejected” excludes an unsupported or incompatible change. “Partially Accepted” retains only the identified portion.

The controlling records are the [business requirements](proposal.md) and [approved design](approved-design.md#L5) with supporting [first](review-resolution-round-1.md), [second](review-resolution-round-2.md) and [cross-model](cross-model-review-resolution.md) decisions. The [independent findings](gpt63-independent-design-review.md#L148) and [reconciliation](gpt63-review-reconciliation.md#L30) add evidence. This register retains the existing approval and all five closed design decisions. The original A dependencies still require evidence. B constrains dependent implementation, C requires integration or release validation, D is accepted or deferred residual risk.

## Independent findings

Source paths are relative to `src/app/`. Component names abbreviate their `.component.ts` or `.component.html` files under `components/` or `components/common/`. The [current run record](validation-plan-gpt63.md#evidence) establishes the source fingerprint. Validation references give the owner, environment, pass and failure criteria.

| Finding and origin | Disposition | Technical basis and resulting decision | Candidate and evidence still required |
| --- | --- | --- | --- |
| F01 · Critical · New local failure · CM-001, DR-013 | Accepted | Both optimized builds failed and specs did not execute. Earlier passing inputs differ. Require a mapped working reference. Do not infer a production outage or rebuild the whole suite. | C01/C11 · B · Q0 failed locally. Q12 remains C. |
| F02 · High · Existing · DR-001/006, CM-004/006 | Partially Accepted | `app-routing.module.ts:15–53` has eight pass-through entries. `auth/auth-config-http.module.ts:15,21–22` mixes router and provider addresses. Retain a single initiator, registered addresses and the manifest check. The design already has user approval. The initiator remains unconfirmed. | C05 · A · H2, Q1 then Q3. |
| F03 · High · Existing · DR-002, CM-002, R2-03 | Partially Accepted | `group-view.html:189–231` expects `groupExport` while `user-table.ts:44,85–88,219–241` exposes an event path. Both `user-table.html:19–27` actions call the ordinary writer. G172 describes an older version. Require a tested single path and full service coverage. Neither POST availability nor ten positive type-role combinations can be assumed. | C10 · A and release · H5/H6, Q2/Q8. No live contract proof. |
| F04 · High · New test gap · DR-001/003, CM-004 | Requires Validation | `app.module.ts:97–100` selects local storage. The installed OIDC 19.0.2 bundle at 1241–1273,1377–1411,5738–5768 stores redirect and protocol state by configuration. Test distinct simultaneous flows. Neither a collision nor the safety of a storage switch is established. | C05/C06 · B · H2, Q3 before storage selection. |
| F05 · High · Added evidence · DR-004/008, R2-02 | Accepted | `interceptor/oidc.authorization.interceptor.ts:14–46` bridges polling and a Promise. `interceptor/custom-request-interceptor.service.ts:69–98` labels status 0 as login failure. Retain destination and generation checks, require cancellation before dispatch and distinct transport recovery. Registration of two interceptors cannot prove duplicate authorization. | C06 · B · Q4, P1. |
| F06 · High · Added evidence · DR-003/005 | Accepted | `service/local-storage.service.ts:17–104` and `service/user.service.ts:18–36`, `service/group.service.ts:18–26` couple optional writes to successful reads. A throwing tap propagated an error in the isolated control. Contain optional failures. Keep identity fail-closed and the existing notes decision. | C07 · B · H3, Q5 including actual late profile writes. |
| F07 · High · Existing · DR-007, R2-01 | Partially Accepted | `service/user-photo.service.ts:59–106,138–211,252–320` already revalidates on misses. Preserve that behavior, verify warm caches, rights changes and viewer isolation. The old synthetic CSP result cannot mandate data URLs or a new lifetime. | C08 · B · H3/H7, Q6 pending. |
| F08 · High · Added evidence · DR-009 | Accepted | `group-table.html:53–64,116–127`, `pipes/filter-groups.pipe.ts:39–63` and `group-table.ts:162–178` disagree on roles, management flags or counts. Preserve all five role choices, blank and clear. Separate subject projection from viewer actions. The exact data mapping remains unsigned. | C04 · B · H4, Q7 and Q10. |
| F09 · High · Existing · DR-012 and adjacent DR-002 | Accepted | [First design 90–92](validated-design.md#L90) and [v2 95–98](validated-design-v2.md#L95) already sought protection rules for each family. `service/download-excel.service.ts:17–25` has optional metadata. Restore explicit policy checks while retaining ordinary row scopes. No blanket encryption assumption. | C10 · B for policy, C for delivery · H5/H6, Q8/Q11. |
| F10 · High · Conflicting timing · DR-011 | Partially Accepted | `user-table.html:187–217` and `profile-view.html:159–207,240–272` use Mail and handler links. Resolve Mail versus UPN, multiple phone values and actual client behavior. A missing mapping blocks its own action. Making every handoff a prerequisite to independent UI work adds delay without proof. | C09 · C, targeted B when necessary · H4/H6, Q9. |
| F11 · High · Already resolved · DR-008, CM-005 | Accepted | Matrix 1 lines 67–69 already documented reversed rows and missing teardown. `group-view.ts:31–44,67–90` still lacks a destroy signal. Enforce the existing rule at service and view writes. Add reused route and A→B→A tests. | C03/C06 · C · Q4/Q10/Q11. |
| F12 · Medium · Added evidence · CM-003, DR-011, R2-04 | Accepted | `notification.component.scss:3–35` has fixed offset/width. `profile-view.ts:75–76` and `group-view.ts:87–88` style failed copy as success. `user-view.html:52–79,101–107` needs actual focus and tab checks. Require reachable controls, truthful feedback and observable return focus. | C02/C09 · C · Q9/Q10. |
| F13 · Medium · Already resolved · DR-010, CM-005, R2-04 | Accepted | `navigation-bar.ts:120–191` has modulo-ten selection alongside typeahead. `user-table.ts:141–150` and `group-table.ts:117–122` reset on router events. Apply committed input, one ordered result and business-context reset. Enforce the existing call-count test. No device slowdown has been measured. | C03 · C · Q10/Q11. |
| F14 · Medium · Existing · DR-013, CM-001/006 | Accepted | `angular.json:36–81,109–133,163–178` separates production globals, QA settings and test assets. Freeze the real support matrix early, compare optimized bundles and retain the three-archive restoration gate. | C01/C11 · H1/H7, Q0 early, Q11/Q12 at C. |

## Historical decisions retained

The state column tracks design closure separately from this candidate's disposition. This preserves [five closed, two partial, one open and five pending](cross-model-review-resolution.md#L43). None is reopened.

| ID | Candidate disposition | Historical state and technical reason | Exit or regression proof |
| --- | --- | --- | --- |
| DR-001 | Partially Accepted | Partially Resolved. One owner required. SPA preferred, gateway remains conditional. | H2, Q1/Q3 |
| DR-002 | Requires Validation | Open. [Explicit release block](review-resolution-round-1.md#L33) survives. Signed contract and actual allowed/denied delivery required. | H5/H6, Q2/Q8 |
| DR-003 | Requires Validation | Pending Validation. No owner for legacy entries. Retention and cross-tab behavior need evidence. | H3, Q5 |
| DR-004 | Accepted | Closed. Exact credential destination and exact public GET are settled. | Q4 final handler |
| DR-005 | Accepted | Closed. Sanitize directory HTML or use approved text. Claimed repair elsewhere does not remove the local binding check. | Q5 rendering |
| DR-006 | Requires Validation | Pending Validation. Loopback configuration cannot prove phone routing, trust or tenant. | Q1, Q12 |
| DR-007 | Requires Validation | Pending Validation. Effective CSP, real JPEGs, both sizes and device memory decide representation. | Q6 |
| DR-008 | Accepted | Closed. Latest context owns UI, side effects and saves. In-context filter changes preserve a captured file. | Q2/Q4 |
| DR-009 | Partially Accepted | Partially Resolved. Name-based collapse and Owners disagreement were reproduced. Authoritative field meanings still need sign-off. | H4, Q7 |
| DR-010 | Accepted | Closed. Both pagination windows now bind 3. A button limit cannot correct an invalid page after 16→1. | Q10 |
| DR-011 | Requires Validation | Pending Validation. Keyboard sequence, VoiceOver, actual recipient and policy need native clients. | Q9/Q10 |
| DR-012 | Accepted | Closed. Preserve the complete group input. Performance and actual opening remain release tests. | Q8/Q11 |
| DR-013 | Requires Validation | Pending Validation. Source fingerprints cannot replace recoverable release packages. | Q0/Q12 |

## Follow-up findings and rejected alternatives

| ID | Disposition | Decision, evidence and remaining check |
| --- | --- | --- |
| R2-01 | Accepted | Session-specific image retirement must allow the next viewer to fetch. Terminal service teardown is unsuitable. C08, Q6. |
| R2-02 | Accepted | A correct URL cannot protect an old request waiting for a new account. Require zero stale sends and one surviving send. C06, Q4. |
| R2-03 | Accepted | Five full menus and two filterable tables follow the actual templates. Test 200 with omitted Members separately from the service matrix. C10, Q2. |
| R2-04 | Accepted | Geometry alone misses keyboard reach, filter results and focus ownership. C02/C03, Q10. |
| CM-001 | Partially Accepted | Confirm drift and map actual artifacts. Reject forced checkout of unverified UI/API revisions, mass renaming or deleting tests. C01, Q0/Q12. |
| CM-002 | Partially Accepted | Require COD/Global evidence and separate body, expansion and business limits. Reported server limits, scope-only decisions and middleware responses lack mapped service evidence. C10, Q2. |
| CM-003 | Accepted | Test the complete page, real prompts, metadata, Profile and overlays. Unused CSS cannot establish a failing workflow. C02, Q10. |
| CM-004 | Accepted | Serializer control distinguished `/` from an absolute default parsed as `/https:`. Keep router and provider destinations separate. C05, Q1. |
| CM-005 | Partially Accepted | Reuse matches, avoid blanket resets and keydown lag. Current group paginator reads filtered length directly. Reject a fixed scan count per gesture without measurement. C03, Q11. |
| CM-006 | Partially Accepted | Verify actual deployment and preflight. Reject presumed port and missing QA options. Standalone QA has optimization and source maps disabled. C11, Q1/Q12. |
| D01 | Accepted | Horizontal travel is the cost of retaining all columns. No unreachable action is acceptable. Q10. |
| D02 | Accepted | Retire only unowned legacy lists. Initial loss of those recents is bounded and already disclosed. Q5. |
| D03 | Deferred | New workflows lack business authority. Inventory existing links and advanced search first. H1, Q0. |

**Rejected.** Automatic reversal of the prior approval, a forced authentication storage migration, silent local fallback after export denial, broad CSP relaxation and replacing the entire test suite lack evidence or conflict with the approved controls. A different result on the release-owned revision changes the implementation work, not the acceptance obligations.

**Deferred.** A new component library, parallel mobile UI, global state store, worker or separate export service has no demonstrated need. Reconsider a narrow alternative only after a failing Q6, Q8, Q10 or Q11 demonstrates the limit and an owner approves the contract impact.

**Still pending.** The [H0–H7 decision register](design-gpt63-candidate.md#approval-and-readiness) governs adoption, owners and deadlines. A planned test or signed design cannot substitute for the measured results required for release.
