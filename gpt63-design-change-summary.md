# Proposed design changes and approval brief

**13 December 2026 · Decision requested from the solution owner and product**

Approve the [candidate design](design-gpt63-candidate.md) and its [validation gates](validation-plan-gpt63.md) as the next working revision, subject to the owner decisions below. The [10 December approved design](approved-design.md) remains in force until this decision. No original document, production source, API, policy or release was changed.

The recommended architecture remains one Angular application with two shared native tables. This revision makes the desktop reference, identity boundaries, report permissions and managed-device outcomes testable before dependent work proceeds. Its most consequential change is sequencing. The current source is unbuildable, so a release-owned reference must be established before integration. Identity and report investigations can use approved isolated environments in parallel.

## What needs a human decision

| ID | Decision requested | Proposed default and exception requiring approval |
| --- | --- | --- |
| H0 | Solution owner and product adopt, return for revision or decline this candidate. | Retain business scope, approved architecture and the existing design closures. Adopt the explicit acceptance cases and dependency order. No production change is authorized by this document. |
| H1 | Product, release and endpoint sign reference workflows and actual versions. | Preserve every current Windows workflow and test the deployed managed fleet within the vendor window. Approve any exclusions, equivalence arguments or newly discovered mandatory external flows explicitly. |
| H2 | Identity, gateway, network, security and release choose the login owner and session policy. | Prefer library-managed SPA login. A verified gateway handoff, new credential model, persistence change, origin change or proxy requires explicit agreement and repeated proof. |
| H3 | Data, endpoint, security and API confirm retention and cache policy. | Retire only unowned history. Approve fields, retention period, session-only alternative if needed, image rights interval, representation and cleanup limits. |
| H4 | Directory, API, product and reporting approve data semantics. | Confirm canonical keys, profile subject, viewer actions, Mail/UPN, ACL and Owners import fixtures. Authorize any changed display, action eligibility or workbook mapping before implementation. |
| H5 | API and data approve a versioned export contract and protection matrix. | Keep existing endpoints. Reuse a verified selected-role operation if available. A new POST or equivalent local generation requires explicit authority. Record per-family rights and classification. |
| H6 | Endpoint, product and security approve handoff behavior. | Preserve sanctioned clients and destinations. Confirm allowed alternatives and pending-file expiry. A blocked mandatory workflow remains a release blocker. |
| H7 | Product, QA and release approve tolerances, deployment and recovery. | Sign numeric limits before testing, including fallback telemetry, then accept only measured results and a successful archive restoration. |

All eight decisions for this revision are pending or require a linked existing approval. H0 covers adoption only. H1–H7 are separate operational responsibilities. Existing sign-offs can be reused where their scope and exact candidate still match.

## Change and impact register

D numbers are line references in the [approved design](approved-design.md). F IDs link the [consolidated resolutions](gpt63-review-resolution.md) to the original review. Evidence includes the [current test record](validation-plan-gpt63.md#evidence) and source locations in that matrix. Complexity is relative engineering scope. Low means local changes or evidence collection, medium crosses shared controls or services, high spans security or enterprise contracts. Estimate delivery effort after the affected release version and contracts are known.

| Decision and evidence | Previous decision and reason to refine it | Candidate, implementation impact and benefit | Complexity, trade-off, regression/security risk and validation |
| --- | --- | --- | --- |
| C01 · F01/F14 · D9–13,109–113 | Prior worktree and proposed oldest/current devices were identified. Current builds and test compilation fail on different inputs. | Freeze release-owned Windows behavior, immutable source/config and exact device rows. Recover only the incompatible baseline pieces actually missing on that revision. | Medium. Delays integration but prevents preserving a broken behavior, targeting the wrong issuer or dropping desktop functions. H1, Q0. |
| C02 · F12 · D85–93 | Wide tables and page reflow approved. A root-width check alone misses static IDs, inaccessible triggers, clipped alerts and focus loss. | Keep caller visibility, native table and desktop geometry. Adapt shell, shared templates and active overlays. Add named actions and target/focus checks. | Medium. Overlay relocation can disrupt desktop focus and positioning. Preserve one controller, verify both instances and denial visibility. Q9/Q10. |
| C03 · F11/F13 · D30,87–95 | One ordered match result and context resets already approved. Multiple key handlers, repeated pipe calls, router resets and literal MSID text threaten parity. | Make committed input, refresh notification and request ownership explicit. Reuse matching logic, keep independent tables and a separate immutable export selection. | Medium. Caching derived rows risks stale results if updates are missed. Assert real values, same-reference refresh, ordered IDs and zero stale writes. Q4/Q10/Q11. |
| C04 · F08 · D64–70 | Previous examples named fewer roles than current filter options. Profile name merge, ACL and Owners discrepancies remain. | Preserve all choices. Bind subject roles and viewer actions separately. Use one signed projection for identity, UI and Excel. | Medium. Unknowns may look similar. Guessing merges records or changes action eligibility. Blank counts may break imports. H4, Q7. |
| C05 · F02/F04 · D18–26 | SPA preference, alternative gateway and three URL uses were settled. Effective tenant, sole initiator and concurrent callback behavior remain unknown. | Sequence one bootstrap and one return owner. Require independent environment pinning, actual registered paths and paired interactive proof. | High. Guard changes can cause double challenges or lockout. A different gateway or storage model increases security review and deployment cost. H2, Q1/Q3. |
| C06 · F04/F05/F11 · D22,28–32 | Pre-send generation checks existed. Polling, cancellation, suspended tabs and transport errors leave recovery ambiguous. | Bind each caller to its generation, cancel pre-send waits and recheck on resume. Exercise the full interceptor chain and separate HTTP denial from network failure. | High. Over-cancellation interrupts valid renewal. Under-cancellation leaks stale work. Assert zero stale and one surviving send per operation. H2, Q3/Q4. |
| C07 · F06 · D30–32,80 | Partitioning and note sanitization already required. Optional history errors can propagate through successful detail reads. | Contain history failures at the existing service, retire only named keys and guard profile writes. Keep safe text/HTML bindings. | Medium. Recents can become unavailable and formatting may change. Never expose another account or continue with unverifiable identity. H3, Q5. |
| C08 · F07 · D75–79 | Approved object-URL-first strategy and account isolation stand. Memory and HTTP reuse can outlive a permission change. | Preserve the queue and normal reuse, agree a rights-change interval, verify current authorization on conditional responses and measure references. | Medium. Stricter revalidation costs requests, data URLs cost memory. Select only a measured path. H3/H7, Q6. |
| C09 · F10/F12 · D89,93 | Single encoding and device tests were approved. Mail may differ from UPN, and copy feedback can misstate denial. | Retain handlers, verify actual recipients, normalize scalar/list phones and expose truthful outcomes. Keep other UI work independent. | Low for presentation, medium for directory mapping. Wrong recipient or unmanaged transfer is unacceptable. H4/H6, Q9. |
| C10 · F03/F09 · D37–59,105 | Role authorization was open. Parent and table now disagree. Label metadata and an API proposal cannot establish file rights. | Use one tested operation per trigger. Reject unresolved role scope, prove every service decision and recover ordinary-report policy without changing row sets. | High. Explicit failure may hold delivery. A new endpoint requires separate approval and stable keys. Local generation needs equivalent evidence. H5/H6, Q2/Q8/Q11. |
| C11 · F14 · D109–115,129 | P4, optimized builds and recovery already required. Local build digests cannot prove deployed compatibility. | Retain package policy and test actual headers, API priority, migration compatibility and restoration using three immutable archives. | Medium. Extra rehearsal protects rollback from incompatible data, authorization or config. H7, Q11/Q12. |

## Backlog decomposition after approval

These are proposed work boundaries with observable exits. They create no tickets and imply no authorization to deploy.

| Order and work | Starts when | Completion evidence |
| --- | --- | --- |
| 1. Release and QA establish the reference. Frontend scopes baseline repairs separately if needed. | H0 for adoption. Existing evidence can be inventoried now. | Q0 passing builds and full suite, mapped Windows fixture set and H1 inventory. |
| 2. Identity and API owners run independent feasibility work. Data and endpoint owners prepare policies and synthetic fixtures. | Approved QA or isolated environments and accountable owners available. Q0 need not delay these studies. | Q1 minimum proof, Q2 signed contract, Q3/Q5/Q6/Q7/Q8 prototype evidence for affected streams. |
| 3. Frontend adapts the shell and tables, then navigation, filters, dialogs and focus. | Q0 and frozen caller fixtures. No dependency on unapproved backend changes for layout work. | Q10 parity and Q11 local match-count assertions. Q7 before changing domain projections. |
| 4. Integrate session, storage and photo behavior as separate increments. | Q0 plus H2 and corresponding Q1/Q3/Q4 proof. H3 and Q5/Q6 before dependent changes. | P1 including real DI ordering, expiry, restored tabs and late writes. P2 image and accessibility evidence. |
| 5. Integrate approved group semantics, contacts and reports. | Q0 plus the relevant H4–H6 approvals, validated session boundary and corresponding prototype results. | Q2/Q7/Q8/Q9 on the integrated candidate. One permitted action, correct audience, zero unauthorized delivery. |
| 6. QA and release qualify the exact candidate. | Mapped optimized build, registered controls, signed scope and numerical limits. | All required P1–P4 results, Q12 restoration and H7 acceptance. |

## Final readiness assessment

| Dimension | Verdict | What remains |
| --- | --- | --- |
| Technical feasibility | **Conditionally Feasible** | Managed identity, data semantics, report enforcement, receiving apps and physical-device behavior still require proof. |
| Design readiness | **Conditionally Approved** as an architectural recommendation | **Human approval pending.** The original approval remains valid. The candidate is ready for the H0 decision. |
| Jira backlog readiness | **Ready with Prerequisite Spikes** | Use the work boundaries above, keeping owner decisions and release evidence separate. |
| Implementation readiness | **Blocked** on the inspected checkout | Q0 must pass first. The relevant Q and H decisions then control each dependent increment. |
| Release | **Blocked** | No managed-phone certification or deployed authorization proof. DR-002 remains an explicit release condition. |

**Decision record** — H0 pending. Record approver, date, candidate revision, decision and exceptions when supplied. No implementation should be inferred from this review package.
