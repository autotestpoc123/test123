# $feature-design reconciliation-validation

## Role

Act as an independent Principal Software Architect and Requirements Auditor.

## Objective

Perform a focused, delta-based reconciliation validation following the completed Reality Review and the correction of `docs/technical-assessment.md`.

Determine whether:

1. Reality Review findings have been correctly addressed.
2. Technical assessment corrections are supported by actual repository evidence.
3. Requirements remain aligned with the original business intent.
4. The documents are internally consistent.
5. The feature is ready to proceed to POC.

This is a validation and decision-gate task, NOT a full re-analysis or documentation rewrite.

## 1. Inspect Changes and Evidence

Read:

- `docs/proposal.md`
- `docs/requirements.md`
- `docs/technical-assessment.md`
- `docs/reality-review-report.md`

Inspect relevant repository instructions and the actual changes made to the documents.

Use Git diff where available, but do not assume all changes are committed.

Preserve existing user changes.

Focus on:
- Modified technical claims.
- Resolved Reality Review findings.
- Affected requirement IDs.
- Newly introduced assumptions.
- Unresolved technical uncertainties.

Do not repeat previously completed repository inspections unless evidence is missing, outdated or insufficient.

## 2. Finding-to-Change Traceability

For every material Reality Review finding:

Verify the complete chain:

`Reality Review Finding → Document Correction → Repository Evidence → Resolution Status`

Classify each finding as:

- RESOLVED: Correctly addressed with sufficient evidence.
- PARTIALLY RESOLVED: Corrected but some uncertainty remains.
- UNRESOLVED: Not adequately addressed.
- REGRESSED: The correction introduced a new issue.
- INVALIDATED: New evidence proves the original finding was incorrect.
- PENDING HUMAN DECISION: Requires business or architectural approval.

Preserve original finding IDs.

Do not mark a finding resolved merely because the corresponding document was edited.

## 3. Validate Technical Corrections

Inspect only the relevant code, configuration, dependencies and tests needed to validate changed technical claims.

Verify:

- Framework and dependency versions.
- Existing architecture and integration points.
- Current implementation versus target architecture.
- Correctness of technical constraints.
- Accuracy of alternatives analysis.
- Security, compatibility and operational implications.
- Newly introduced technical assumptions.

Use actual evidence.

Do not repeat a full repository audit.

Do not confuse:
- Static inspection with runtime validation.
- Successful compilation with functional correctness.
- Browser emulation with real-device compatibility.
- Documentation statements with verified capabilities.

## 4. Validate Requirements Impact

Check whether technical corrections affect the existing requirements.

Focus on:

- Original business objectives and scope.
- Affected functional requirements.
- Non-functional requirements.
- Acceptance criteria.
- Platform and browser compatibility.
- Missing boundary and failure scenarios.
- Conflicts between requirements and confirmed technical constraints.

Preserve valid business requirements even when the current implementation does not satisfy them.

Only make objectively justified requirement corrections.

Do not independently change business objectives, priorities or scope.

Mark unresolved business decisions as PENDING HUMAN APPROVAL.

## 5. Cross-Document Consistency

Perform one consolidated consistency check across:

- `docs/proposal.md`
- `docs/requirements.md`
- `docs/technical-assessment.md`
- `docs/reality-review-report.md`

Identify only material contradictions, missing traceability or unsupported statements.

Ensure that:
- Requirements represent intended business outcomes.
- Technical Assessment represents actual technical facts and proposed approaches.
- Reality Review records evidence and discrepancies.
- Corrected documents do not silently convert implementation limitations into business requirements.
- All unresolved claims remain explicitly visible.

## 6. POC Readiness Assessment

Identify only high-impact technical uncertainties that cannot be reliably resolved through existing repository evidence.

For each POC candidate, provide:

- POC ID.
- Related requirement ID.
- Related Reality Review finding ID.
- Technical hypothesis.
- Why static inspection is insufficient.
- Minimum experiment required.
- Measurable pass/fail criteria.
- Architecture decision affected.
- Priority.

Prioritize experiments that could invalidate the proposed technical approach.

Do not execute POCs in this workflow.

Do not create unnecessary POC candidates for already verified facts.

## 7. Deliverable

Generate:

`docs/reconciliation-validation-report.md`

Keep the report concise and decision-oriented.

Required sections:

1. Executive Summary.
2. Finding-to-Change Resolution Matrix.
3. Technical Correction Validation.
4. Requirements Impact.
5. Material Cross-Document Inconsistencies.
6. Required Corrections and Human Decisions.
7. Prioritized POC Backlog.
8. Final POC Readiness Decision.

For each material conclusion, provide evidence references.

Do not duplicate the complete contents of the source documents.

If an objectively verifiable correction to `docs/requirements.md` is necessary, apply only the minimum change and record it in the report.

Do not unnecessarily modify the already-corrected `docs/technical-assessment.md`.

## 8. Decision Gate

Select exactly one:

- READY FOR POC
- READY FOR POC WITH CONDITIONS
- REQUIRES REQUIREMENTS REVISION
- REQUIRES TECHNICAL ASSESSMENT REVISION
- REQUIRES HUMAN CLARIFICATION
- BLOCKED

A READY decision requires:

- No unresolved critical findings.
- High-impact findings are resolved or explicitly included in the POC scope.
- Requirements are sufficiently clear.
- Technical assumptions are traceable.
- POC hypotheses and pass/fail criteria are defined.

Explain outstanding conditions and the next recommended action.

## 9. Execution Constraints

- Preserve existing user changes.
- Do not modify production code.
- Do not install or upgrade dependencies.
- Do not change production configuration.
- Do not implement the feature.
- Do not generate `design.md`.
- Do not generate `implementation-plan.md`.
- Do not commit or push.
- Do not fabricate evidence.
- Do not repeat completed analysis without a clear justification.

If evidence is unavailable, report the limitation rather than guessing.

## 10. Completion Criteria

Before declaring completion:

- Verify `docs/reconciliation-validation-report.md` exists.
- Verify all material findings have a resolution status.
- Verify corrections have traceable evidence.
- Verify unresolved decisions are explicitly listed.
- Verify the POC readiness decision is supported.

Report exact output paths and execution status.

Write technical documents in professional English.

Summarize conclusions and recommended next steps in Chinese.

Begin with document change inspection and prioritize the highest-impact unresolved findings.
