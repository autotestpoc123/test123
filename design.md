# $feature-design reality-review-recovery

Act as an independent Principal Software Architect and Technical Auditor.

## Objective

The previous Reality Review was performed, and some VERIFIED and CONTRADICTED claims were identified.

However, the expected deliverable:

`docs/reality-review-report.md`

was not generated.

Your task is to recover, consolidate and validate the existing Reality Review findings, then generate the missing report.

This is a recovery and evidence consolidation task, NOT an automatic full re-execution of Reality Review.

## 1. Recover Existing Review Evidence

Inspect the following sources:

- Current conversation context and available previous review outputs.
- Existing project Markdown documents.
- Existing review notes and findings.
- Relevant Git changes and uncommitted files.
- Actual repository source code and configurations.
- Existing test results and execution evidence.

Read:

- `docs/proposal.md`
- `docs/requirements.md`
- `docs/technical-assessment.md`

Search for existing VERIFIED, CONTRADICTED, PARTIALLY VERIFIED and other review findings.

Do not assume that missing information was previously verified.

## 2. Evidence Verification

For each recovered finding:

- Preserve its original finding ID if available.
- Identify its original source.
- Recheck the supporting repository evidence.
- Verify file paths, symbols, configuration and test results.
- Confirm whether the original classification is still valid.
- Identify missing or outdated evidence.

Do not fabricate historical test results or claim that an experiment was executed when no execution evidence exists.

If a finding cannot be recovered or verified, classify it as UNVERIFIABLE or INCOMPLETE.

## 3. Gap Recovery

Identify review areas where the previous results are incomplete.

Perform only the minimum additional repository inspection necessary to complete the report.

Do not repeat already completed checks unless their evidence is missing, invalid or outdated.

Do not execute the full POC workflow.

## 4. Generate Missing Deliverable

Create:

`docs/reality-review-report.md`

Use this structure:

1. Executive Summary.
2. Repository and Environment Baseline.
3. Critical Claim Verification Matrix.
4. VERIFIED Claims.
5. CONTRADICTED Claims.
6. PARTIALLY VERIFIED and UNVERIFIABLE Claims.
7. Missing Requirements and Technical Constraints.
8. Prioritized Findings.
9. Recommended POC Candidates.
10. Remaining Risks.
11. Final Readiness Recommendation.

Every material finding must include:

- Finding ID.
- Original document and section.
- Original claim.
- Verification status.
- Actual evidence.
- Evidence source and file references.
- Confidence level.
- Impact.
- Recommended action.

Clearly distinguish recovered historical findings from newly performed verification.

## 5. Recovery Integrity

- Do not modify `docs/requirements.md`.
- Do not modify `docs/technical-assessment.md`.
- Do not implement the feature.
- Do not modify production source code.
- Do not install or upgrade dependencies.
- Do not generate `design.md` or `implementation-plan.md`.
- Do not commit or push.

Preserve all existing user changes.

If previous review evidence is unavailable, explicitly report the limitation instead of inventing findings.

## 6. Final Validation

After generating the report:

- Verify that every recovered finding has traceable evidence.
- Verify that all important VERIFIED and CONTRADICTED claims are represented.
- Identify unresolved findings.
- Confirm that the report does not overstate validation.
- Confirm that the report is suitable as input for the subsequent reconciliation workflow.

Provide a Chinese summary of the recovery results.

Begin by inspecting existing review artifacts and available evidence. Do not restart the entire Reality Review unnecessarily.
