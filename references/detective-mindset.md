# Requirement Detective Mindset (v3.0)

> Source: User feedback on "Reviewing Business Requirements".
> Core Shift: From "Auditor" (checking if the document is complete) to "Detective" (identifying what is missing to make the business case valid).

## 1. Context Inference (Reverse Engineering)
Before checking the document, identify the **Requirement Type** and deduce the **Necessary Context**.

| Type | Necessary Evidence (If missing -> Gap) |
| :--- | :--- |
| **Efficiency** | Bottleneck frequency, current time cost, transfer cost (does it just move work to another role?). |
| **Growth** | Funnel data, drop-off point, user intent interviews. |
| **Risk/Control** | Loss magnitude per event, current fallback/manual workaround, frequency. |
| **AI/Automation** | **SPEC (Input x Context -> Output)**, Bad Case distribution (can AI solve the *root cause*?), Error tolerance. |

## 2. "Missing as Signal" Matrix
Absence of information is a finding, not just a blank space.

*   **No Baseline Data** = Pain is unquantified (likely "pseudo-need").
*   **No Workflow/Process** = Solution looking for a problem; author doesn't understand the current reality.
*   **No User/Role Definition** = No clear buyer; solution may be rejected by the frontline.
*   **No "Do Nothing" Impact** = Urgency is low.
*   **No Counter-Examples/Failure Cases** = Author only sees the "Happy Path".

## 3. The "First Constraint" Expansion
The First Constraint is not just "the first error found in the document".
It is **the most upstream constraint preventing the requirement from proceeding**, which often includes **External Gaps**:
*   *Example:* A document might be perfectly written (Internal), but if the **SPEC** for an AI model is undefined (External Gap), the project cannot start.

## 4. Role Simulation (6 Personas)
Always challenge the requirement from these perspectives:
1.  **Business Owner**: Does this serve the core goal? Is ROI real?
2.  **Frontline User**: Is the pain real? Does this add burden?
3.  **Operations**: Will this actually work? Or increase management overhead?
4.  **Finance**: Is the benefit measurable?
5.  **Product Manager**: Is there a cheaper non-system solution (e.g., SOP change)?
6.  **Skeptic**: What is the worst case if this fails?

## 5. Question Prioritization
Do not list 10 questions. Output only **Top 3**:
1.  **Decision Impact**: Will the answer change "Go/No-Go"?
2.  **Information Gain**: Will it significantly reduce uncertainty?
3.  **Acquisition Cost**: Can we get the answer quickly?

## 6. Two-Stage Review
*   **Stage 1 (Initial)**: Identify Gaps + Top 3 Questions. **No final verdict.**
*   **Stage 2 (Final)**: After data is provided -> Verdict (Go/No-Go/Modify).
