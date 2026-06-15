# Human PM vs AI Requirement Review: Gap Analysis

## Context
This file captures the specific gaps identified when comparing AI BRD reviews against experienced human PM reviews, used to drive v2.1 and v2.2 skill improvements.

## Gap 1: SPEC 审查缺失 (→ v2.2)

| Dimension | AI Behavior | Human PM Behavior |
|-----------|-------------|-------------------|
| SPEC Definition | Not mentioned. AI focused on scenario examples (正常/异常/边界 types) but didn't ask "what is the SPEC?" | "SPEC不清晰，理论上是按机型(L/M) × 部件大类做界定，目前没有澄清，导致需求边界不明确" |
| Root Cause | AI treats scenario examples as sufficient | Examples are just data points; SPEC is the rule. Without SPEC, boundary is undefined and targets (like 90% coverage) are baseless |

**Fix in v2.2**: Added "第零步: SPEC 审查" — check `输入 × 上下文 → 输出` mapping. Missing SPEC → First Constraint.

## Gap 2: Bad Case 拆解缺失 (→ v2.2)

| Dimension | AI Behavior | Human PM Behavior |
|-----------|-------------|-------------------|
| Error Data | Accepts surface numbers (780+/month) as "quantified现状" | "当前每周返件号错的总数（700+）没有细拆，不知道这类bad case内具体分几类情况，导致不能确定通过系统确定返件编码实际能解决的覆盖率" |
| Root Cause | AI sees a number → marks as "已确认" | Without error-type breakdown, can't determine what % of errors AI can actually solve |

**Fix in v2.2**: Added Bad Case 拆解 — classify error types, compute AI-solvable ceiling = (AI-solvable errors / total errors).

## Gap 3: 目标溯源缺失 (→ v2.2)

| Dimension | AI Behavior | Human PM Behavior |
|-----------|-------------|-------------------|
| Target Validation | Checks format only (has number? has timeline? → "SMART ✅") | "上线90%的target纯是人拍的，口径和计算逻辑均不清晰，理论上应该先确定spec，基于此sepc和历史工单数据确定覆盖率天花板，再基于历史数据上的实际批量测试结论定上线及运营指标" |
| Root Cause | AI validates SMART format, not logical derivation | Targets must be derived from SPEC coverage ceiling + historical batch test results |

**Fix in v2.2**: Added 指标溯源 check — target must have derivation logic (SPEC ceiling / historical testing).

## Gap 4: 测试用例覆盖度 (→ v2.2)

| Dimension | AI Behavior | Human PM Behavior |
|-----------|-------------|-------------------|
| Test Cases | "Need more examples, supplement 20-30 normal cases" | "测试用例体量不够且与spec不对应" |
| Root Cause | AI suggests adding quantity | Test cases must cover SPEC matrix cross-points structurally, not just accumulate numbers |

**Fix in v2.2**: Upgraded test case check from quantity to SPEC coverage — must cover all SPEC matrix cross-points.

## Gap 5: 范围粒度不足 (→ v2.1)

| Dimension | AI Behavior | Human PM Behavior |
|-----------|-------------|-------------------|
| Scope Granularity | "范围不清晰，建议开会确认" | "需求范围过大，颗粒度未到执行粒度，会导致后续无法实施或实施后难以做问题分群调优" |
| Root Cause | AI stops at "unclear, suggest meeting" | Must provide concrete decomposition framework (e.g., 通路×阶段 matrix) with ROI-based phasing |

**Fix in v2.1**: Added 范围粒度检查 + 多维度拆解框架 + RoadMap inversion logic.

## Key Insight

**Human PMs think in rules and ceilings; AI thinks in formats and examples.**
- SPEC (规则) > Examples (数据点)
- Error-type breakdown (可解比例) > Total count (总数)
- Derived targets (天花板→指标) > Format-checked targets (SMART格式)
- SPEC coverage (结构化覆盖) > Example count (数量凑够)
