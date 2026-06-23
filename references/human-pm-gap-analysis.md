# Human PM vs AI Requirement Review: Gap Analysis

## Context
This file captures the specific gaps identified when comparing AI BRD reviews against experienced human PM reviews, used to drive skill improvements.

## Historical Gaps (v2 → v4)

### Gap 1: SPEC 审查缺失 (→ v2.2)
**Human PM**: "SPEC不清晰，理论上是按机型(L/M) × 部件大类做界定"
**Fix**: Added 前提条件/规则检查框架

### Gap 2: Bad Case 拆解缺失 (→ v2.2)
**Human PM**: "700+ 没有细拆，不知道具体分几类情况"
**Fix**: Added 出错情况分类 + 可解比例计算

### Gap 3: 目标溯源缺失 (→ v2.2)
**Human PM**: "上线90%的target纯是人拍的"
**Fix**: Added 数字来源核对（真实数据 vs 拍脑袋目标）

### Gap 4: 测试用例覆盖度 (→ v2.2)
**Human PM**: "测试用例体量不够且与spec不对应"
**Fix**: Added 测试用例对应性检查

### Gap 5: 范围粒度不足 (→ v2.1)
**Human PM**: "需求范围过大，颗粒度未到执行粒度"
**Fix**: Added 需求拆解判断 + 拆解角度 + 优先级矩阵

## v5 新增核心差距：从"BRD审查器"到"资深AI产品经理"

### Gap 6: 业务本质理解缺失 (→ v5.0)
**Human PM**: 先理解"谁在什么场景下遇到什么问题，为什么现在要解决"
**AI (v4)**: 直接读文档内容，不还原业务场景
**Fix in v5**: Added 业务场景还原 + 利益相关者地图 + 业务目标翻译

### Gap 7: 系统能力抽象缺失 (→ v5.0)
**Human PM**: 从需求抽象出"系统需要提供哪些能力，这些能力如何组合"
**AI (v4)**: 只检查前提条件是否完整，不构建能力模型
**Fix in v5**: Added 能力清单 + 能力关系 + 能力成熟度评估

### Gap 8: 方案合理性评估缺失 (→ v5.0)
**Human PM**: 判断"提出的方案是否真的能解决问题，有没有更好的方案"
**AI (v4)**: 只检查目标是否量化、格式是否规范
**Fix in v5**: Added 方案-问题匹配度 + 替代方案对比 + 方案复杂度评估

### Gap 9: 风险识别太单一 (→ v5.0)
**Human PM**: 识别业务风险、技术风险、实施风险、组织风险
**AI (v4)**: 只识别文档缺失（"文档没写 XX"）
**Fix in v5**: Added 全维度风险识别（业务/技术/实施/依赖），每个风险都有概率 × 影响 × 应对方案

### Gap 10: 演进路径太简单 (→ v5.0)
**Human PM**: 给出完整的演进路径：验证期 → 扩展期 → 成熟期
**AI (v4)**: 只给 MVP 建议，没有验证标准和阶段依赖
**Fix in v5**: Added Phase 1/2/3 路线图，每个阶段有目标、范围、验证标准、预计周期

## Key Insight Evolution

**v2-v4**: "Human PMs think in rules and ceilings; AI thinks in formats and examples."
**v5**: "Human PMs think in business value and capability models; AI thinks in checklist items."

The v5 upgrade closes the gap by shifting from:
- **Checking → Understanding** (文档检查 → 业务理解)
- **Listing → Abstracting** (列问题 → 抽象能力模型)
- **Format → Logic** (格式验证 → 方案合理性评估)
- **Gaps → Risks** (文档缺口 → 全维度风险)
- **MVP → Roadmap** (单一建议 → 完整演进路径)
