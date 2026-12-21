# classflow-cloud.js · A4 补丁与回归说明

> 补丁文件：`classflow-cloud-A4-patched.js`（基于上游 `main` 分支 `classflow-cloud.js`，208 行）  
> 适用：`classflow.js`（A4 版）配套使用  
> 本补丁**只改题目查询的取字段**，不改三表结构、不改发布逻辑、不改作答逻辑。

---

## 1. 缺陷确认（与你核对一致）

| 事实                     | 位置                       | 说明                                                                                                               |
| ---------------------- | ------------------------ | ---------------------------------------------------------------------------------------------------------------- |
| `answer_index` 写入正常    | `classflow-cloud.js:126` | `publishQuestion` 的 payload 中 `answer_index: parseInt(q.answer_index,10) >= 0 ? parseInt(...) : 0`，标准答案**已正确入库** |
| `fetchQuestions` 不查该字段 | `classflow-cloud.js:139` | `.select("id, room, stem, options, published, created_at")` —— 无 `answer_index`                                  |

**后果**：教师刷新页面后、或对**历史题目**（本次会话未发布过的）点「答题统计」时，前端拿不到标准答案 → 正确率无从计算。这正是你要求放弃「发布回调内存缓存」作为唯一来源的原因。

---

## 2. 补丁内容（2 处）

### 2.1 `fetchQuestions` 增加 `opts.withAnswer` 开关（第 135–152 行）

```js
  /* A4：opts.withAnswer 为真时额外取 answer_index。
     默认不取，避免学生端通过 fetchQuestions 读到标准答案。 */
  function fetchQuestions(sinceId, opts){
    var n = parseInt(sinceId, 10) || 0;
    var withAnswer = !!(opts && opts.withAnswer);
    return ensureClient().then(function(c){
      return c.database.from("cf_questions")
        .select(withAnswer ? "id, room, stem, options, answer_index, published, created_at"
                           : "id, room, stem, options, published, created_at")
        .eq("room", roomOf())
        .eq("published", true)
        .gt("id", n)
        .order("id", {ascending:true})
        .limit(100);
    }).then(unwrap);
  }
```

**为什么不无条件加 `answer_index`（对原指令的一处必要收窄）：**

`fetchQuestions` 同时服务于**学生端**（`classflow.js` 的 `startLiveSync` 轮询、`showIncomingQuestion` 都调它）。若在 select 中无条件加入 `answer_index`，学生端拉到题目时会**同时拿到标准答案**——这会把「课堂答题」变成「开卷答题」，且与 D4 §1.6「`answer_index` 列级 `REVOKE`、只让教师可见」的安全设计直接冲突。

因此改为**按需取字段**：只有教师端显式传 `{withAnswer:true}` 时才附带 `answer_index`，其余调用方行为逐字节不变。

> 若你确认课堂为「教师发题、学生作答即开卷」的低风险场景，可把 `fetchQuestions` 的 select 改为无条件包含 `answer_index` 并删除 `opts` 分支 —— 但那样学生端可见标准答案，需你明确授权后再改。

### 2.2 新增 `fetchQuestionById(id)`（第 153–165 行）

```js
  /* A4 新增：按 id 精确取一题（含 answer_index），用于统计兜底。
     仅教师端调用；取不到返回空数组，不抛错。 */
  function fetchQuestionById(id){
    var qid = parseInt(id, 10);
    if(!qid) return Promise.resolve([]);
    return ensureClient().then(function(c){
      return c.database.from("cf_questions")
        .select("id, room, stem, options, answer_index, published, created_at")
        .eq("room", roomOf())
        .eq("id", qid)
        .limit(1);
    }).then(unwrap);
  }
```

**为什么需要它**：`fetchQuestions(0, {withAnswer:true})` 走的是 `published = true` 且 `limit(100)` 的**增量查询**——教师端的题目列表只保留**最近 100 条已发布题目**。若题目已撤回（`published = false`）或超出 100 条窗口，列表里根本没有它。`fetchQuestionById` 按主键精确取，是统计侧的**兜底路径**。

`id` 无效时直接 `Promise.resolve([])`，不发起请求、不抛错。

### 2.3 导出（`window.ClassFlowCloud`）

```js
    fetchQuestions: fetchQuestions,
    fetchQuestionById: fetchQuestionById,
```

---

## 3. 补丁后 `answer_index` 的三级来源（前端侧）

| 优先级 | 来源                                             | 覆盖场景                             |
| --- | ---------------------------------------------- | -------------------------------- |
| ①   | `state.qmeta` 缓存（由 `refreshTeacherList` 成功后写入） | 教师端刚打开面板、题目在最近 100 条内 —— **主路径** |
| ②   | `cloud().fetchQuestionById(qid)` 兜底            | 历史题目、已撤回题目、缓存未命中                 |
| ③   | 都取不到                                           | 显示「未设置标准答案」，正确率留空，**不报错、不显示 0%** |

---

## 4. 回归说明（逐条核对）

### 4.1 云端文件行为变化

| 项                                                                                                                                            | 变化                        | 是否影响既有功能                          |
| -------------------------------------------------------------------------------------------------------------------------------------------- | ------------------------- | --------------------------------- |
| `fetchQuestions` 默认返回字段                                                                                                                      | **不变**（仍无 `answer_index`） | 否。学生端与 2 秒轮询逐字节不变                 |
| `fetchQuestions` 传 `{withAnswer:true}`                                                                                                       | 多返回 `answer_index` 一列     | 仅 `refreshTeacherList` 一处调用，属新增用法 |
| `fetchQuestionById`                                                                                                                          | 新增方法                      | 新增，不影响任何既有路径                      |
| `publishQuestion` / `submitAnswer` / `fetchAnswers` / `withdrawQuestion` / `hideDanmaku` / `sendDanmaku` / `fetchDanmaku` / `poll` / 身份与口令逻辑 | **未改动**                   | 否                                 |
| `CFG`（endpoint / publishableKey / teacherCode / defaultRoom / pollMs）                                                                        | **未改动**                   | 否                                 |
| 三表结构 / DDL / RLS                                                                                                                             | **未改动**（本补丁只改查询字段，不改表）    | 否                                 |

### 4.2 前端调用点核对（`classflow-A4-patched.js`）

| 调用点                  | 行号（补丁后） | 是否带 `withAnswer`      | 理由                   |
| -------------------- | ------- | --------------------- | -------------------- |
| `refreshTeacherList` | 1192    | ✅ `{withAnswer:true}` | 教师端，需要标准答案并缓存        |
| `startLiveSync` 轮询   | 1167    | ❌ 不带                  | 学生端共用路径，**不得**暴露标准答案 |

> ⚠️ 这一点是本补丁最关键的回归风险点：**若误把 `startLiveSync` 的轮询也改成带 `withAnswer`，学生端会拉到标准答案。** 自测第 6 步专门验证这一点。

### 4.3 需要注意的既有行为（本次未改，仅提示）

1. **`publishQuestion` 对非法 `answer_index` 静默置 0**（`classflow-cloud.js:126`）：教师若传入非法值，会被写成 `0`（即 A）。这会让统计显示「标准答案 A」而实际教师未选 A。属既有缺陷，本次 A4 未修改该行；如需修正应单独提 issue。
2. **`fetchAnswers` 无学号**（`classflow-cloud.js:166-175`）：统计与导出**不含学号**，只含 `display_name`（昵称）。CSV 中因此没有学号列——这是有意的，避免昵称/学号关联越权。
3. **单题 500 条上限**（`classflow-cloud.js:173`）：超出部分不在返回内。前端据此提示「已达 500 条上限，统计可能不完整」，**不断言一定被截断**。

---

## 5. 应用步骤

1. 用 `classflow-cloud-A4-patched.js` 覆盖原 `classflow-cloud.js`（路径与原文件相同）。
2. 用 `classflow-A4-patched.js` 覆盖原 `classflow.js`。
3. 把 `A4-style.css-追加片段.css` 的内容追加到 `style.css` 末尾的 ClassFlow 段内。
4. 执行 `node --check classflow-cloud-A4-patched.js` 与 `node --check classflow-A4-patched.js`。
5. 按浏览器自测步骤验证（见 `A4-交付说明.md` §5）。
