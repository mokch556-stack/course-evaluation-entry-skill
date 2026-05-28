---
name: course_evaluation_entry
description: "当用户需要将听课评价录入教学质量保障系统时使用。包括：读取教案→生成听课评价记录→填写7项评分→提交系统→产出Word+飞书文档。触发词：听课评价、录入系统、教学质量保障。"
metadata:
  version: "1.0.0"
  author: "小千"
  release_date: "2026-05-28"
  qwenpaw:
    emoji: "📋"
---

# 听课评价录入技能

## 什么时候用

当用户需要：
- 根据教案写听课评价记录
- 登录教学质量保障系统录入评分
- 产出 Word 文档 + 飞书文档归档

**不要用**：用户只需要写评价不需要录入系统时（这种情况直接用文档技能即可）。

## 配置方式

### 方式 A：本地预配置（芳姐专用）

文件 `config.json` 已预填齐齐哈尔工程学院的信息，直接使用：

| 配置项 | 值 |
|--------|------|
| CAS 地址 | `http://tysf.qqhrit.com:20261/cas/login` |
| 门户地址 | `http://mhpt.qqhrit.com:20264/personal-center` |
| 系统地址 | `http://219.147.198.120:50580/dashboard` |
| 账号 | 2024168 |
| Cookie 路径 | `E:\qwenpaw生成\login_cookies.json` |
| 产出目录 | `E:\qwenpaw生成` |
| 指南路径 | `E:\qwenpaw生成\听课评价\说明书\听课评价_通用操作说明书_v4.2.md` |
| 飞书文档ID | `CGgSdxK6houTaWxMykccfxMQnDg` |

**无需输入密码**，首次已导出 cookie，自动复用。

### 方式 B：GitHub 分享版（其他用户）

复制 `config_template.json` → `config.json`，填写：
1. 学校 CAS 门户地址
2. 账号
3. 产出目录
4. 首次运行选择 `manual` 模式手动登录导 cookie

## 前置条件检查

操作前必须确认：

| # | 检查项 | 验证方式 |
|---|--------|---------|
| 1 | config.json 存在 | 读文件 |
| 2 | Cookie 文件存在（或可手动登录） | 检查路径 |
| 3 | 教案文件路径已知 | 用户提供或从对话提取 |
| 4 | 教师名/课程名/班级/周次已知 | 用户提供 |
| 5 | lark-cli 可用（飞书文档用） | `where lark-cli` |

## 核心工作流

### 步骤 1：接收任务参数

从用户对话中提取：
- 教师名（必填）
- 课程名（必填）
- 班级（必填）
- 周次（必填）
- 教案文件路径（必填）
- 评分区间参考（可选，默认 85~90）

### 步骤 2：读 config.json

```python
import json
with open("skills/library/course_evaluation_entry/config.json") as f:
    cfg = json.load(f)
```

所有路径、地址、凭证从此文件读取。

### 步骤 3：执行三阶段流程

参考 `听课评价_通用操作说明书_v4.2.md` 执行完整流程。

#### 阶段 A：预填（网页操作前）

1. **读教案**（`python-docx` → 如果 .doc 先用 win32com 转）
2. **7 项评分分析**：对照评价表逐项从教案提取依据，给分 + 理由
3. **写综合评价**：三段式（优点/缺点/措施），≤200 字
4. **生成 Word 文档**：`E:\qwenpaw生成\听课评价_{教师}_{课程}_第{周次}周.docx`，时间地点留空
5. **同步飞书文档**：`lark-cli docs +update` 追加记录

#### 阶段 B：网页操作

1. **加载 Cookie**：`cookies_set` 注入 `login_cookies.json`
2. **访问 CAS SSO 入口**：自动跳转用户门户
3. **点击「教学质量保障系统」** → SSO 跳转
4. **进入听课评价 → 搜索教师**（见指南 §3.1 分两种情况）
5. **勾选班级 → 添加已选课程 → 点评价**
6. **选周次/时间 → JS注入填评分 → 写综合评价 → 提交反馈**
7. **记录上课时间、地点、提交状态**

关键验证（无截图，全代码）：
```javascript
// 验证登录
window.location.href.includes('50580') || window.location.href.includes('personal-center')

// 验证提交成功
document.body.innerText.includes('已提交') && document.body.innerText.includes('分')
```

#### 阶段 C：补全

1. **更新 Word 文档**：替换"待网页获取"为实际时间地点
2. **更新飞书文档**：追加补全后的记录

### 步骤 4：一次性回报

回报内容包括：
- ✅/❌ 提交状态
- Word 文件路径
- 飞书文档已更新
- 任务概况表（教师/课程/班级/周次/得分）

## 验证码处理（仅首次手动登录时需要）

本技能使用 Cookie 自动登录，正常情况下**不需要验证码**。

仅在 cookie 过期需要重新登录时，才需要处理验证码：
1. ddddocr 下载验证码图片字节流（不截图！本环境无视觉模型）
2. 去掉 OCR 误读的尾部 `=2` → `eval()` 计算结果
3. 试错 ≤ 3 次
4. 读不出 → 打开 headed 浏览器向用户求助

## 评分控制

| 教案质量 | 建议总分 |
|---------|:--------:|
| 优秀（设计精良、思政自然、互动充分） | 90~95 |
| 中等（结构完整、有思政点、方法得当） | 85~89 |
| 需改进（缺环节、思政生硬、方法单一） | 75~84 |

扣分必须有教学依据，不随意扣。好教案要敢给高分。

## 避坑速查

| 坑 | 解决方法 |
|----|---------|
| Cookie 过期 | 回报用户，打开 headed 浏览器手动登录一次 |
| 评分输入框只读 | 用 JS nativeInputValueSetter，不要用 type |
| Element UI checkbox 点不到 | 用 JS `input[type="checkbox"].click()` |
| 搜索教师无结果 | 检查教师名、学期筛选；换班级查 |
| 数据对不上 | 派回去查全（其他班级/星期），不准自己下结论 |
| 飞书更新失败 | 检查 lark-cli 配置，用 `--markdown -` stdin 模式 |

## 安全规则

| # | 规则 |
|---|------|
| 1 | 密码不写死在代码里，仅存 config.json（芳姐本地已预配） |
| 2 | 远端的 config_template.json 密码字段留空 |
| 3 | Cookie 仅本地使用，不传输不上传 |
| 4 | 任何系统登录试错 ≤ 3 次，超过立刻停 |

## 输出文件

| 文件 | 路径格式 |
|------|---------|
| Word 评价文档 | `{output_dir}\听课评价_{教师}_{课程}_第{周次}周.docx` |
| 执法仪日志 | `{output_dir}\执法仪_{教师}_{周次}.md`（可选） |
| Cookie 文件 | `{auth.cookie_path}`（已有） |
