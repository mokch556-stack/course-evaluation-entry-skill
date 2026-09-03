# 听课评价录入 — QwenPaw 技能包（course-evaluation-entry-skill）v1.0.0

> 让 AI agent 帮你自动完成：读教案 → 写评价 → 登录教务系统 → 填评分 → 提交 → 出 Word 文档

## 一句话说明

**这是一个给 AI agent 看的说明书**。你不需要写代码，只要把技能包放进 QwenPaw，然后对你的 agent 说一句：
> "帮我做xxx老师《xxx（课程）》第x周xxx班的听课评价录入，教案在 D:\教案.docx"

agent 就会自己干完所有事情。

---

## 需要几个 agent？

**1 个就够了。**

不需要建「提示词设计师」「网页操作员」「审计官」那一套。那个是 TrinityFlow 多人协作模式，这个技能包是**单兵作战模式**——你的 default agent 一个人就能搞定全部：

```
你 → 说一句话 → default agent 
                  ├─ 读教案（python-docx）
                  ├─ 分析评分（7项对照标准）
                  ├─ 生成Word文档
                  ├─ 打开浏览器登录系统
                  ├─ 搜索教师、填评分、提交
                  └─ 补全文档 → 完工
```

一个 agent，一条指令，全自动。

---

## 前置条件

| 你需要什么 | 说明 | 必须？ |
|-----------|------|:-----:|
| QwenPaw >= 2.0 | AI agent 运行平台 | ✅ |
| Python 3.8+ | 读教案、OCR 验证码 | ✅ |
| Chromium 浏览器 | agent 用来操作教务系统网页 | ✅ |
| 教务系统账号 | 你的学校登录账号 | ✅ |
| lark-cli（可选） | 如果要用飞书文档 | ❌ |

### 一键安装依赖

```bash
pip install python-docx requests ddddocr Pillow pywin32
# 如果要用飞书文档：
npm install -g lark-cli
```

---

## 快速开始（5 分钟）

### 第 1 步：下载技能包

```bash
git clone https://github.com/你的用户名/course-evaluation-entry-skill
```

或者直接下载 ZIP 解压。

### 第 2 步：放到 QwenPaw 的技能目录

把整个文件夹复制到：

```
你的QwenPaw工作目录/skills/library/course_evaluation_entry/
```

### 第 3 步：配置你的学校信息

复制 `config_template.json` → 改名 `config.json`，填入你的信息：

```json
{
  "institution": {
    "name": "你的学校",
    "cas_url": "http://你的学校CAS地址/cas/login",
    "portal_url": "http://你的学校门户地址/personal-center",
    "system_url": "http://教学质量保障系统地址/dashboard"
  },
  "auth": {
    "username": "你的工号/学号",
    "password": "",
    "cookie_path": "config/login_cookies.json"
  }
}
```

> ⚠️ `password` 留空。首次运行会让你手动登录一次，自动导出 cookie。之后永不再问密码。

### 第 4 步：首次运行 — 导出 cookie

在你的 QwenPaw 对话中告诉 agent：

```
启用 course_evaluation_entry 技能，首次运行需要手动登录
```

agent 会打开浏览器，你手动登录一次（输账号+验证码），之后 cookie 自动保存，以后再也不用登录了。

### 第 5 步：正式使用

以后每次只需要说：

```
做听课评价录入 教师=xxx 课程=xxx（课程名） 班级=xxx 
周次=第x周 教案=D:\xxx教案.docx
```

agent 就会全部自动完成。

---

## 技能包文件说明

```
course_evaluation_entry/
├── SKILL.md                    ← agent 读这个才知道怎么做（核心）
├── config.json                 ← 你的配置（学校/账号/路径）
├── config_template.json        ← 配置模板（给别人参考用）
├── README.md                   ← 你现在看的这个
├── skill.json                  ← 元数据
├── templates/
│   └── 操作说明书_v4.2.md      ← 详细操作手册（agent 参考用）
├── examples/
│   └── example_config.json     ← 配置示例
└── versions/
    └── CHANGELOG.md            ← 版本历史
```

**你只需要改 `config.json`，其他文件不用动。**

---

## 技能怎么工作的（给好奇的人）

| 步骤 | agent 做什么 | 技术手段 |
|:----:|------------|---------|
| 1 | 读你的 config.json | 加载配置 |
| 2 | 读教案文件 | python-docx（.doc 先用 win32com 转） |
| 3 | 分析 7 项评分 | 对照评价标准表，从教案提取依据 |
| 4 | 生成 Word 文档 | python-docx 创建 .docx |
| 5 | 打开浏览器 | browser_use headed 模式 |
| 6 | 加载 cookie 自动登录 | cookies_set → SSO 跳转 |
| 7 | 搜索教师 → 选课 | 网页操作 |
| 8 | 填评分（JS 注入） | nativeInputValueSetter |
| 9 | 提交 | 点击「提交反馈」 |
| 10 | 验证提交结果 | 读页面文本（不截图） |
| 11 | 补全 Word 文档 | 替换占位符为实际时间地点 |
| 12 | 通知你完成 | 汇报文件路径和结果 |

---

## 常见问题

### Q：一定要用 QwenPaw 吗？
是的。这个技能包是 QwenPaw 的 skill 格式，需要 QwenPaw 来解析和执行。如果其他 AI agent 平台也支持 skill 机制，理论上可以移植。

### Q：我要建好几个 agent 吗？
**不用。** 1 个 default agent 就够了。TrinityFlow 多 agent 模式是进阶用法，可以不用。

### Q：验证码怎么办？
只有**第一次**需要你手动输一次验证码（自动导 cookie 后永不再用）。如果 cookie 过期了，agent 会自动打开浏览器向你求助。

### Q：我的学校和这个配置不一样怎么办？
只需要改 `config.json` 里的地址和账号。流程是通用的（CAS 认证 → SSO 跳转 → 系统操作），大部分高校的教务系统都类似。

### Q：没有飞书怎么办？
飞书文档是可选的。`config.json` 里 `feishu.enabled` 设为 `false` 就行，不影响核心功能。

---

## 安全

- 密码不保存在任何文件里（首次登录后自动导出 cookie）
- Cookie 仅保存在你本地，不传输不上传
- agent 所有操作都在你的电脑上完成，不经过第三方服务器

---

## 许可证

MIT — 随便用，随便改，随便分享。
