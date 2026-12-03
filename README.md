# 豆派小数教研工具包（奥数讲次教研产品 Skill）

> 技能内部名：`math-lesson-plan-template`｜仓库：`doupai-xiaoshu-jiaoyan-toolkit`
> GitHub：https://github.com/Dorris-Dai/doupai-xiaoshu-jiaoyan-toolkit ｜ Gitee（国内推荐）：https://gitee.com/dorrisdai/doupai-xiaoshu-jiaoyan-toolkit

豆派素养中心教研口径的可迁移版本：一句话交给 AI 助手，就能按本中心体例产出一讲成套备课材料——讲义、任务单、练习单、参考答案、实操教案、逐字稿、互动课件、模式评估，并附一份讲次图谱标注。

- 版本：2.1.0（见 `VERSION`）
- 适用范围：小学三至六年级奥数／素养课，含夯基、敏思、创新三种班型
- 不局限于赛课：按 120 分钟全课程设计，赛课版从这套里摘页，不另做一套

## 一、安装到哪

Skill 的加载目录按运行环境不同：

| 环境 | 安装路径 |
|---|---|
| macOS（豆包本地客户端） | `~/Library/Application Support/Doubao/Default/.doubao/agent_mode/workspace/.user_skills/math-lesson-plan-template/` |
| Linux 云主机 | `~/.doubao/agent_mode/workspace/.user_skills/math-lesson-plan-template/` |
| Windows | `%LOCALAPPDATA%\Doubao\Default\.doubao\agent_mode\workspace\.user_skills\math-lesson-plan-template\` |

装好后目录里应当直接看到 `SKILL.md`、`references/`、`scripts/`，不要多套一层文件夹。

### 方式一：脚本安装（推荐）

```bash
git clone https://github.com/<你的组织>/math-lesson-plan-template.git
cd math-lesson-plan-template
bash install.sh
```

`install.sh` 会先备份已有同名目录（加时间戳后缀），再整目录复制过去；换机器时可直接重复执行。

### 方式二：手动安装

下载本仓库 zip → 解压 → 把整个文件夹放进上表对应路径，确认 `SKILL.md` 在第一层。

## 二、怎么用

装好后，用自然语言直接下达任务，例如：

- “按我们的体例，把这一讲做成八件套：源教程在附件里，创新班，五上。”
- “这一讲改夯基班，例题贴课本，快问只留一轮。”
- “任务单只出两页，热身别让孩子硬数，先把能枚举的做完。”
- “逐字稿要问题链版，每问三支应答，附一张导图。”

Skill 会自动按下列骨架产出：一讲八件的分工与边界、四落点主线（摸得着 → 说清一步 → 推得动 → 换个壳）、三种输入定规格（应试目标／知识范围／班型分层）、九个知识模块的教法差异、六条系统性要求（同序／同数／同号／同语／同图／同校）、三道闸门（设计关／语言关／一致关）、题库五段坐标与题型码。

## 二-b、运行依赖

```bash
pip install python-pptx    # 课件复刻 pptx、PPTX 自检与加按钮需要
```

其余脚本只用 Python 标准库；`omath.py` 等几何脚本如需 word 相关库请按报错提示安装。

## 三、怎么更新

教师端只做拉取，不做改动；口径改动由教研组统一提交。

```bash
cd math-lesson-plan-template
git pull
bash install.sh          # 覆盖安装，旧版自动备份
```

- 若只想看有没有新版：`git fetch && git log --oneline HEAD..origin/main`
- 版本号写在 `VERSION`，每次口径变更同步更新 `CHANGELOG.md`
- 国内平台（Gitee／CNB／GitCode）与本仓库同源，`.github/workflows/sync-domestic.yml` 已配好自动镜像；教师任选一处拉取即可

## 四、目录说明

| 路径 | 内容 |
|---|---|
| `SKILL.md` | 主文件。体例、八件产物、任务单六节、逐字稿两版、课件十页、语言审稿、产品纲要与模块教法 |
| `references/question-type-tags.md` | 唯一词表：132 知识点、153 题型、五段坐标、第 1 讲落地表 |
| `references/knowledge-points-v1.csv`、`tags-v1.csv` | 机器可读快照，可直接导入题库系统 |
| `references/knowledge-tree-handover.md` | 考点树交接格式与接入办法 |
| `references/product-set.md` | 四件套命名的旧版规格（以 `SKILL.md` 为准） |
| `references/application-model.md`、`number-theory-model.md`、`geometry-model.md`、`other-modules.md` | 分模块教法底稿：应用题、数论、几何、其他模块 |
| `references/delivery-spec.md` | **交付硬规**：八件套、命名、题号、课时、配图、单文件课件、目录洁净、自检 12 项 |
| `references/innovation-playbook.md` | 14 种进阶写法（开场／设数／闭环／反例／代价对比／三支应答等），附模块取用表 |
| `references/deck-spec.md`、`deck-themes.md` | HTML 互动课件的字段规范与五套背景主题 |
| `references/animation-spec.md` | 动态演示参数规范（相遇／追及／上下山） |
| `references/full-course-template.json` | 120 分钟全课程课件页序模板 |
| `assets/animation-engine.html` | 离线单文件动画引擎（题目参数烧进去即出成品） |
| `assets/deck-themes.html` | 五套主题样张 |
| `scripts/deck_build.py`、`ppt_check.py` | HTML 课件复刻成 16:9 可编辑 pptx，并自检 |
| `scripts/build_anim.py`、`link_ppt.py` | 生成单文件动画，并把「▶ 动画演示」按钮接进 PPTX |
| `scripts/pack_audit.py` | 讲次材料包批量机检（配 math-lesson-review） |
| `scripts/omath.py` | 题目与答案的通用计算／校验小工具 |
| `scripts/gen_geometry_lesson.py`、`draw_geo_figs.py` | 几何讲次生成与作图脚本 |

## 五、口径要点（速查）

- 一讲八件（讲义·任务卡·练习单·答案·录入版·教案·逐字稿·课件），一件只干一件事；学生件不印口号，教师件不出现“照念即可”。
- 四落点不可换序：摸得着 → 说清一步 → 推得动 → 换个壳。
- 任务单次序是硬规则：热身只放可枚举的 → 找关系（示例起手）→ 用关系一次推完；顺序一改，讲义、任务单、教案、逐字稿同批改。
- 语言审稿六条：命令句、绝对化、元话语、角色不统一、评价性口语、图示标签超长，命中即改。
- 术语归属：名字由学生先说出来，教师其后补正式叫法；外部叫法不进本讲术语表。
- 图谱：一题一主码，换外壳不换码，讲次只写名称不写序号，码冻结后只追加。

## 六、注意

- 本仓库为教研内部资料，版权归豆派素养中心；对外分享前请替换 `NOTICE.md` 中的授权条款。
- `references/` 中的词表与飞书「豆派奥数·题型标签总表 v1」同源，冲突以飞书总表为准。
- 仓库里不放具体讲次的成品文件（那是各讲归档件的事），只放方法与词表，避免讲次迭代时反复冲突。

## 七、仓库与更新

两个平台内容自动同步，教师从哪个平台拉都一样：

- **GitHub（主仓库）**：https://github.com/Dorris-Dai/doupai-xiaoshu-jiaoyan-toolkit
- **Gitee（国内，免代理）**：https://gitee.com/dorrisdai/doupai-xiaoshu-jiaoyan-toolkit

每次向 GitHub `main` 分支 push，`.github/workflows/sync-domestic.yml` 会把分支与标签整份镜像到 Gitee（已配置好 Secrets）。

**教师端更新只做两件事**：

```bash
git pull
bash install.sh
```

首次获取（Gitee，国内免代理）：

```bash
git clone https://gitee.com/dorrisdai/doupai-xiaoshu-jiaoyan-toolkit.git
cd doupai-xiaoshu-jiaoyan-toolkit
bash install.sh
```
