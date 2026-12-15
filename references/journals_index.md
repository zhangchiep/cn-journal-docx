# 中文期刊格式标准总台账（Journals Registry & Backup Log）

> 每次执行 `cn-journal-docx` 工作流第一步前，先读取本台账，向用户列出已入库的全部期刊预设供选择；新增或修订任何期刊格式标准时，同步更新本表并在 `references/backups/` 留存历史备份。

---

## 一、已入库期刊总表

| 序号 | 期刊/模板名称 | 规范文件 | Zotero CSL ID | 拆解来源 | 最近更新 | 核心版式速览 |
| :---: | :--- | :--- | :--- | :--- | :---: | :--- |
| 1 | **《金融研究》** | [journal_jinrongyanjiu.md](./journals/journal_jinrongyanjiu.md) | `https://zotero-chinese.com/styles/金融研究` | 《金融研究》实证论文规范范文拆解 | 2026-12-10 | A4，上/下 2.54 cm、左 3.47 cm/右 3.48 cm（版心 14.05 cm / 7965 twips），无页眉页码；正标题黑体 20 pt 居中、副标题仿宋 14 pt 居中；三级自动编号 `一、`→`（一）`→`1. `；正文宋体 12 pt 固定 20 pt；圈码脚注每页重排；TNR 12 pt 原生 OMML；三线表；著者—出版年制，8 pt 参考文献固定 14 pt、348 twips 统一悬挂缩进 |
| 2 | **《现代金融研究》** | [journal_xiandaijinrongyanjiu.md](./journals/journal_xiandaijinrongyanjiu.md) | `https://zotero-chinese.com/styles/现代金融研究` | 投稿须知（`http://xdjr.ndhx.net/buy/`）+ Zotero 中文 `现代金融研究.csl` | 2026-12-14 | A4，上/下 2.54 cm、左/右 3.17 cm（版心 14.66 cm / 8312 twips），无页眉页码；首页单设 13 项作者信息页、第 2 页起严格匿名；正标题黑体 18 pt、副标题仿宋 14 pt；附中图分类号与文献标识码；**引言不排序号**，后接四级自动编号 `一、`→`（一）`→`1. `→`（1）`；正文宋体五号 10.5 pt 固定 18 pt；小五 9 pt 圈码脚注每页重排；三线表与图序题空 1 字；著者—出版年制（中文双作者用顿号`、`），9 pt 参考文献无序号悬挂缩进 360 twips |

---

## 二、新期刊扩展命名约定

- 正式预设路径：`references/journals/journal_<期刊拼音或英文简写>.md`
  - 示例：`journal_jingjiyanjiu.md`（《经济研究》）、`journal_guanlishijie.md`（《管理世界》）、`journal_zhongguogongyejingji.md`（《中国工业经济》）、`journal_caimaojingji.md`（《财贸经济》）、`journal_jingjixuejikan.md`（《经济学(季刊)》）
- 历史备份路径：
  - 首次入库基线备份：`references/backups/journal_<slug>_YYYYMMDD.md`
  - 后续每次修订前旧版备份：`references/backups/journal_<slug>_YYYYMMDD_HHMMSS.md`

---

## 三、变更与备份日志（Changelog）

| 时间 | 操作 | 期刊/模板 | 规范文件 | 备份文件 | 说明 |
| :--- | :---: | :--- | :--- | :--- | :--- |
| 2026-12-10 | 新增基线 | 《金融研究》 | `references/journals/journal_jinrongyanjiu.md` | `references/backups/journal_jinrongyanjiu_20261210.md` | 依据《金融研究》实证论文规范范文格式拆解建立首批标准，采纳第 9 节全部统一修正口径（图题统一黑体、文献悬挂缩进统一 348 twips、表宽严控 ≤ 7965 twips、公式行距统一） |
| 2026-12-14 | 新增基线 | 《现代金融研究》 | `references/journals/journal_xiandaijinrongyanjiu.md` | `references/backups/journal_xiandaijinrongyanjiu_20261214.md` | 依据投稿须知（`http://xdjr.ndhx.net/buy/`）与 Zotero 中文 `现代金融研究.csl` 建立标准：明确“版式按投稿须知、引文与参考文献按 CSL”仲裁口径，支持独立作者信息首页、引言不排序号与章号联动、宋体五号正文与小五脚注每页重排、序号与图表题空 1 字及无序号悬挂缩进活引用参考文献 |
