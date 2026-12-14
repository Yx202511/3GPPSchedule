# 3GPP Meeting Schedule（GitHub Pages + GitHub Actions 自动同步版）

独立公开的 3GPP 会议日程站点：由 **GitHub Actions** 定时直连 **3GPP 官方 HTTP FTP** 自动抓取最新版本号的 Online / Offline 日程表（支持 `.docx` / `.xlsx` / `.xlsm` / `.csv` / `.zip`），解析并增量比对变动后生成静态 JSON，通过 **GitHub Pages** 提供固定公网链接，同事用电脑或手机 5G 随时直达，无需局域网、不依赖你电脑开机。

## 核心特性

- **定时直连 3GPP FTP**：会议周（周一至周五）每 30 分钟自动检测新版，周末每 6 小时检查一次；无实质变化不提交，不污染 Git 记录。
- **双模式自动追踪**：可在 `config/meetings.json` 指定具体会议 URL 列表，也可开启 `auto_latest: true` 自动发现工作组最新届次目录（如 `TSGR2_137`）。
- **Online + Offline 自动合并**：同一目录下若同时存在主日程和 Offline 日程，自动分别挑选最高版本号（如 `v08`、`r03`）合并展示。
- **变更追踪与防丢星标**：新版变动自动标出 `🆕 新增`、`🔄 已变动（含原时间/会场）`、`❌ 已取消`；同事的 `⭐ 关注`、`个人备注`、撞车提醒和 `.ics` 日历导出全部存在各自浏览器本地 `localStorage`，零隐私泄露。

## 5 分钟上线步骤

1. **创建公开仓库**：在 GitHub 新建一个 **Public** 仓库（例如 `3GPPSchedule`），将本压缩包解压后的全部文件（含隐藏目录 `.github/`）上传到 `main` 分支根目录。
2. **开启 GitHub Pages**：
   - 进入仓库 `Settings` → 左侧 `Pages`
   - `Build and deployment` → `Source` 选 **`Deploy from a branch`**
   - `Branch` 选 **`main`** 和 **`/ (root)`**，点 **Save**
   - 等待约 1 分钟，页面上方会出现固定网址：`https://<你的用户名>.github.io/3GPPSchedule/`
3. **确认 Actions 写入权限**：
   - 进入仓库 `Settings` → `Actions` → `General`
   - 拉到最下方 `Workflow permissions`，勾选 **`Read and write permissions`** 并保存。
4. **配置要追踪的会议**：
   - 编辑 `config/meetings.json`，填入当前会议编号、`start_date` 和 3GPP FTP 目录 URL（或开启 `auto_latest`）。
   - 进入仓库 `Actions` → `Auto Sync 3GPP Schedule` → 点 **`Run workflow`** 即可立即测试首次同步。

## 常见问题

- **为什么需要填 `start_date`？** 很多 3GPP 日程表只写 `Mon / Tue / Wed` 而不写年月日；填好 `start_date` 后脚本会自动推算精确 `YYYY-MM-DD`，方便同事一键导出 `.ics` 导入 Outlook / 手机日历。
- **想临时拉一场未写进配置的会议？** 直接在 GitHub `Actions` → `Run workflow` 弹窗里填入 `meeting_code`、`remote_url` 和 `start_date`，无需改配置文件即可单次同步。
- **可以同时和本地 Hub 配合吗？** 可以。`sync_3gpp_schedule.py` 更新 `data/manifest.json` 时会自动保留其他已存在的 `data/*.json` 文件，不会覆盖你手动提交或由 Hub 推送的截图解析日程。
