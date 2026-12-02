# PPT 校对助手更新源

Velopack 更新包静态托管，供桌面客户端后台自动检查更新。

- 访问地址：`https://pptchk.awesome.guanghexinzhi.cn/`
- GitHub 仓库：`https://github.com/shuura/pptchk`
- 部署名称：`pptchk`（与 `awesome.yaml` 的 `app.subdomain` 一致）

## 文件说明

| 文件 | 作用 |
|---|---|
| `awesome.yaml` | 部署清单（schemaVersion 2，subdomain `pptchk`） |
| `Dockerfile` / `server.py` | 静态文件服务，对外提供清单与 nupkg |
| `updates/releases.win.json` | Velopack 更新清单 |
| `updates/RELEASES` | 兼容旧版 Squirrel 客户端 |
| `updates/PPTChecker-<版本>-full.nupkg` | 当前唯一发布的更新包 |

## 以后怎么发版

平台按 commit 做构建快照，**不会自动跟随 GitHub 的 push**。所以每次发版固定两步：

### 1. 跑一条命令（本机）

```bash
./publish-update.sh <新版本号> <PyInstaller 输出目录>
```

例如：

```bash
./publish-update.sh 2026.12.0201 \
  "C:/Users/Administrator/Documents/ChatGPT/ppt初步校对/output/<构建目录>/dist/PPTChecker"
```

脚本会自动：生成 nupkg 与更新清单 → 同步进 `updates/` → 清掉旧包 → `git push` 到 `main`。

注意：
- 新版本号必须严格大于当前已发布版本（脚本会校验），格式 `YYYY.MM.DDNN`。
- `vpk` 会把 `0201` 规范化为 `201`，这是 semver 的正常行为，不影响更新。
- 更新源地址写死在客户端 exe 里，**除非要换托管平台，否则不用改**。

### 2. 在平台点一次「重新部署」

进入已有应用（**不要走「新建应用」向导**，项目名 `pptchk` 已存在），触发一次重新部署，平台会拉取最新 `main` 重新构建。

重新部署完成后，用户下次启动客户端就会自动检查、下载并更新，无需任何人工干预。

## 验证方式

部署后可直接检查：

```bash
curl -s https://pptchk.awesome.guanghexinzhi.cn/releases.win.json
```

返回的 `Version` 应与刚发布的版本一致。`releases.win.json` 中的 SHA1 应与 nupkg 实际哈希一致。

## 备注

- 平台证书由平台托管，系统信任，Windows 客户端可正常 HTTPS 拉取。
- 旧服务器 `60.205.232.155` 的 `/ppt-updates/*` 已配置 302 到本域名，证书每 6 小时自动续期。老用户经旧地址也能无感升级。
- 不要删除旧服务器上的 nginx 备份（`.bak-20261202`），需要回滚时使用。
