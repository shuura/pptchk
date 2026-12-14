# PPT 校对助手同步服务

本目录是 Awesome Deploy v2 的部署根目录。服务用 Python 3.12 标准库，启动时读取清单，更新后需重新部署。容器以 UID 65532 运行，端口 8080，持久卷 /data 需可写。DATA_DIR 可覆盖该目录，状态文件为 clients_status.json。仅运行一个写入实例。

## 首次上线

在 ppt_checker 目录使用 PowerShell。复用已有仓库 `https://github.com/shuura/pptchk.git`（已绑定子域 `pptchk`），只提交本服务需要的文件。

```powershell
python -B sync_server/sync_from_checker.py
if ($LASTEXITCODE) { throw '发布检查失败' }
```

然后把 `sync_server/` 下的 `awesome.yaml`、`Dockerfile`、`server.py`、`README.md`、`manifest.json`、`payload/` 推送到 `https://github.com/shuura/pptchk.git` 的 `main` 分支（覆盖旧 Velopack `updates/` 目录后），进入 Awesome Deploy v2 已有应用 `pptchk` 点一次**「重新部署」**（不要走「新建应用」向导）。

配置平台密钥 DASHBOARD_TOKEN 可限制看板与 /clients，使用 Authorization: Bearer 请求头访问。未配置时这两个接口公开机器名、用户名、版本和状态，外网部署前建议设好密钥并在网关限制 /report 频率。上报为客户端自报，不能作为可信身份。清单及业务源码可公开下载，请确认分发范围。使用 HTTPS，限制仓库及部署写权限，客户端信任该域名发布的代码，SHA-256 用于一致性校验。

```powershell
$base = 'https://pptchk.awesome.guanghexinzhi.cn'
Invoke-RestMethod "$base/healthz"
(Invoke-RestMethod "$base/manifest.json").version
Invoke-RestMethod "$base/clients" -Headers @{Authorization="Bearer $env:DASHBOARD_TOKEN"}
```

务必在发安装包前确认子域已归自己控制，且线上版本等于本地 manifest.json。若平台分配了不同域名，先改上级目录 sync_config.json 的 urls，再重建安装包并重新推送。服务器支持 GET /files/<清单相对路径>、POST /report、GET /（HTML）、GET /clients（JSON）。本地测试只允许回环 HTTP。

## 日常发布

本地维护的 sync_from_checker.py 需在完整源码树下运行。新增业务模块要加入 MODULES。清单版本默认由基础版本和内容摘要构成。总大小按十进制计算，达到 10,000,000 字节即拒绝。只统计部署文件，排除 .git。更改 VBA 时先重建 PPAM。旧的 lan_updates.py 与 PyInstaller 构建物均不进入发布包。

```powershell
# 仅在按钮或宏变化时需要下一行
powershell -NoProfile -ExecutionPolicy Bypass -File ppam/build_ppam.ps1
python -B sync_server/sync_from_checker.py
if ($LASTEXITCODE) { throw '发布检查失败' }
git -C sync_server add -A -- payload manifest.json server.py awesome.yaml Dockerfile README.md
git -C sync_server commit -m "Update PPTChecker"
git -C sync_server push
```

域名迁移时，先部署新站，再在旧站发布带 --migrate https://新域名 的清单。现有客户端会优先访问新域名，保留上一次成功的地址作为回退。新增依赖需要升级底座时，用 --minimum 版本号 --download https://下载页 生成清单，同时配套发布完整安装包。每次发布要保留仍适用的选项。build.ps1 会重新生成默认清单，如需自定义参数请在打包后再执行发布命令。

## 构建与隔离测试

Windows x64，.buildenv 使用完整 CPython 3.11 x64 创建，包含 packaging/build-requirements.txt 中的业务依赖和 pywin32。基础 Python 的 Lib/site-packages 还需 python-pptx 1.0.2、XlsxWriter 3.3.1 和 typing_extensions 4.16.0。需要 Windows PowerShell 和 .NET Framework 4.x 编译器。离线 PPAM 构建使用 ppam/template.ppam 单模块模板，原生 VBA 源码按 GBK 编码，首次打开由 Office 编译。无需启动 Office。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File packaging/build.ps1
python -B -X utf8 tests/portable_smoke.py
```

测试只调用 /extract-test，不安装、不写实际启动目录。已安装的客户端在打开界面后后台检查，登录时由启动目录 VBS 启动常驻检查，每 30 分钟一次。手动运行 runtime\python.exe app\cloud_sync.py --once 即可单次检查。更新记录在 app\.sync_state.json。文件占用时保持原版本，下次重试。已运行的界面请关闭后重开。底座不足时需要完整安装包。
