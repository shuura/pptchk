# PPT 校对助手云端更新

服务地址为 https://pptchk2.awesome.guanghexinzhi.cn 。以下 PowerShell 命令都从本机 `ppt_checker` 目录运行。服务端使用 Python 3.12 标准库。两个本地工具 `sync_from_checker.py`、`publish.py` 和密钥均不进部署仓库，请在完整开发目录保留它们。

## 首次上线

1. 由仓库维护者将 `sync_server/` 的部署文件同步到 [shuura/pptchk](https://github.com/shuura/pptchk.git) 的 `main` 分支根目录。先确认该分支已有新版 server.py、awesome.yaml、Dockerfile、.gitattributes、manifest.json 和 payload/。保留 payload 原始字节，避免换行转换造成哈希不符。
2. 在 Awesome Deploy v2 **新建应用** `pptchk2`，绑定 `https://github.com/shuura/pptchk.git`，选择 `main`，子域填 `pptchk2`。按 awesome.yaml 启动单实例，端口 8080，给 UID 65532 挂载可写的 50 MiB 持久卷 `/data`，镜像目录为 `/app`。旧项目可以保留。
3. 创建时在平台设置强随机密钥 `PUBLISH_TOKEN`。建议另设独立的 `DASHBOARD_TOKEN`，否则看板和 /clients 公开机器名、用户名等信息。不要把密钥写进 YAML、仓库或安装包。未设发布密钥时发布与回滚均返回 503，密钥错误返回 401。
4. 本机将相同的发布密钥保存到环境变量 `PPTCHK_PUBLISH_TOKEN` 或仅本人可读的 UTF-8 文件 `sync_server/.publish_token`。工具依次尝试 `--token`、`PPTCHK_PUBLISH_TOKEN`、`PUBLISH_TOKEN`、该文件。命令行参数可能留在历史中。
5. 运行以下命令，确认域名归属、服务可达、首次来源为 bundled，版本与本地一致，再分发安装包。

```powershell
Invoke-RestMethod 'https://pptchk2.awesome.guanghexinzhi.cn/healthz'
python -B sync_server/publish.py --status
(Get-Content -Raw -Encoding UTF8 sync_server/manifest.json | ConvertFrom-Json).version
```

已安装的旧客户端会继续使用原地址。若旧站无法发布迁移清单，请用新版安装包覆盖升级。只改新站不会改变旧客户端的请求地址。

## 日常发版与回滚

业务代码和模板更新无需进入平台，也无需重新部署。按需单独执行下列命令。

```powershell
# 检查语法、JSON、体积，生成清单和 payload，上传并比对线上清单
python -B sync_server/publish.py
# 查询当前来源、版本、历史和用量
python -B sync_server/publish.py --status
# 切回上一份保留的热发布
python -B sync_server/publish.py --rollback
# 或按 --status 列出的完整版本号指定目标
python -B sync_server/publish.py --rollback <版本号>
```

首次上线后可先运行一次 `python -B sync_server/publish.py --skip-sync`，将已核验的镜像清单和文件作为首个可回滚基线。只有一个热发布时默认回滚返回 404。此参数直接使用本地现有产物。若原始镜像文件未保存到历史，不能按版本号回滚到镜像。

- 修改 VBA 后先执行 `powershell -NoProfile -ExecutionPolicy Bypass -File ppam/build_ppam.ps1`。新增 Python 模块须加入 sync_from_checker.py 的 MODULES。
- 需要新运行环境时附加 `--minimum 版本号 --download HTTPS下载页`。迁移时在原服务发布时附加 `--migrate 新HTTPS地址`，可重复。每次发版保留仍适用的参数。默认版本号由底座版本和文件摘要组成，只有清单参数变化时版本号可能相同。
- `--url` 可指定其他 HTTPS 服务，仅本机回环允许 HTTP。客户端每次同步按哈希检查，已打开的界面需重开才加载新代码。占用中的文件下次重试。运行环境、服务端程序和平台配置不在热更新范围内。
- 构建完整安装包用 `powershell -NoProfile -ExecutionPolicy Bypass -File packaging/build.ps1`。需要 Windows x64、.buildenv 的 CPython 3.11 x64、packaging/build-requirements.txt、基础 Python 的 python-pptx、XlsxWriter、typing_extensions 及 .NET Framework 编译器。构建会重置清单参数。隔离自测用 `python -B tests/test_hot_publish.py`。

## 接口和存储

`POST /admin/publish` 接受原始 ZIP，`POST /admin/rollback` 接受空请求或 `{"version":"..."}`。两者要求 `Authorization: Bearer <PUBLISH_TOKEN>`。`GET /admin/releases` 也接受看板密钥。上传和解压分别严格小于 10,000,000 字节。只接受存储或 Deflate 压缩的 manifest.json 和清单内 payload 文件。校验后原子切换 /data/current.json，保留当前及两份历史。重启沿用指针，缺少指针时使用镜像。data_bytes 为文件内容字节数，实际块占用可能更高。空间不足时检查卷和版本状态。

公开接口有 GET /healthz、GET /manifest.json、GET /files/相对路径 和 POST /report。GET / 为看板，GET /clients 为 JSON。上报存到 /data/clients_status.json，由客户端自报，建议网关限流。源码可公开下载，发布密钥能更新客户端执行的代码，请限制访问。
