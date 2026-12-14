# PPT 校对助手热发布

平台新建 `pptchk2`，直接部署本仓库的 Dockerfile，无需配置密钥或环境变量。保留单实例和持久卷 `/data`。看板 https://pptchk2.awesome.guanghexinzhi.cn 默认公开主机名、用户名、版本和状态。

在本机 `ppt_checker` 目录运行

    python -B sync_server/publish.py
    python -B sync_server/publish.py --status
    python -B sync_server/publish.py --status --clients
    python -B sync_server/publish.py --rollback

保留最近三个热发布版本。回滚默认切到上一版，也可在 --rollback 后指定保留版本号。

请加密备份本机 `sync_server/.publish_private_key.json`，不要上传或提交。可用 --key 指定私钥路径。服务器仅打包 publish_public_key.json。若另设 DASHBOARD_TOKEN，查询时可用 --key 签名。发布机时钟偏差须在 5 分钟内。
