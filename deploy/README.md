# Docker 离线部署

联网构建机安装应用依赖，生成前后端镜像和校验文件。Windows 工作机中转制品，离线部署机用 `docker load` 导入并启动。两台服务器均为 Linux x86_64，本项目使用 `linux/amd64` 镜像。

## 构建与迁移

将当前版本的 `backend/app`、`backend/config`、`backend/resources`、`backend/requirements.txt`、`backend/scripts/refresh_fields.py`、前端源码和锁文件、`deploy/` 及 `.dockerignore` 同步到构建机的工作目录。运行数据、已安装依赖和本机 SSH 配置应留在各自环境。

在构建机工作目录执行，版本号每次构建都应唯一。

```bash
DFS_BUILD_PLATFORM=linux/amd64 bash deploy/build.sh 20261123-01
```

构建机的 Docker 桥接网络无法访问依赖源时，可在同一命令前加 `DFS_BUILD_NETWORK=host`。构建会准备 Node、Nginx、Python、LibreOffice Writer、UNO 和中西文字体，并验证 LibreOffice 能用 UNO 读写 DOCX。内置模板随镜像交付。

将 `deploy/artifacts/20261123-01/` 下载到 Windows，再完整上传到部署机，例如 `~/doc-format-sys/releases/20261123-01/`。制品目录包含 `images.tar.gz`、`VERSION`、`deploy.sh` 和 `SHA256SUMS`。

## 部署与验证

部署机需要 Docker Engine、Bash、`flock`、`curl` 和 `sha256sum`。首次置备 Ubuntu 22.04 离线服务器时，在构建机用对应发行版的 Ubuntu 签名索引和部署机的 `/var/lib/dpkg/status` 解析 `docker.io` 及其缺失依赖，下载并核对各 `.deb` 的 SHA-256。经 Windows 中转至部署机后，进入仅含这些安装包的目录执行以下命令。

```bash
sha256sum -c --strict SHA256SUMS
apt-get -s --no-install-recommends install "$PWD"/*.deb
sudo dpkg -i "$PWD"/*.deb
sudo systemctl enable --now docker
sudo docker version
```

在部署机校验并启动应用。

```bash
cd ~/doc-format-sys/releases/20261123-01
sha256sum -c --strict SHA256SUMS
sudo bash deploy.sh
sudo docker ps --filter name=doc-format-sys
curl -fsS http://127.0.0.1:8081/api/v1/health
```

默认发布宿主机 `8081` 端口。浏览器访问 `http://<部署机地址>:8081/`，Nginx 代理 `/api/` 和 SSE。后端容器通过 Docker 网络对 Nginx 提供服务。可用 `sudo env DFS_PORT=18010 DFS_BIND_IP=127.0.0.1 bash deploy.sh` 指定宿主机端口和 IPv4 地址。

应用使用 Docker 卷 `doc-format-sys-data` 保存上传文件、转换结果、历史、用户模板和后端日志。运行中的任务保存在后端进程内，发版前应让当前任务完成。镜像内的 Noto CJK 和 Liberation 是 Linux 排版的回退字体，使用宋体或 Times New Roman 的文档在字体回退时可能出现分页差异。

## 回滚

启动或探活失败时，脚本会尝试恢复上一组容器。手工回滚时，在部署机进入旧版本的制品目录，再执行 `sudo bash deploy.sh`。镜像回滚继续使用同一个数据卷。
