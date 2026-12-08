#!/usr/bin/env bash
set -euo pipefail

root=$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")/.." && pwd)
version=${1:?用法: bash deploy/build.sh 版本号 [制品目录]}
output=${2:-"$root/deploy/artifacts/$version"}
[[ $version =~ ^[a-zA-Z0-9][a-zA-Z0-9_.-]{0,127}$ ]] || { echo 'Docker 版本号格式无效' >&2; exit 2; }

mkdir -p -- "$(dirname -- "$output")"
# 用独占目录阻止并发发版或重试覆盖已有制品。
mkdir -- "$output"
trap 'rm -f -- "$output/images.tar.gz.part"' EXIT

options=(--pull)
if [[ ${DFS_BUILD_NETWORK:-} == host ]]; then
    options+=(--network=host)
fi
if [[ -n ${DFS_BUILD_PLATFORM:-} ]]; then
    options+=(--platform "$DFS_BUILD_PLATFORM")
fi

backend="doc-format-sys-backend:$version"
frontend="doc-format-sys-frontend:$version"
docker build "${options[@]}" -f "$root/deploy/backend.Dockerfile" -t "$backend" "$root"
docker build "${options[@]}" -f "$root/deploy/frontend.Dockerfile" -t "$frontend" "$root"

docker run --rm -i --network none --init "$backend" python - <<'PY'
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document

from app.converters.registry import get_converter
from app.core.config import get_settings

for name in ("content_template.docx", "cover_template.docx"):
    Document(get_settings().resources_dir / name)

with TemporaryDirectory() as tmp:
    path = Path(tmp) / "smoke.docx"
    doc = Document()
    doc.add_heading("目录刷新测试", level=1)
    doc.save(path)
    engine = get_converter()
    if not engine.refresh_fields(path):
        raise SystemExit("LibreOffice UNO 刷新失败")
    Document(path)
    print("LibreOffice UNO 读写冒烟测试通过")
PY

docker image save "$backend" "$frontend" | gzip -1 > "$output/images.tar.gz.part"
mv -- "$output/images.tar.gz.part" "$output/images.tar.gz"
cp -- "$root/deploy/deploy.sh" "$output/deploy.sh"
printf '%s\n' "$version" > "$output/VERSION"
(
    cd -- "$output"
    sha256sum images.tar.gz deploy.sh VERSION > SHA256SUMS
)
printf '离线制品已生成：%s\n' "$output"
