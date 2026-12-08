#!/usr/bin/env bash
set -euo pipefail

release=$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)
bind=${DFS_BIND_IP:-0.0.0.0}
port=${DFS_PORT:-8081}
[[ $port =~ ^[1-9][0-9]{0,4}$ && $port -le 65535 ]] || { echo '宿主机端口无效' >&2; exit 2; }

cd -- "$release"
sha256sum --check --strict SHA256SUMS
[[ $(wc -l < SHA256SUMS) -eq 3 && -f images.tar.gz && -f VERSION ]] || exit 2
version=$(<VERSION)
[[ $version =~ ^[a-zA-Z0-9][a-zA-Z0-9_.-]{0,127}$ ]] || { echo 'Docker 版本号格式无效' >&2; exit 2; }

state_dir=${XDG_STATE_HOME:-$HOME/.local/state}/doc-format-sys
mkdir -p -- "$state_dir"
exec 9>"$state_dir/deploy.lock"
flock -n 9 || { echo '已有排版系统部署正在进行' >&2; exit 1; }

backend=doc-format-sys-backend
frontend=doc-format-sys-frontend
network=doc-format-sys
attempt="$(date +%s)-$$"
label=io.doc-format-sys.release-attempt
services=("$backend" "$frontend")
declare -A previous=() was_running=()

docker info --format '{{.ServerVersion}}'
docker load --input "$release/images.tar.gz"
for name in "${services[@]}"; do
    docker image inspect "$name:$version" >/dev/null
    if old_id=$(docker container inspect --format '{{.Id}}' "$name" 2>/dev/null); then
        owner=$(docker container inspect --format '{{index .Config.Labels "io.doc-format-sys.managed"}}' "$old_id")
        [[ $owner == yes ]] || { printf '容器 %s 已被其他服务使用\n' "$name" >&2; exit 1; }
        previous[$name]=$old_id
        was_running[$name]=$(docker container inspect --format '{{.State.Running}}' "$old_id")
    fi
done

docker network inspect "$network" >/dev/null 2>&1 || docker network create "$network"
docker volume create doc-format-sys-data >/dev/null

restore_previous() {
    local status=$1 name current old_id
    trap - EXIT
    set +e
    for name in "${services[@]}"; do
        current=$(docker container inspect --format '{{index .Config.Labels "io.doc-format-sys.release-attempt"}}' "$name" 2>/dev/null)
        if [[ $current == "$attempt" ]]; then
            docker logs --tail 40 "$name" >&2
            docker rm -f "$name"
        fi
    done
    for name in "${services[@]}"; do
        old_id=${previous[$name]:-}
        if [[ -n $old_id ]]; then
            current=$(docker container inspect --format '{{.Name}}' "$old_id")
            if [[ $current != "/$name" ]]; then
                docker rename "$old_id" "$name"
            fi
            if [[ ${was_running[$name]} == true ]]; then
                docker start "$old_id"
            fi
        fi
    done
    exit "$status"
}

wait_healthy() {
    local name=$1 health
    for ((i = 0; i < 45; i++)); do
        health=$(docker container inspect --format '{{.State.Health.Status}}' "$name") || return 1
        case "$health" in
            healthy) return 0 ;;
            unhealthy) break ;;
        esac
        sleep 2
    done
    printf '容器 %s 未通过健康检查\n' "$name" >&2
    return 1
}

trap 'restore_previous "$?"' EXIT
trap 'exit 130' INT
trap 'exit 143' TERM

# 先停入口，再停后端，避免两个后端同时写同一份历史和模板数据。
for name in "$frontend" "$backend"; do
    if [[ -n ${previous[$name]:-} ]]; then
        docker stop "$name"
        docker rename "$name" "$name-previous-$attempt"
    fi
done

common=(--detach --pull never --network "$network" --restart unless-stopped
    --label io.doc-format-sys.managed=yes --label "$label=$attempt"
    --log-driver json-file --log-opt max-size=10m --log-opt max-file=3)
docker run "${common[@]}" --name "$backend" --network-alias backend --init --stop-timeout 60 \
    --mount type=volume,source=doc-format-sys-data,target=/var/lib/doc-format-sys \
    "$backend:$version"
wait_healthy "$backend"
docker run "${common[@]}" --name "$frontend" --publish "$bind:$port:80" "$frontend:$version"
wait_healthy "$frontend"

check_host=$bind
[[ $check_host != 0.0.0.0 ]] || check_host=127.0.0.1
curl --fail --silent --show-error --max-time 5 "http://$check_host:$port/" >/dev/null
curl --fail --silent --show-error --max-time 5 "http://$check_host:$port/api/v1/health"
printf '\n版本 %s 已启动，宿主机端口 %s\n' "$version" "$port"
trap - EXIT

for name in "${services[@]}"; do
    if [[ -n ${previous[$name]:-} ]]; then
        docker rm "${previous[$name]}" || printf '旧容器 %s 待清理\n' "${previous[$name]}" >&2
    fi
done
