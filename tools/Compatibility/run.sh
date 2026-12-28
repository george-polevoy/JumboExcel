#!/usr/bin/env bash
# Run from the repository root. Only the filtered input files and the test binaries enter the readers.
set -euo pipefail
root="$(cd "$1" && pwd)"
image="$2"
mkdir -p "$root/output" "$root/reports"
isolate=(--rm --network=none --read-only --cap-drop ALL --security-opt no-new-privileges
         --pids-limit 200 --memory 1500m --tmpfs "/tmp:rw,size=420m" -e HOME=/tmp)
docker run "${isolate[@]}" --user "$(id -u):$(id -g)" \
    -v "$root/bin:/app:ro" -v "$root/input:/input:ro" -v "$root/output:/output" \
    mcr.microsoft.com/dotnet/runtime:10.0 dotnet /app/Compatibility.dll /input /output \
    | tee "$root/reports/jumbo.jsonl"

status=0
for engine in openpyxl libreoffice gnumeric; do
    timeout 180 docker run "${isolate[@]}" -v "$PWD/tools/Compatibility:/tools:ro" \
        -v "$root/input:/input:ro" -v "$root/output:/output:ro" "$image" "$engine" /input \
        | tee "$root/reports/$engine.jsonl" || status=1
done
exit "$status"
