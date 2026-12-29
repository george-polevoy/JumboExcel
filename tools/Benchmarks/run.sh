#!/bin/sh
set -eu
cd /tmp
run() { dotnet /app/Benchmarks.dll "$@"; }
printf 'trial,operation,kind,rows,columns,ms,peak_rss_bytes,allocated_bytes\n'
for kind in numbers inline shared; do
    run prepare "$kind" 100000 10 0
done
for trial in 1 2 3; do
    for kind in numbers inline shared; do
        for op in write read npoi copy; do
            run "$op" "$kind" 100000 10 "$trial"
        done
    done
    for rows in 1000 10000 50000 100000; do
        for columns in 5 10 20 40; do
            if [ "$rows:$columns" != 100000:10 ]; then
                run write numbers "$rows" "$columns" "$trial"
            fi
        done
    done
done
