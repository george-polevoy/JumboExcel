# XLSX performance

For a report with 100,000 rows and 10 integer columns, the preview writer
took **605 ms**. Reading and summing the same million cells took **860 ms**
with a peak process working set of **65 MiB**. Copying the sheet to another
file took **1.66 s**.

![JumboExcel elapsed time for each operation and data set](images/throughput.png)

## One million cells

Each sheet contains one type of data. Integers run from 0 to 999,999.
Repeated text cycles through 100 shared strings. Unique text uses a million
inline strings. Both use 12 ASCII characters per cell, starting with
`item00000000`. The text cases vary both the number of distinct values and
their storage, so these measurements cannot isolate the cost of either.

Each column below gives the median of three runs. The [raw results](measurements.csv)
include all 81 measurements across 27 cases.

| Data | Operation | Time (ms) | Peak RSS (MiB) | Allocated (MiB) |
| --- | --- | ---: | ---: | ---: |
| Integers | Write | 605.3 | 119.9 | 417.3 |
| Integers | Read | 859.9 | 64.9 | 106.2 |
| Integers | Copy | 1,664.0 | 123.3 | 440.3 |
| Integers | NPOI read | 2,436.1 | 698.5 | 907.2 |
| Repeated text | Write | 722.3 | 123.4 | 376.7 |
| Repeated text | Read | 910.9 | 67.0 | 83.5 |
| Repeated text | Copy | 1,471.1 | 126.6 | 374.2 |
| Repeated text | NPOI read | 2,698.4 | 871.8 | 1,200.6 |
| Unique text | Write | 851.7 | 200.9 | 518.1 |
| Unique text | Read | 1,144.3 | 66.9 | 145.4 |
| Unique text | Copy | 1,804.4 | 204.3 | 574.0 |
| Unique text | NPOI read | 3,683.1 | 1,139.7 | 1,520.5 |

**Peak RSS** is the highest resident memory of the process, including startup,
warmup and the .NET runtime. **Allocated** counts all managed bytes allocated
during the timed operation, including objects reclaimed along the way.
For example, the integer writer allocated 417 MiB over its run while the
process peaked at 120 MiB. See [what stays in memory](design.md#what-stays-in-memory).

## Reading with JumboExcel and NPOI

![For one million integers, JumboExcel took 860 ms and 65 MiB, NPOI XSSFWorkbook took 2,436 ms and 699 MiB](images/memory.png)

Both readers open the same JumboExcel-generated file, visit every cell and
verify the count and the sum of the integers or text lengths. The timer
includes both passes of `OpenXmlParser.Read` and, for NPOI, construction of
`XSSFWorkbook`. That API builds an editable workbook. The comparison applies
to these two ways of computing an aggregate. It does not cover other NPOI
APIs or compare writers.

## Worksheet shape

![Time to write integer sheets from 1,000 to 100,000 rows and 5 to 40 columns](images/heatmap.png)

Two sheets with a million cells gave different results. Writing 50,000 rows
of 20 integers took 520 ms, while 100,000 rows of 10 took 605 ms. When
estimating a report's cost, match its dimensions as well as its cell types.

## Reproduce the measurements

The [benchmark](../tools/Benchmarks/Program.cs) uses the published
JumboExcel 1.2.0-alpha.1 and NPOI 2.7.7 packages. The recorded runs used
Linux ARM64, .NET 10.0.16, SDK 10.0.405 and Docker on a four-vCPU Colima VM.
The container had a 3 GiB memory limit and a 768 MiB temporary filesystem
for inputs and outputs. Disk and network latency will vary in production.

The [runner](../tools/Benchmarks/run.sh) starts a new process for each
trial, warms up the operation with 100 rows of the same width and forces
garbage collection before timing. The timer includes opening and closing
the files. Writes generate rows and cells on demand. Copies feed the
reader directly into the writer. Each copy has its own timing.

Run these commands from the repository root. They place new results under
`build/benchmarks` so you can compare them with the published measurements.

```sh
mkdir -p build/benchmarks
docker build -t jumboexcel-docs-bench tools/Benchmarks
docker run --rm --network=none --read-only --tmpfs /tmp:rw,size=768m \
  --memory=3g jumboexcel-docs-bench > build/benchmarks/measurements.csv
docker build -f tools/Benchmarks/Charts.Dockerfile -t jumboexcel-docs-charts tools/Benchmarks
docker run --rm --network=none -v "$PWD/build/benchmarks:/docs" jumboexcel-docs-charts
```

To regenerate only the charts from the saved results, use the last two
commands with `$PWD/docs` as the mount source.
