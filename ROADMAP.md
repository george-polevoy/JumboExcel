# JumboExcel roadmap

[1.1.12](https://www.nuget.org/packages/JumboExcel/1.1.12) is the stable
writer. [1.2.0-alpha.1](https://www.nuget.org/packages/JumboExcel/1.2.0-alpha.1)
adds a streaming reader. See the [changelog](CHANGELOG.md) for shipped features.

## Preparing 1.2.0

- [x] Exercise a clean installation of the published preview against the
  [public workbook set](tools/Compatibility/fixtures.json).
- [x] Measure [write, read and copy performance](docs/performance.md) with
  one million integers, repeated shared strings and distinct inline strings.
- [ ] Review preview feedback on reading and copying supported workbooks.
  Turn confirmed failures into regression cases.
- [ ] Recheck package compatibility and independent reader results against
  the release candidate before promoting it to stable.

## Scope

The reader focuses on the data and formatting JumboExcel can write.
The [compatibility guide](docs/compatibility.md) describes the boundaries.
Formula calculation, arbitrary workbook editing and full Excel feature
coverage are outside this release plan.
