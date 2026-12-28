# Testing and releasing JumboExcel

Pushes to branches and pull requests run [Test and pack](workflows/ci.yml). The workflow builds and tests the solution in Release, creates a local prerelease package with portable symbols, and compiles a consumer against that exact package. The test projects still target .NET 6 and use runtime roll-forward on the .NET 10 runner. The library targets .NET Standard 2.0.

The consumer reads, copies and reopens the [pinned public fixtures](../tools/Compatibility/fixtures.json) and writes a control workbook. Test files are downloaded at their source revisions and checked against SHA-256 digests. The workflow runs the readers without network access. Reports contain results for JumboExcel, openpyxl, LibreOffice Calc and Gnumeric. The checks compare sheet order and nonempty values, with a tolerance for floating point numbers. The demo tests cover styles, merges and outlines. Test output and third-party workbooks stay out of Git.

## One-time setup

1. In [GitHub environments](https://github.com/george-polevoy/JumboExcel/settings/environments) create `nuget.org`. Restrict deployments to release tags matching `v*` and configure required reviewers if desired. Protect creation of release tags with a repository ruleset.
2. Sign in to [NuGet.org Trusted Publishing](https://www.nuget.org/account/trustedpublishing) as the package owner `georgepolevoy`. Add a GitHub Actions policy for owner `george-polevoy`, repository `JumboExcel`, workflow filename `release.yml` and environment `nuget.org`. Scope it to new versions of `JumboExcel`.
3. Confirm the policy is active before the first release. [NuGet's policy guidance](https://learn.microsoft.com/nuget/nuget-org/trusted-publishing) covers activation and expiry. No persistent package API key is needed.

## Release

1. Merge the tested commit into `master`. Pick a new SemVer version. Use `v1.2.0-rc.1` as an example of a prerelease tag or `v1.2.0` for a stable release.
2. Push that tag at the selected commit. A tag push triggers [Publish to NuGet.org](workflows/release.yml). It verifies the tagged commit belongs to the history of `master`, builds with the version from the tag and runs the same tests as a pull request.
3. Review the reports and approve the deployment if required by the environment. Only the publish job can request an OIDC token. It downloads the verified package and matching symbols. The NuGet client sends the adjacent `.snupkg` automatically.
4. Verify the new version and symbols on [NuGet.org](https://www.nuget.org/packages/JumboExcel). Published versions cannot be overwritten. If a release needs a fix, create a new version.
