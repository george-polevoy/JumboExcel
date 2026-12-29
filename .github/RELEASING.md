# Testing and releasing JumboExcel

Pushes to branches and pull requests run [Test and pack](workflows/ci.yml). The workflow builds and tests the solution in Release, creates a local prerelease package with portable symbols, and compiles a consumer against that exact package. The test projects still target .NET 6 and use runtime roll-forward on the .NET 10 runner. The library targets .NET Standard 2.0.

The consumer reads, copies and reopens the [pinned public fixtures](../tools/Compatibility/fixtures.json) and writes a control workbook. Test files are downloaded at their source revisions and checked against SHA-256 digests. The workflow runs the readers without network access. Reports contain results for JumboExcel, openpyxl, LibreOffice Calc and Gnumeric. The checks compare sheet order and nonempty values, with a tolerance for floating point numbers. The demo tests cover styles, merges and outlines. Test output and third-party workbooks stay out of Git.

## Local verification

Run `docker compose up --build --abort-on-container-failure` from the repository
root. The SDK tests the library, packs it and runs SDK package validation
(ApiCompat) against the published JumboExcel 1.1.12 baseline. A consumer built
against the newly packed version copies the fixtures. The three independent readers start
after the copies pass the shape checks. Only preparation needs network access.
Use `docker compose logs` for per-file results and `docker compose down -v`
to discard the project's temporary volumes. The suite does not publish packages.
Packages and NUnit test results remain in `build/packages` and `build/reports`.
Set `VERSION=1.2.0-alpha.1` before the command to exercise a specific release
version locally. Without an override the SDK uses the project's version prefix
and a CI suffix.

Keep the guides in `docs/` alongside the code they describe. Use relative
links starting with `./` in the root README and keep its images in
`./docs/images/`. When GitHub Actions supplies `GITHUB_SHA`, the package
step turns these links into URLs for that commit in the container's copy
of the README. A tag preserves the same guides and examples as the package.
Local builds without a commit SHA keep the original relative links.

To check an existing directory of JumboExcel outputs after the first build,
mount it read-only and run the readers directly. This checks the saved values
against the XML in each workbook without requiring the source documents.

```sh
for reader in openpyxl libreoffice gnumeric; do
  docker compose run --rm --no-deps -v "$PWD/build/copies:/output:ro" "$reader" "$reader" || exit 1
done
```

## One-time setup

1. In [GitHub environments](https://github.com/george-polevoy/JumboExcel/settings/environments) create `nuget.org`. Restrict deployments to release tags matching `v*` and configure required reviewers if desired. Protect creation of release tags with a repository ruleset.
2. Sign in to [NuGet.org Trusted Publishing](https://www.nuget.org/account/trustedpublishing) as the package owner `georgepolevoy`. Add a GitHub Actions policy for owner `george-polevoy`, repository `JumboExcel`, workflow filename `release.yml` and environment `nuget.org`. Scope it to new versions of `JumboExcel`.
3. Confirm the policy is active before the first release. [NuGet's policy guidance](https://learn.microsoft.com/nuget/nuget-org/trusted-publishing) covers activation and expiry. No persistent package API key is needed.

## Release

1. Merge the tested commit into `master`. Pick a new SemVer version. Use `v1.2.0-rc.1` as an example of a prerelease tag or `v1.2.0` for a stable release.
2. Push that tag at the selected commit. A tag push triggers [Publish to NuGet.org](workflows/release.yml). It verifies the tagged commit belongs to the history of `master`, builds with the version from the tag and runs the same tests as a pull request.
3. Review the reports and approve the deployment if required by the environment. Only the publish job can request an OIDC token. It downloads the verified package and matching symbols. The NuGet client sends the adjacent `.snupkg` automatically.
4. Verify the new version and symbols on [NuGet.org](https://www.nuget.org/packages/JumboExcel). Published versions cannot be overwritten. If a release needs a fix, create a new version.
