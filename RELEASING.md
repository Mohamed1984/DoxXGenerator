# Releasing DocXGenerator

Releases are published to [NuGet.org](https://www.nuget.org/packages/DocXGenerator) by GitHub Actions.

## Workflows

| Workflow | Runs on | What it does |
|---|---|---|
| [`ci.yml`](.github/workflows/ci.yml) | Push to `master`, pull requests, manual run | Builds and packs the library, runs the example as a smoke test, uploads the package as a build artifact |
| [`release.yml`](.github/workflows/release.yml) | Push of a tag `vX.Y.Z` | Same checks, then publishes to NuGet.org and creates a GitHub release with the package attached |

## One-time setup: NuGet Trusted Publishing

The release workflow authenticates with [NuGet Trusted Publishing](https://learn.microsoft.com/nuget/nuget-org/trusted-publishing), so no API key is stored in GitHub.

1. Sign in to [nuget.org](https://www.nuget.org) as **MohamedMerzban1984**.
2. Open your user menu, select **Trusted Publishing**, and add a policy:

   | Field | Value |
   |---|---|
   | Policy name | `DocXGenerator GitHub release` |
   | Package owner | `MohamedMerzban1984` |
   | Repository owner | `Mohamed1984` |
   | Repository | `DoxXGenerator` |
   | Workflow file | `release.yml` (file name only, no path) |
   | Environment | leave empty |

If the workflow file is renamed or the repository moves, update the policy, or publishing will fail with an authentication error.

## Publishing a release

1. Make sure `master` is green in the [Actions tab](https://github.com/Mohamed1984/DoxXGenerator/actions).
2. Update `<Version>` in [`DocXGenerator.csproj`](DocXGenerator/DocXGenerator.csproj) to the new version, so local builds match. CI takes the version from the tag either way.
3. Tag the commit and push the tag:

   ```bash
   git tag v1.0.16
   git push origin v1.0.16
   ```

4. Watch the **Release** workflow in the Actions tab. When it finishes, the package appears on NuGet.org after indexing (usually a few minutes), and a GitHub release is created.

Pre-release tags such as `v1.1.0-beta.1` are published as NuGet pre-release versions and marked as pre-releases on GitHub.

A version can only be published once on NuGet.org. To fix a bad release, publish a new version and [unlist](https://learn.microsoft.com/nuget/nuget-org/policies/deleting-packages) the old one.
