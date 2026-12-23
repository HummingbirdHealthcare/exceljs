# Maintaining the Hummingbird Healthcare fork of exceljs

Upstream [exceljs/exceljs](https://github.com/exceljs/exceljs) has had no release since 4.4.0, and it has unfixed security and data-loss bugs. This fork is 4.4.0 plus those fixes. See the [releases](https://github.com/HummingbirdHealthcare/exceljs/releases) for what changed, starting with v5.0.0.

**Status: maintenance mode.** No new features are planned. The only remaining work is security and dependency updates, and fixes for bugs that affect our apps.

## Installing

Install the tarball attached to a release. It's the complete package, including `dist/`:

```
npm install https://github.com/HummingbirdHealthcare/exceljs/releases/download/v5.0.1/exceljs-5.0.1.tgz
```

`github:HummingbirdHealthcare/exceljs#v5.0.1` also works in Node, but `dist/` isn't committed, so that install has no browser bundle and no `dist/es5`.

Requires Node 22.12 or later. Coming from upstream 4.4.0? Read "Behavior changes" in the v5.0.0 release notes. The main ones are the new default size limits on `load()` and the streaming reader.

## Routine work

- **Dependabot** opens weekly PRs for production dependencies and GitHub Actions. If CI passes and the dependency's changelog shows no breaking change, merge it with a merge commit, then cut a patch release.
- **Dev dependencies** are not updated automatically. Update them only when one has a security problem or blocks something.
- `npm audit` without `--omit=dev` reports 4 low findings in `elliptic`. They come from browserify's own dependencies, which are only used to build; none of that code ships.

## Releasing

Versions follow semver: a patch for fixes, a minor for new options or features, a major for behavior changes.

1. Open a PR that sets `version` in `package.json`, titled `chore: release X.Y.Z`. Merge it once CI passes.
2. Tag the merge commit and push the tag:
   ```
   git tag -a vX.Y.Z <merge-sha> -m "exceljs X.Y.Z: <summary>"
   git push origin vX.Y.Z
   ```
3. The **Release** workflow checks that the tag matches `package.json`, then runs every suite and the production audit. It packs the package, installs the tarball into an empty project, and creates the GitHub release with `exceljs-X.Y.Z.tgz` attached.
4. Write the release notes. Follow the earlier releases: what's new, Install, Behavior changes, Fixes, Tests. Then run `gh release edit vX.Y.Z --notes-file notes.md`.

Never replace a published tarball. Apps pin its hash in their lockfiles, so a changed file would break their installs; fix a bad release with a new version. The workflow refuses to overwrite one. Running it by hand for an existing tag (Actions tab, give it the tag) attaches the tarball if it's missing, or checks that the build still reproduces the published one byte for byte.

## Running the tests locally

`npm install`, then `npm run build`. The TypeScript and browser specs test `dist/`, so they need a fresh build. Then:

```
npm run lint
npm run test:unit
npm run test:integration
npm run test:end-to-end
npm run test:typescript
npx tsc --noEmit index.d.ts
CHROME_PATH=/path/to/chrome-or-edge npm run test:jasmine
```

## When to retire the fork

Stop maintaining the fork and archive the repo when any of these happens:

- Upstream publishes a release that includes these fixes. Diff it against the behavior changes in the v5.0.0 release notes before switching back.
- A maintained alternative covers our use: reading uploaded workbooks on the server and writing exports.
- No app depends on it any more.

Before archiving, point every app back at the chosen package and confirm their tests pass.
