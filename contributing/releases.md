# Releases and dependency updates

Releases go through a branch and PR, then a tag on `main` (see FORK.md,
"Releasing").

Dependabot (`.github/dependabot.yml`) opens grouped security PRs for npm and a
monthly version PR for GitHub Actions. The lockfile isn't published, so only a
`package.json` range change reaches users:

- `/website` and root dev dependencies: merge if CI is green.
- Root runtime dependencies: raise the range in `package.json`, add
  `### Security` under `## [Unreleased]` in `CHANGELOG.md`, release a patch.
  `resolutions` entries aren't published either.

What `src/index.ts` exports (including the extensions) is semver-stable:
additions are fine, renames and behavior changes need a deprecation path.
Internals (`XmlHelper`, `HasShapes`, shape classes) may be refactored if
`modify.*` signatures stay.
