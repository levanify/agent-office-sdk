# Releases

A release has a plain number, `X.Y.Z`, and the tag `vX.Y.Z`. Packages, archives, images and the changelog carry the same number. A number is never used twice. The releases up to `v0.1.0-beta.11` had tags with `beta`, and their files said `0.1.0` to `0.1.10`. So the files of `v0.1.0` have the names that the files of `v0.1.0-beta.1` had. Compare them with the `SHA256SUMS` of their own release.

## Compatibility

Follow [Semantic Versioning](https://semver.org/). While the first number is 0, the changelog names every breaking change and what to do about it. The names that customers rely on are in the [contract](docs/contracts.md), and `bun run contract` says what a change does to them. A release updates the database of the release before it, and the release before it can still open the data afterwards.

## Steps

The [release checklist](docs/release-checklist.md) has the commands. The owner approves every release before the tag is pushed, because the push publishes. `.github/workflows/release.yml` compares the tag with the version and the changelog, builds everything on the tagged commit, installs it, makes and restores a backup, updates from the version before and goes back. Then it uploads a draft, downloads it again, compares it with `SHA256SUMS` and makes it public.

## What a release does without

- An image for Intel and AMD processors that somebody has tried.
- A signature. The tag is annotated and not signed.
- `bun run ready customers --run --all`. That is the check for customers who pay, and it has not passed. [status.md](docs/status.md) says what is missing.

If a release is defective, say so in its text on GitHub, and publish the repair under a new number. Never replace a file. Report security problems as [SECURITY.md](SECURITY.md) says.
