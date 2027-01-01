## Description

<!-- What does this PR do? Why? -->

## Sign-off

- [ ] Every commit carries `Signed-off-by` with the address matching its author (`git commit -s`), per [CONTRIBUTING.md](https://github.com/standardgauge/m365-mcp/blob/main/CONTRIBUTING.md#sign-your-commits)
- [ ] I agree to the contribution terms in [CONTRIBUTING.md](https://github.com/standardgauge/m365-mcp/blob/main/CONTRIBUTING.md#what-you-agree-to), and I can grant both permissions for everything in this pull request, or I have named below any part I can't

## Security Checklist

- [ ] Does this change touch auth or middleware? (`src/functions/auth/`, `src/middleware/`)
- [ ] Does this change touch the deny list? (`src/services/denyList.ts`, `getDenyList`, `DenyListManager`)
- [ ] Does this change touch the OAuth flow? (MSAL config, token cache, callback handler)
- [ ] Does this change add, remove, or upgrade dependencies? (run `npm audit` locally first)

## Testing

- [ ] Existing tests pass (`npm test`)
- [ ] New behavior is covered by tests (or explain why not)
- [ ] Behaviour changes have a line under `## [Unreleased]` in `CHANGELOG.md`, with **Upgrade notes** for anything a deployment must act on ([docs/releasing.md](https://github.com/standardgauge/m365-mcp/blob/main/docs/releasing.md))

## Notes for reviewers

<!-- Anything else the reviewer should know -->
