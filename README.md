# NitePilot

NitePilot is a personal GitHub-connected Copilot canvas for work items, number trackers, repository browsing, and reviewed GitHub workflows.

## Install

Install this repository as a user extension in your own Copilot home:

```powershell
$copilotHome = if ($env:COPILOT_HOME) { $env:COPILOT_HOME } else { Join-Path $env:USERPROFILE ".copilot" }
$extensions = Join-Path $copilotHome "extensions"
New-Item -ItemType Directory -Force $extensions | Out-Null
git clone https://github.com/felwintergen/NitePilot.git (Join-Path $extensions "my-work-dashboard")
```

Restart Copilot or reload extensions. The Copilot SDK is provided by the app; no package installation is required.

## Sign in

Each user must connect their own GitHub account and approve NitePilot's `GH_TOKEN` access request in Copilot. NitePilot verifies the account with GitHub before serving dashboard data. Without valid authentication, its data APIs and canvas actions do not return or modify dashboard data.

## Privacy and isolation

- NitePilot has no shared NitePilot server or public database. GitHub API requests go directly to GitHub using the signed-in user's token.
- Dashboard items, repository selections, caches, and custom trackers are stored locally under the user's Copilot home in `extensions/my-work-dashboard/artifacts/accounts/<GitHub-account-ID>/`.
- Local data is partitioned by GitHub's numeric account ID. NitePilot does not load another account's files when a different GitHub account signs in.
- `artifacts/` is excluded from Git, so personal data must not be committed or published.
- For filesystem-level isolation on a shared computer, use separate Windows user accounts and Copilot homes. People sharing the same Windows account can access files available to that operating-system account, even though NitePilot separates data by GitHub account.

The public repository contains extension source only. No user data, GitHub token, or local artifact files belong here. The license file is intentionally omitted pending the owner's choice.

## Fonts

The dashboard text is in Aileron (Sora Sagano, CC0 1.0), loaded from the @fontsource/aileron package on jsDelivr. It is not kept in this repo; when it cannot load, the dashboard uses Copilot's own sans-serif.
