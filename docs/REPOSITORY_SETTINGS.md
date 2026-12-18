# ⚙️ Repository settings · Non-default configuration

[![Scope](https://img.shields.io/badge/Scope-Non--default_settings-00338D?style=flat-square)](#scope)
[![Format](https://img.shields.io/badge/Format-Portable-005EB8?style=flat-square)](#reuse)
[![Comparison](https://img.shields.io/badge/Comparison-Documented_defaults-483698?style=flat-square)](#sources)

**Only deliberate differences · No repository identifiers · Reusable configuration**

<a id="scope"></a>

## 🧭 Comparison basis

This document records only settings that differ from the comparison baseline:
a new standalone GitHub.com repository, without inherited organization rules,
an applied security configuration or copied template customizations. General
options use GitHub's documented REST parameter defaults; those defaults are
not a guarantee of every account's repository-creation UI behavior.

Custom active rulesets are compared with an otherwise unprotected repository,
not with individual checkboxes preselected inside the ruleset editor. In
particular, deletion protection may be preselected when creating a ruleset;
creating and activating that targeted ruleset is still a customization.

Reference documentation checked: **2026-10-29**; Actions policy references: **2026-12-16**. Repository-specific evidence,
observation dates and rule IDs belong in the local evidence record, not in this
portable file. Copying this file does not apply settings or verify another repository.

[General differences](#general) · [Custom protection](#rulesets) · [Actions policy](#actions-policy) · [Security features](#security) · [Reuse](#reuse) · [Sources](#sources)

<a id="general"></a>

## 🏷️ General settings — changed values only

| Setting | Documented baseline | Configured value | Effect / qualification |
| --- | --- | --- | --- |
| Automatically delete merged head branches | Off (`delete_branch_on_merge: false`) | **On** | Cleans up eligible task branches; protected retained branches remain subject to their deletion rules. |
| Always suggest updating PR branches | Off (`allow_update_branch: false`) | **On** | Offers updates even without a freshness requirement; local governance still governs use on shared integration branches. |
| Repository Projects feature | On (`has_projects: true`) | **Off** | Disables the repository feature; this does not describe account-level project boards. Organization defaults may differ. |
| Legacy downloads flag | On (`has_downloads: true`) | **Off** | API metadata difference; not a prohibition on release assets or source downloads. |

Source: GitHub's [repository REST documentation][repo-api]. These values are
configuration differences, not blanket recommendations for every project.

<a id="rulesets"></a>

## 🛡️ Custom active protection

The baseline has no corresponding custom active rulesets. The following five
rulesets are explicit additions. All are **Active**, have **no excluded refs**
and **no bypass actors**. Default-valued supporting parameters below are
included only to describe each custom rule completely; they are not counted
as separate deviations from GitHub defaults.

| Custom ruleset | Target | Added restrictions |
| --- | --- | --- |
| Protect main | `~DEFAULT_BRANCH` (the default branch) | Require PR, resolved conversations and strict up-to-date `Repository integrity` from GitHub Actions; allow merge commits only; block deletion and force pushes. |
| Protect release branches | `refs/heads/release/**` | Require PR, resolved conversations and the same strict required check; allow squash or merge commits; block deletion and force pushes. |
| Prevent release branch deletion | `refs/heads/release/**` | Independent deletion restriction. |
| Protect release tags | `refs/tags/v*` | Block updates, deletion and force pushes. |
| Protect archive tags | `refs/tags/basel-*` | Block updates, deletion and force pushes. |
| Protect traffic history | `refs/heads/traffic-history` | Block deletion and force pushes. Direct pushes are not restricted, so the traffic workflow can write the data branch. |

### 🔬 Supporting parameters for the two PR rulesets

| Parameter | Protect main | Protect release branches |
| --- | --- | --- |
| Required status context | `Repository integrity` | `Repository integrity` |
| Expected check integration | GitHub Actions (`15368`) | GitHub Actions (`15368`) |
| Up-to-date requirement | Strict | Strict |
| Required check enforced on creation | Yes | No — branch bootstrap exception |
| Required approving reviews | 0 | 0 |
| Required review-thread resolution | Yes | Yes |
| Permitted PR merge methods | Merge | Squash, merge |
| Administrator/app bypass | None | None |

**Operational implications:** zero approvals does not establish independent
review. The release bootstrap exception does not exempt subsequent changes.
Synchronize integration branches through the approved PR process; do not rely
on an administrator bypass. Tag protection does not itself restrict tag creation
or authorize publishing a release.

The check name and branch patterns are reusable conventions, not built-in
GitHub jobs or automatically existing branches. Confirm that the required job
reports on every relevant PR before adopting these rules.

<a id="actions-policy"></a>

## 🚦 Actions policy

GitHub blocks the `pull_request_target` event in public repositories by
default; a repository Actions policy can lift the block for chosen workflows.
The baseline has no custom policy, and no workflow here needs one: since #604
the [milestone workflow](CI.md#issue-only-milestones) starts on
`pull_request`, which the default does not block, and the integrity check
fails if any workflow starts on `pull_request_target`.

One custom policy is in place until the migration of #604 ends:

| Setting | Configured value | Effect |
| --- | --- | --- |
| Name and ID | **Allow PR milestone reconcile**, ID 34378 (#568) | |
| Enforcement | **Active** | The policy applies to every run of the targeted workflow |
| Target | Include by pattern: path `.github/workflows/pr-milestones.yml` | No other workflow is matched, so the default block stays for every other workflow |
| Restrict events | **On**: `pull_request_target`, `push`, `schedule`, `workflow_dispatch`; `pull_request` for the transition | An event left out of the allowlist ends that trigger's runs in `startup_failure` |
| Restrict actors | Off | Any actor who can trigger these events can run the workflow |
| Require lockfile | Off | The workflow uses no action |

While the policy exists, its allowlist must hold every event of every copy of
the workflow that can run: the copy on main starts the schedule, the manual
run and, until main has the change, `pull_request_target`; the copy of a PR
into `release/v0.5.0` starts `pull_request`. The migration therefore runs in
this order, each change of the policy with my explicit approval:

1. I add `pull_request` to the allowlist, before the PR of #604 opens.
2. The change merges into `release/v0.5.0`, and a focused PR brings it to
   main, followed by a synchronization of `release/v0.5.0`.
3. On main, a test PR given a milestone loses it in its own `pull_request`
   run, with no manual or scheduled run in between; a scheduled scan
   succeeds; a Dependabot PR passes with its milestone left to the scan.
4. I delete the policy, which restores GitHub's default block of
   `pull_request_target`, and check that no PR shows a `pull_request_target`
   run in `startup_failure` afterwards. The
   [evidence](REPOSITORY_SETTINGS_EVIDENCE.md) records the deletion, and this
   section then describes the baseline alone.

A future workflow that needs this exception must never check out or run a PR's
code, keep its code inline in the copy on the default branch, use no custom
secret and write only what it must; even then, `pull_request` is preferred.
Source: [Governing execution of GitHub Actions workflows][actions-policy] and
[Securely using `pull_request_target`][prt-default].

<a id="security"></a>

## 🔐 Security features

Their initial state depends on the account, the visibility and any applied
security configuration, so they are recorded as configured states, not as
differences from a documented default.

| Feature | State | Effect |
| --- | --- | --- |
| Dependabot alerts | **On** | Report known vulnerabilities in the dependency graph |
| Dependabot security updates | **On** | Automatic PRs that fix a vulnerable dependency, opened against the default branch; version updates are configured separately in `dependabot.yml` |
| Private vulnerability reporting | **On** | Reporters can submit an advisory privately |
| Secret scanning | **On** | Detects supported secret patterns in the repository |
| Push protection | **On** | Blocks pushes that contain a detected secret |

A Dependabot security update PR opens against the default branch, whatever
`target-branch` says. I retarget it to the active release branch, so it follows the normal task-PR
review and reaches main with the next integration I request.

<a id="reuse"></a>

## ♻️ Reuse and maintenance

- Keep repository names, usernames, URLs, issue numbers and rule IDs out of this file.
- Verify the destination's actual default and inherited policies before copying a value.
- Include a setting only when both its configured value and comparison default are known.
- Remove rows that match the destination's default; retain only its actual differences.
- Keep unverified settings and historical evidence in the separate local evidence record.
- Recheck this comparison after platform-default changes or an approved configuration change.

> [!NOTE]
> This is intentionally not a complete settings inventory. Security features
> whose initial state depends on account, visibility or an applied security
> configuration are not classified as non-default without a verified comparator.
> Omission does not mean a feature is disabled or unimportant.

<a id="sources"></a>

## 📚 Default and ruleset references

| Reference | Supports |
| --- | --- |
| [Repository REST API][repo-api] | Declared option defaults and parameter meanings |
| [Creating rulesets][ruleset-create] | Custom targets, bypass configuration and activation; the editor initially uses Disabled enforcement |
| [Available rules][ruleset-rules] | Meaning of selected protection rules, including editor defaults |
| [Governing execution of GitHub Actions workflows][actions-policy] | Policy targets, event and actor allowlists, lockfile requirement and enforcement status |
| [Securely using `pull_request_target`][prt-default] | The default block of `pull_request_target` in public repositories and when to lift it |
| [Security configuration defaults][security-defaults] | Why organization-applied defaults must be distinguished from a standalone baseline |

[repo-api]: https://docs.github.com/en/rest/repos/repos
[ruleset-create]: https://docs.github.com/en/repositories/configuring-branches-and-merges-in-your-repository/managing-rulesets/creating-rulesets-for-a-repository
[ruleset-rules]: https://docs.github.com/en/repositories/configuring-branches-and-merges-in-your-repository/managing-rulesets/available-rules-for-rulesets
[actions-policy]: https://docs.github.com/en/actions/how-tos/administer/control-workflow-execution
[prt-default]: https://docs.github.com/en/actions/reference/security/securely-using-pull_request_target#default-policy-for-pull_request_target
[security-defaults]: https://docs.github.com/en/enterprise-cloud@latest/code-security/how-tos/secure-at-scale/configure-enterprise-security/establish-complete-coverage/create-custom-configuration

---

[↑ Back to comparison basis](#scope)
