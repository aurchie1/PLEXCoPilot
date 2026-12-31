# PLEX

A work queue for VA rating claims at the GAP and authorization (AUTH) stages, built on GCC Power Platform with **standard connectors only**.

Employees request their next claim and record what they did with it. Managers monitor the station, correct assignments and review history.

## Features

- **Pick next claim:** GAP, self-auth, authorization and concurrence requests, assigned by priority bucket and employee qualifications. A veteran's other eligible claims are assigned together.
- **Leases:** claims not actioned in time return to the queue.
- **Import:** loads the work queue CSV export from the app.
- **Dashboard:** station target, pace clock and counts by team. Teams come from the user list, so they can change at any time.
- **Management screens:** reports, audit log, corrections and reassignment, and station configuration, shown to members of one Microsoft 365 group.

## Documentation

| For | Documents |
|---|---|
| Employees | [SOP](docs/employee-sop.md) ([PDF](docs/employee-sop.pdf)), [Manual](docs/employee-manual.md) ([PDF](docs/employee-manual.pdf)) |
| Managers | [SOP](docs/manager-sop.md) ([PDF](docs/manager-sop.pdf)), [Manual](docs/manager-manual.md) ([PDF](docs/manager-manual.pdf)) |
| Administrators | [Deployment guide](docs/deployment-guide.md) ([PDF](docs/deployment-guide.pdf)) |
| Developers | [App behavior](solution/powerapp/README.md), [SharePoint REST API (draft)](docs/api.md), [Future multi-app design](docs/multi-app-roadmap.md) |

## Repository layout

| Path | Contents |
|---|---|
| `solution/powerapp/` | Canvas app screen sources (`*.pa.yaml`) |
| `solution/flows/build.mjs` | Source of the eight Power Automate flows (version 1.0.0.19) |
| `solution/flows/build.test.mjs` | Flow tests against a mock SharePoint |
| `solution/sharepoint/` | List provisioning and import scripts |
| `solution/engine/` | Reference implementation of the assignment rules |
| `solution/agent/` | Microsoft 365 Copilot agent (parked; needs premium flows) |
| `buildDocuments/` | Assignment rules |

`solution/flows/*.flow.json` are early design specs, not importable flows.

## Build and test

Requires Node.js.

```powershell
cd solution\flows
node --test build.test.mjs ..\engine\engine.test.mjs
node build.mjs
```

The build writes the importable solution to `solution\flows\dist\`. To provision the lists, pack the app and publish, follow the [deployment guide](docs/deployment-guide.md).

## Status

- Flow tests pass against a mock SharePoint. This does not prove behavior in the tenant.
- The Reports and Audit log screens have not yet been verified in Power Apps Studio.
- Employees need edit access to the user and claim lists, and claim data may include Social Security numbers. Review [permissions](docs/deployment-guide.md#3-permissions) and get privacy approval before rollout.

Do not commit work queue exports or other CSV files: they contain personal information.
