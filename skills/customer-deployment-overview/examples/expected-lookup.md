# Illustrative copy-ready chapter

Example Pipeline Customer

Extract the main solution to source control and use the Example release pipeline to promote changes.

Deployment approach

| Topic | Deployment information |
|---|---|
| Deployment method | Pipeline deployment |
| Repository | https://github.com/example/pipeline-customer |
| Environments | Export the main solution as unmanaged, extract it to source control and use the approved pipeline |
| Azure DevOps releases | Example project > Pipelines > Releases; release definition Example Main Release |
| Solution | Example Core |
| DEV -> UAT | DEV, UAT and PROD stages consume the same build artifact; stage advancement is manual |
| UAT -> PROD | To be confirmed |
| Pipeline | Example Azure DevOps release pipeline deploys the packaged solution |
| Manual deployment | To be confirmed |
| Dependencies | To be confirmed |
| Work-item tracking | Azure DevOps project Example and its linked work items |
| Important notes | To be confirmed |

Solutions overview

| Solution Name | Version and Type | Current environment | Deployed on | Publisher | Deployed by | Azure DevOps pipeline | Reference |
|---|---|---|---|---|---|---|---|
| Example Core | Managed in UAT and PROD | To be confirmed | To be confirmed | To be confirmed | To be confirmed | Example Azure DevOps release pipeline deploys the packaged solution | PBI: 123<br>Feedback: 456<br>#8 |
| Example Extra | To be confirmed | To be confirmed | To be confirmed | To be confirmed | To be confirmed | To be confirmed | PBI: To be confirmed<br>Feedback: To be confirmed |

Recent PRs

| Pull Request | Change | Status | Merged on | Work Item | Solution | Author |
|---|---|---|---|---|---|---|
| [#8 → main](https://github.com/example/pipeline-customer/pull/8) | Add event form validation | Merged | 18/11/2026 | PBI: 123<br>Feedback: 456 | Example Core | Example Author |

Work items in validation

| Change / Work item | PBI | Feedback | Solution | UAT / work-item status |
|---|---|---|---|---|
| Event form change | PBI: 123 | Feedback: 456 | Example Core | External Testing (work item) |

In the generated output, the known work item and PR include their URLs. Detailed deployment versions, runs and results remain in the work item.
