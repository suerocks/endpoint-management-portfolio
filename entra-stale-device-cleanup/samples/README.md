# Sample output (100% synthetic)

**This page is 100% synthetic example data.** Device names, IDs, organizational units, reviewer names, and counts are placeholders for a fictional Contoso tenant. Nothing here comes from a live directory.

Use it to preview what `List-StaleDevices.ps1` writes: a PDF summary by join type, and an approval workbook that stakeholders mark Yes or No.

## Summary by Join Type

Columns match the PDF summary from `List-StaleDevices.ps1`.

| Join type | Stale | Autopilot | Never signed in | Keep | Review | Candidates |
|---|---:|---:|---:|---:|---:|---:|
| EntraHybridJoined | 8 | 1 | 2 | 2 | 1 | 5 |
| EntraJoined | 6 | 2 | 1 | 1 | 2 | 3 |
| EntraRegistered | 3 | 0 | 1 | 1 | 0 | 2 |
| Other | 2 | 0 | 1 | 0 | 0 | 2 |
| **Total** | **19** | **3** | **5** | **4** | **3** | **12** |

- **Keep:** stale in Entra, still active in Intune, AD, or Autopilot.
- **Review:** Autopilot object with no recent hardware activity, or no matching Autopilot record.
- **Candidates:** no recent activity in any checked system. These rows go to the approval workbook.

## Approval workbook excerpts

Candidate sheets default to `Approve = Yes`. The Autopilot-Review sheet defaults to `Approve = No`. Reviewers edit only Approve, ReviewedBy, and Comments.

### Hybrid-Candidates

| Approve | ReviewedBy | Comments | DisplayName | DeviceId | TrustType | InAD | ADOU | Recommendation |
|---|---|---|---|---|---|---|---|---|
| Yes | A. Reviewer | Retired laptop; no Intune, AD, or Entra activity in the stale window. | CONTOSO-LT-01 | 00000000-0000-0000-0000-000000000001 | ServerAd | True | OU=Laptops,DC=contoso,DC=com | Candidate |
| No | B. Reviewer | Seasonal loaner. Keep through the next lending cycle. | CONTOSO-DT-04 | 00000000-0000-0000-0000-000000000002 | ServerAd | True | OU=Workstations,DC=contoso,DC=com | Candidate |
| Yes | A. Reviewer | Hybrid object is gone from AD; Entra record should clear on the next sync. | CONTOSO-VM-02 | 00000000-0000-0000-0000-000000000004 | ServerAd | False |  | Candidate - not in AD (should clear on sync) |

`CONTOSO-LT-01` is a normal hybrid candidate. `CONTOSO-DT-04` is a stakeholder exception (seasonal/loaner). `CONTOSO-VM-02` is a hybrid candidate not found in AD.

### Cloud-Candidates

| Approve | ReviewedBy | Comments | DisplayName | DeviceId | TrustType | InAD | Recommendation |
|---|---|---|---|---|---|---|---|
| Yes | A. Reviewer | Entra-joined laptop replaced; no recent sign-in or Intune sync. | CONTOSO-LT-12 | 00000000-0000-0000-0000-000000000005 | AzureAd |  | Candidate |

### Autopilot-Review

| Approve | ReviewedBy | Comments | DisplayName | DeviceId | TrustType | AutopilotSerial | Recommendation |
|---|---|---|---|---|---|---|---|
| No |  |  | CONTOSO-AP-09 | 00000000-0000-0000-0000-000000000003 | AzureAd | CONTOSO-SN-AP09 | Review - Autopilot hardware may be retired |

`CONTOSO-AP-09` stays `Approve = No` by default so Autopilot hardware is protected until a reviewer confirms it is retired.
