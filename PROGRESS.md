# OnboardPilot — Engineering Progress

## Status: v1.0.0 Release Candidate

---

## Completed (2026-11-23)

- **PS7 syntax validation**: 0 parse errors (PowerShell 7 parser)
- **Credential/sensitive data scan**: CLEAN — no hardcoded creds, no employer refs, no GUIDs
- **Fix 10 applied**: Removed erroneous pre-license mailbox poll from Section 6. Mailbox
  cannot provision before an M365 license is assigned; the poll belongs exclusively in Section 9.
- **`#Requires` updated**: 5.1 → 7.0 (PS7-only product)
- **README rewritten**: Correct requirements (PS7, Graph module), accurate config table
  (removed stale AdobeGroupDN/CodeTwoGroupDN vars), updated preflight list (check 7 is now
  Graph connectivity), full workflow documentation for Entra/license/mailbox steps.

## Lab Validation Evidence

- **2026-11-22 live test**: alex.rivera created in AD, BA-AllStaff and BA-IT-Admins assigned.
  Log: `C:\Scripts\Logs\OnboardPilot\OnboardPilot-20261122-174743.log`
- Sections 7–9 (EXO DLs, Entra sync, license, mailbox) need a live cloud run with Graph/EXO
  sessions active (alex.rivera account still in AD; reuse for demo).

## Demonstration Checklist

Before recording:
1. `Connect-ExchangeOnline` on AI-LAB1
2. `Connect-MgGraph -Scopes "User.Read.All","Directory.ReadWrite.All"` on AI-LAB1
3. If alex.rivera already has an M365 license/mailbox, create a second test user (e.g. Jamie Chen)
   to show the full Entra + mailbox workflow.
4. Run: `.\Invoke-OnboardPilot.ps1 -PreflightOnly` — confirm all checks green
5. Run: `.\Invoke-OnboardPilot.ps1` — live provisioning

## Git History (committed)

| SHA | Message |
|-----|---------|
| 53b1ece | fix: pattern detector now reads existing users GivenName+Surname |
| ffa83e2 | fix: cosmetic log message escaping for UseADConnect=false lines |
| 15b035c | fix: use .NET AppendAllText for log writes so audit log persists during -WhatIf |
| cbf15f9 | config: apply BA lab values |
| 759b055 | Initial commit |
