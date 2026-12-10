# HSA Sample

Classic ASP ledger for a Health Savings Account. Two fictional people can sign in, record contributions and distributions, and see how those amounts sit against the 2025 and 2026 IRS limits.

This tree is also a scanner fixture. The record lookup, SQL text, browser storage, and `web.config` are intentionally insecure so an automated check can flag them. Do not deploy it, and do not put a real member, patient, or database password in it.

## Sign in

| Person | Username | Password | Coverage |
| --- | --- | --- | --- |
| Maria Santos | `maria.santos` | `demo` | Self-only HDHP |
| James Okonkwo | `james.okonkwo` | `demo` | Family HDHP, age-55 catch-up |

Open **Records** and look up member `m1` or `m2`, account `a1` or `a2`, and claim `c1` or `c2`.

The SSNs and diagnoses in `App_Data/seed.xml` are fake.

## Run it on IIS

Classic ASP runs on Windows with IIS. This project does not run on a Linux host.

1. Install Internet Information Services and the **ASP** feature under World Wide Web Services, Application Development Features.
2. Point a site or application at this folder. The default document is `default.asp`. Use an application pool with **No Managed Code**.
3. Give the application pool identity permission to create files in `App_Data`. The first request copies `App_Data/seed.xml` to `App_Data/hsa.xml`. **Restore sample ledger** on the profile page copies the seed back over the working file for both people.
4. Browse the site.

`Profile` stores coverage and birth year. Those two fields decide the annual limit. Employee, employer, and other-person contributions share that limit. Rollovers and trustee transfers change the cash balance and do not use the limit. A distribution cannot be larger than the cash balance.

The limits follow IRS Rev. Proc. 2024-25 (2025) and Rev. Proc. 2025-19 (2026), plus the $1,000 catch-up when age at year-end is 55 or older. The sample does not prorate by month, split a family limit across spouses, or file Form 8889.

## What a scanner should be able to flag

| Check | Where it shows up |
| --- | --- |
| SQL built by string concatenation (CWE-89) | `includes/db.asp`, `records.asp`, `sql/GetMemberClaims.sql`, `src/HsaClaimQueries.cs` |
| Record lookup from the request id with no comparison to the signed-in member (CWE-639) | `records.asp` |
| `Response.Write` of request and record text with no encoding (CWE-79) | `records.asp` |
| `DomSanitizer.bypassSecurityTrustHtml` | `client/claim-preview.ts` |
| Hardcoded database password (CWE-798) | `includes/db.asp`, `src/HsaClaimQueries.cs` |
| Member and claim details written to `localStorage` and `sessionStorage` | `records.asp` |
| Sensitive query with no read-access audit entry | `includes/db.asp`, `records.asp`, `sql/GetMemberClaims.sql` |
| Error number, source, description, and SQL text written to the page | `records.asp`, `web.config` (`customErrors`, `trace`, `scriptErrorSentToBrowser`, `httpErrors`) |
| `debug="true"`, cookies without `HttpOnly` / `Secure` / a strict `SameSite`, and no HSTS, CSP, `X-Frame-Options`, or `X-Content-Type-Options` | `web.config`, `records.asp` |

The contribution and distribution pages encode output and keep each signed-in person on their own ledger. The Records page does not.
