# Tenant Access Report

Responsive React dashboard for searching one user in a Microsoft 365 tenant and reviewing access across SharePoint, Microsoft Entra groups, Teams, enterprise applications, and SSO assignments.

<img width="2774" height="1542" alt="image" src="https://github.com/user-attachments/assets/7b6e18af-3084-42aa-93bb-3ea1675a0f36" />

<img width="2774" height="1542" alt="image" src="https://github.com/user-attachments/assets/ec3339d9-8fcb-449f-9ee3-53f99e2b15e6" />



## Development

Requires Node.js 20 or later and npm.

```bash
npm install
npm run dev
```

Open `http://localhost:5173`. The project starts in demo mode so the interface can be reviewed without Azure credentials.

## Production API

Create `.env.local`:

```dotenv
VITE_DEMO_MODE=false
```

The Vite development server proxies `/api` to `http://localhost:3001`. Implement a secured backend endpoint:

```http
GET /api/tenant/access-report?profile={UPN-email-or-display-name}
```

The endpoint must return the `AccessReport` shape defined in `src/types.ts`. It should resolve the profile only within the authenticated tenant, return `404` for an unknown profile and `409` for an ambiguous display-name match, and collect all report areas in one job.

Use Microsoft Graph delegated or application permissions described in `Azure-Tenant-User-Access-Report.md`. The browser must never receive a client secret, Graph access token, certificate, or SAML credential. Authenticate the operator and authorize an application role before invoking the backend collector.

## Commands

```bash
npm run dev      # Start Vite development server
npm run build    # Type-check and create production build
npm run lint     # Run ESLint
npm run preview  # Preview the production build
```

## Security Boundary

- Restrict the API to an approved administrator group or app role.
- Validate the request tenant and never accept arbitrary Microsoft Graph URLs.
- Resolve direct and transitive group memberships.
- Report unavailable collectors as warnings instead of failing the complete report.
- Keep site, item, and sharing-link detail collection under least-privilege SharePoint permissions.
- Store the API's credentials in Key Vault or use managed identity.

See `Azure-Tenant-User-Access-Report.md` for collection commands, permission requirements, and the API response model.

## License

MIT. See `LICENSE`.
