# Provisioning with Microsoft Graph API

This guide explains how to provision the Process Finder SharePoint lists using Microsoft Graph API instead of PnP provisioning templates.

## Why Use Graph API?

**Advantages:**
- ✅ Modern, Microsoft-supported approach
- ✅ Works with any authentication method (user, app-only, certificate)
- ✅ Cross-platform (Windows, Mac, Linux)
- ✅ Can be integrated into CI/CD pipelines
- ✅ No dependency on PnP PowerShell

**Use Cases:**
- Automated deployments
- Multi-tenant solutions
- DevOps integration
- Programmatic provisioning

---

## Prerequisites

### Option 1: PowerShell Script

**Requirements:**
- PowerShell 7+ (recommended) or Windows PowerShell 5.1
- Microsoft.Graph PowerShell module
- SharePoint Online admin access

**Installation:**
```powershell
# Install PowerShell 7 (if needed)
winget install Microsoft.PowerShell

# Install Microsoft.Graph module
Install-Module -Name Microsoft.Graph -Scope CurrentUser
```

### Option 2: TypeScript/Node.js Script

**Requirements:**
- Node.js 18+
- TypeScript
- @microsoft/microsoft-graph-client package

**Installation:**
```bash
npm install --save-dev @microsoft/microsoft-graph-client @microsoft/microsoft-graph-types ts-node
```

---

## Method 1: PowerShell with Interactive Auth

This is the **easiest method** for manual deployments.

### Step 1: Run the Script

```powershell
.\sharepoint\provision-via-graph.ps1 `
    -SiteUrl "https://contoso.sharepoint.com/sites/processes" `
    -UseInteractive
```

### Step 2: Authenticate

- A browser window will open
- Sign in with your Microsoft 365 account
- Consent to permissions: `Sites.ReadWrite.All`
- Close the browser when prompted

### Step 3: Verify

The script will:
1. Connect to Microsoft Graph
2. Get your SharePoint site
3. Create three lists:
   - ProcessCatalog (with 17 columns)
   - ProcessSteps (with 4 columns + lookup)
   - ProcessFeedback (with 3 columns)
4. Display success messages

**Expected Output:**
```
Connecting to Microsoft Graph...
Getting SharePoint site...
✓ Site found: Processes

Creating list: ProcessCatalog...
  ✓ List created successfully
    Adding column: Category...
      ✓ Column added
    [... more columns ...]

Creating list: ProcessSteps...
  ✓ List created successfully

Creating list: ProcessFeedback...
  ✓ List created successfully

Creating lookup column in ProcessSteps...
  ✓ Lookup column created

========================================
Provisioning Complete!
========================================

Lists created:
  ✓ ProcessCatalog
  ✓ ProcessSteps
  ✓ ProcessFeedback
```

---

## Method 2: PowerShell with App-Only Auth

For **automated deployments** and **CI/CD pipelines**.

### Step 1: Register Azure AD App

1. Go to [Azure Portal](https://portal.azure.com) > Azure Active Directory > App registrations
2. Click **New registration**
3. Name: `Process Finder Provisioning`
4. Supported account types: **Accounts in this organizational directory only**
5. Click **Register**

### Step 2: Configure Permissions

1. Go to **API permissions**
2. Click **Add a permission**
3. Choose **Microsoft Graph** > **Application permissions**
4. Add: `Sites.ReadWrite.All`
5. Click **Grant admin consent**

### Step 3: Create Client Secret

1. Go to **Certificates & secrets**
2. Click **New client secret**
3. Description: `Process Finder Provisioning`
4. Expires: Choose duration (12 months recommended)
5. Click **Add**
6. **Copy the secret value immediately** (you can't see it again)

### Step 4: Get App Details

You'll need:
- **Application (client) ID**: From app overview page
- **Directory (tenant) ID**: From app overview page
- **Client secret**: From step 3

### Step 5: Run with App Credentials

```powershell
# Set environment variables (more secure than command line)
$env:AZURE_CLIENT_ID = "your-app-id"
$env:AZURE_TENANT_ID = "your-tenant-id"
$env:AZURE_CLIENT_SECRET = "your-client-secret"

# Run provisioning
.\sharepoint\provision-via-graph.ps1 `
    -SiteUrl "https://contoso.sharepoint.com/sites/processes" `
    -TenantId $env:AZURE_TENANT_ID
```

---

## Method 3: TypeScript/Node.js

For **integration with SPFx** or **custom Node.js apps**.

### Step 1: Install Dependencies

```bash
npm install @microsoft/microsoft-graph-client @microsoft/microsoft-graph-types
npm install --save-dev ts-node @types/node
```

### Step 2: Get Access Token

You need an access token with `Sites.ReadWrite.All` scope. Options:

**A. Using MSAL (for SPFx or web apps):**

```typescript
import { PublicClientApplication } from '@azure/msal-browser';

const msalConfig = {
  auth: {
    clientId: 'your-app-id',
    authority: 'https://login.microsoftonline.com/your-tenant-id'
  }
};

const msalInstance = new PublicClientApplication(msalConfig);

const tokenResponse = await msalInstance.acquireTokenSilent({
  scopes: ['https://graph.microsoft.com/Sites.ReadWrite.All']
});

const accessToken = tokenResponse.accessToken;
```

**B. Using Device Code Flow (for CLI):**

```typescript
import { DeviceCodeCredential } from '@azure/identity';
import { Client } from '@microsoft/microsoft-graph-client';
import { TokenCredentialAuthenticationProvider } from '@microsoft/microsoft-graph-client/authProviders/azureTokenCredentials';

const credential = new DeviceCodeCredential({
  tenantId: 'your-tenant-id',
  clientId: 'your-app-id'
});

const authProvider = new TokenCredentialAuthenticationProvider(credential, {
  scopes: ['https://graph.microsoft.com/.default']
});

const client = Client.initWithMiddleware({ authProvider });
```

### Step 3: Run Provisioning

**From command line:**
```bash
ts-node sharepoint/provision-via-graph.ts \
  --siteUrl="https://contoso.sharepoint.com/sites/processes" \
  --token="your-access-token"
```

**In your code:**
```typescript
import { provisionProcessFinderLists } from './sharepoint/provision-via-graph';

async function deploy() {
  const siteUrl = 'https://contoso.sharepoint.com/sites/processes';
  const accessToken = await getAccessToken(); // Your auth logic

  await provisionProcessFinderLists(siteUrl, accessToken);
}

deploy();
```

---

## Method 4: CI/CD Pipeline (Azure DevOps / GitHub Actions)

### Azure DevOps Pipeline

```yaml
trigger:
  branches:
    include:
      - main

pool:
  vmImage: 'ubuntu-latest'

variables:
  - group: ProcessFinder-Secrets  # Contains AZURE_CLIENT_ID, AZURE_CLIENT_SECRET, AZURE_TENANT_ID

steps:
  - task: PowerShell@2
    displayName: 'Provision SharePoint Lists'
    inputs:
      targetType: 'filePath'
      filePath: '$(Build.SourcesDirectory)/sharepoint/provision-via-graph.ps1'
      arguments: >
        -SiteUrl "https://contoso.sharepoint.com/sites/processes"
        -TenantId $(AZURE_TENANT_ID)
      pwsh: true
    env:
      AZURE_CLIENT_ID: $(AZURE_CLIENT_ID)
      AZURE_CLIENT_SECRET: $(AZURE_CLIENT_SECRET)
```

### GitHub Actions

```yaml
name: Provision Process Finder Lists

on:
  workflow_dispatch:
    inputs:
      siteUrl:
        description: 'SharePoint site URL'
        required: true
        default: 'https://contoso.sharepoint.com/sites/processes'

jobs:
  provision:
    runs-on: ubuntu-latest

    steps:
      - uses: actions/checkout@v3

      - name: Install PowerShell modules
        run: |
          Install-Module -Name Microsoft.Graph -Scope CurrentUser -Force
        shell: pwsh

      - name: Provision Lists
        run: |
          ./sharepoint/provision-via-graph.ps1 `
            -SiteUrl "${{ github.event.inputs.siteUrl }}" `
            -TenantId "${{ secrets.AZURE_TENANT_ID }}"
        shell: pwsh
        env:
          AZURE_CLIENT_ID: ${{ secrets.AZURE_CLIENT_ID }}
          AZURE_CLIENT_SECRET: ${{ secrets.AZURE_CLIENT_SECRET }}
```

---

## Troubleshooting

### Error: "Insufficient privileges"

**Cause**: User or app doesn't have `Sites.ReadWrite.All` permission

**Solution**:
- For interactive: Use a SharePoint admin account
- For app-only: Ensure app has `Sites.ReadWrite.All` and admin consented

### Error: "List already exists"

**Behavior**: Script skips existing lists

**If you want to recreate**:
1. Manually delete the lists from SharePoint
2. Re-run the script

### Error: "Site not found"

**Cause**: Incorrect site URL format

**Solution**: Verify URL format:
- ✅ Correct: `https://contoso.sharepoint.com/sites/processes`
- ❌ Incorrect: `https://contoso.sharepoint.com/sites/processes/`
- ❌ Incorrect: `https://contoso-admin.sharepoint.com/`

### Error: "Cannot create lookup column"

**Cause**: ProcessCatalog list doesn't exist yet

**Solution**: The script creates lists in order, so this shouldn't happen. If it does:
1. Verify ProcessCatalog was created
2. Re-run the script (it will skip ProcessCatalog and retry ProcessSteps)

---

## Comparison: Graph API vs PnP Templates

| Feature | Graph API | PnP Templates |
|---------|-----------|---------------|
| **Auth Methods** | All (user, app, cert) | Limited to PnP auth |
| **Cross-platform** | ✅ Yes | ⚠️ PowerShell dependent |
| **CI/CD Ready** | ✅ Yes | ⚠️ Requires PnP module |
| **Modern API** | ✅ Yes | ⚠️ Older approach |
| **Complexity** | Higher (more code) | Lower (declarative XML) |
| **Flexibility** | ✅ Programmatic | ⚠️ Template-based |
| **Error Handling** | ✅ Granular | ⚠️ All-or-nothing |
| **Microsoft Support** | ✅ Official | Community-driven |

**Recommendation**:
- **Manual deployments**: Use Graph API PowerShell (easier to troubleshoot)
- **Automated deployments**: Use Graph API with app-only auth
- **Simple one-time setup**: Either approach works

---

## Advanced: Bulk Tenant Deployment

To provision lists across **multiple sites**:

```powershell
# Define your sites
$sites = @(
    "https://contoso.sharepoint.com/sites/hr",
    "https://contoso.sharepoint.com/sites/it",
    "https://contoso.sharepoint.com/sites/finance"
)

# Connect once
Connect-MgGraph -Scopes "Sites.ReadWrite.All" -NoWelcome

# Provision each site
foreach ($site in $sites) {
    Write-Host "`nProvisioning: $site" -ForegroundColor Cyan
    .\sharepoint\provision-via-graph.ps1 -SiteUrl $site -UseInteractive
}

Disconnect-MgGraph
```

---

## Security Best Practices

1. **Use Managed Identities** in Azure (if running in Azure)
2. **Rotate client secrets** regularly (90 days recommended)
3. **Store secrets in Azure Key Vault** or GitHub Secrets
4. **Never commit credentials** to source control
5. **Use least-privilege permissions** (only Sites.ReadWrite.All, not Sites.FullControl.All)
6. **Audit app usage** via Azure AD sign-in logs

---

## Next Steps

After provisioning:

1. **Import sample data**:
   ```powershell
   .\sharepoint\Import-ProcessData.ps1 -SiteUrl "https://contoso.sharepoint.com/sites/processes"
   ```

2. **Set list permissions**:
   - ProcessCatalog: Read for all users, Contribute for process owners
   - ProcessSteps: Read for all
   - ProcessFeedback: Contribute for all

3. **Enable content approval** (optional):
   - ProcessCatalog > List settings > Versioning settings > Content Approval: Yes

4. **Deploy web part**:
   ```bash
   npm run package-solution
   # Upload to App Catalog
   ```

---

## Reference

- [Microsoft Graph Sites API](https://learn.microsoft.com/en-us/graph/api/resources/site)
- [Microsoft Graph Lists API](https://learn.microsoft.com/en-us/graph/api/resources/list)
- [Graph API Permissions](https://learn.microsoft.com/en-us/graph/permissions-reference)
- [MSAL Authentication](https://learn.microsoft.com/en-us/azure/active-directory/develop/msal-overview)

---

**Document Version**: 1.0
**Last Updated**: December 2024
