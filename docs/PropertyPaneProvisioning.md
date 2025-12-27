# Property Pane List Provisioning

## Overview

The Process Finder Web Part includes a built-in **"Generate SharePoint Lists"** button in the property pane that allows administrators to provision the required SharePoint lists directly from the web part configuration panel.

This eliminates the need to run separate PowerShell scripts and provides a seamless deployment experience.

---

## Features

✅ **One-Click Provisioning**: Create all required lists with a single button click
✅ **Idempotent**: Safe to run multiple times - skips existing lists
✅ **Real-time Feedback**: Shows provisioning progress and results
✅ **Error Handling**: Clear error messages if provisioning fails
✅ **No External Tools Required**: Works entirely within SharePoint

---

## How to Use

### Step 1: Add Web Part to Page

1. Navigate to your SharePoint page
2. Click **Edit** to enter edit mode
3. Add the **Process Finder** web part to the page

### Step 2: Open Property Pane

1. Click the **Edit** (pencil) icon on the web part
2. The property pane will open on the right side

### Step 3: Provision Lists

1. In the **Setup** section at the top of the property pane
2. Click the **"Generate SharePoint Lists"** button
3. Wait for the provisioning to complete (typically 10-30 seconds)

### Step 4: Review Results

The button will show one of the following results:

**Success Message**:
```
✓ ProcessCatalog list created
✓ ProcessSteps list created
✓ ProcessFeedback list created
```

**Lists Already Exist**:
```
○ ProcessCatalog list already exists
○ ProcessSteps list already exists
○ ProcessFeedback list already exists
```

**Error Message**:
```
Error during provisioning: <error details>
```

---

## What Gets Created

The provisioning process creates three SharePoint lists:

### 1. ProcessCatalog
**Purpose**: Main process repository

**Columns**:
- Title (Text, Required)
- Category (Text, Required)
- Summary (Multi-line text)
- Status (Choice: Draft, Published, Archived, Required)
- Keywords (Multi-line text)
- Synonyms (Multi-line text)
- Owner (Person, Required)
- BackupOwner (Person)
- PrimaryActionType (Text)
- PrimaryActionLink (Text)
- SecondaryActions (Multi-line text)
- LastReviewedDate (Date/Time)
- ReviewIntervalDays (Number)
- UsesPerMonth (Number)
- IsFeatured (Yes/No)
- AudienceGroups (Multi-line text)
- RelatedProcesses (Multi-line text)
- ChangeLog (Multi-line text)

### 2. ProcessSteps
**Purpose**: Step-by-step instructions for processes

**Columns**:
- Title (Text, Required)
- ProcessId (Number, Required)
- StepNumber (Number, Required)
- StepTitle (Text, Required)
- StepHint (Multi-line text)

### 3. ProcessFeedback
**Purpose**: User feedback collection

**Columns**:
- Title (Text, Required)
- ProcessId (Number, Required)
- FeedbackType (Choice: Helpful, Not Helpful, Outdated, Other, Required)
- Comments (Multi-line text)
- SubmittedBy (Person)
- SubmittedDate (Date/Time)

---

## Permissions Required

To use the "Generate SharePoint Lists" button, you need:

- **Site Owner** or **Full Control** permissions on the SharePoint site
- Ability to create lists (granted to Site Owners by default)

If you don't have sufficient permissions, you'll see an error message when clicking the button.

---

## Troubleshooting

### Error: "Access denied"

**Cause**: You don't have permission to create lists on this site.

**Solution**: Contact your SharePoint administrator or site owner.

---

### Error: "List already exists"

**Cause**: The lists were already created (this is not an error).

**Solution**: No action needed. The web part will use the existing lists.

---

### Error: "Unable to add field 'FieldName'"

**Cause**: A column with that name may already exist with a different type.

**Solution**:
1. Delete the partially created list
2. Click the button again to recreate from scratch

---

### Button is disabled

**Cause**: Provisioning is already in progress.

**Solution**: Wait for the current operation to complete.

---

## Advanced Scenarios

### Re-provisioning After List Deletion

If you deleted one or more lists and want to recreate them:

1. Click the **"Generate SharePoint Lists"** button again
2. The provisioning will detect which lists are missing
3. Only the missing lists will be created

### Custom List Names

The provisioning button creates lists with default names:
- `ProcessCatalog`
- `ProcessSteps`
- `ProcessFeedback`

If you need custom list names, use one of the alternative provisioning methods:
- [PowerShell with PnP](../sharepoint/README.md#method-2-pnp-template)
- [Microsoft Graph API](../docs/GraphAPIProvisioning.md)

Then configure the custom list names in the web part property pane under the **Basic** section.

---

## Alternative Provisioning Methods

While the property pane button is the easiest method, you can also provision lists using:

### Method 1: Microsoft Graph API (Recommended for CI/CD)
```powershell
cd sharepoint
.\provision-via-graph.ps1 -SiteUrl "https://contoso.sharepoint.com/sites/processes" -UseInteractive
```

See [GraphAPIProvisioning.md](GraphAPIProvisioning.md) for details.

### Method 2: PnP PowerShell Template
```powershell
Connect-PnPOnline -Url "https://contoso.sharepoint.com/sites/processes" -Interactive
Invoke-PnPSiteTemplate -Path "./sharepoint/provisioning-template.xml"
```

See [sharepoint/README.md](../sharepoint/README.md) for details.

---

## Technical Implementation

### Architecture

The provisioning feature uses:
- **ListProvisioningService**: TypeScript service that calls SharePoint REST API
- **PropertyPaneProvisionButton**: Custom property pane control with React UI
- **SPHttpClient**: SharePoint HTTP client for authenticated API calls

### API Used

The provisioning uses SharePoint REST API endpoints:
```
GET  /_api/web/lists?$select=Title
POST /_api/web/lists
POST /_api/web/lists/getbytitle('{listname}')/fields
```

### Error Handling

All errors are caught and displayed in the property pane with:
- **Error message**: Description of what went wrong
- **Details array**: List of successfully created items before error

---

## Security Considerations

### Permissions

The provisioning runs with the **current user's permissions**. It does NOT:
- Elevate privileges
- Use app-only authentication
- Bypass SharePoint security

### Data Safety

The provisioning is **idempotent**:
- Checks if lists exist before creating
- Skips existing lists (doesn't modify or delete)
- Safe to run multiple times

### Audit Trail

SharePoint automatically tracks:
- Who created the lists (Created By field)
- When lists were created (Created date)
- All changes in SharePoint audit logs

---

## FAQs

### Q: Can I run this on a production site?
**A**: Yes, the provisioning is safe and idempotent. However, test on a dev site first.

### Q: What happens if I click the button twice?
**A**: The second click will detect existing lists and skip them. No data is lost.

### Q: Can I customize the lists after provisioning?
**A**: Yes, you can add/modify columns, views, and settings like any SharePoint list.

### Q: Will provisioning delete existing data?
**A**: No. If a list already exists, it is skipped entirely. No data is modified or deleted.

### Q: How long does provisioning take?
**A**: Typically 10-30 seconds for all three lists.

### Q: Can I provision to a different site?
**A**: No, the button provisions lists to the current site only. For multi-site deployments, use PowerShell or Graph API scripts.

---

## Best Practices

1. **Test First**: Always test provisioning on a development/test site first
2. **Check Permissions**: Ensure you have Site Owner permissions before attempting
3. **Document Changes**: If you customize lists after provisioning, document the changes
4. **Use Version Control**: Keep track of schema changes in your provisioning scripts
5. **Monitor Results**: Always review the feedback messages after clicking the button

---

## Support

For issues or questions:
- **Documentation**: See main [README.md](../README.md)
- **Issues**: Check [ISSUES-ANALYSIS.md](../ISSUES-ANALYSIS.md)
- **Provisioning**: See [sharepoint/README.md](../sharepoint/README.md)

---

**Last Updated**: December 26, 2024
**Feature**: Property Pane List Provisioning
**Status**: Production Ready
