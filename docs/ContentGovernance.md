# Process Finder: Content Governance Guide

**For Process Owners and Content Administrators**

## Table of Contents

1. [Overview](#overview)
2. [Process Owner Responsibilities](#process-owner-responsibilities)
3. [Creating a New Process](#creating-a-new-process)
4. [Process Entry Template](#process-entry-template)
5. [Quality Guidelines](#quality-guidelines)
6. [Maintenance and Updates](#maintenance-and-updates)
7. [Content Approval Workflow](#content-approval-workflow)
8. [Best Practices](#best-practices)
9. [Common Mistakes to Avoid](#common-mistakes-to-avoid)
10. [Examples](#examples)

---

## Overview

The Process Finder is only as good as its content. As a process owner, you are responsible for ensuring your processes are:

- **Accurate**: Information is correct and current
- **Complete**: All necessary steps and details included
- **Clear**: Easy to understand for your target audience
- **Discoverable**: Properly tagged and categorized
- **Maintained**: Regularly reviewed and updated

This guide helps you create and maintain high-quality process entries.

---

## Process Owner Responsibilities

### Primary Responsibilities

1. **Content Creation**: Write clear, accurate process documentation
2. **Regular Review**: Review your processes based on the review interval (30, 60, 90, or 180 days)
3. **Update Management**: Keep processes current when policies or systems change
4. **Feedback Response**: Address user feedback reports of outdated or unhelpful content
5. **Accuracy Assurance**: Verify all links work and steps are correct

### Key Performance Indicators

Track these metrics for your processes:

- **Usage**: How many times per month is your process started?
- **Feedback Ratio**: Helpful vs. Not Helpful feedback
- **Staleness**: Days since last review
- **Reported Issues**: How many "Outdated" reports?

---

## Creating a New Process

### Step 1: Access the ProcessCatalog List

1. Navigate to your SharePoint site
2. Go to **Site Contents**
3. Open the **ProcessCatalog** list
4. Click **+ New** to create a new item

### Step 2: Fill Required Fields

| Field | Required | Example |
|-------|----------|---------|
| Title | ✅ | "Request System Access" |
| Category | ✅ | IT |
| Summary | ✅ | "Submit a request to gain access to company systems..." |
| Owner | ✅ | Your name/email |
| Status | ✅ | Draft (changes to Approved after review) |

### Step 3: Add Searchability

| Field | Purpose | Example |
|-------|---------|---------|
| Keywords | Terms users will search | access;permissions;systems;onboarding |
| Synonyms | Alternative names | starter;beginner;new employee |

**Pro Tip**: Include common misspellings in synonyms (e.g., "acces" for "access")

### Step 4: Configure Actions

Primary action (the main thing users do):

- **Type**: Form, Ticket, Page, or External
- **Link**: Full URL to the form/ticket system/page

Secondary actions (optional):

- Add as JSON array if multiple actions needed
- Example: `[{"type":"Page","label":"View Policy","url":"https://..."}]`

### Step 5: Set Maintenance Schedule

- **Review Interval**: How often should this be reviewed?
  - Critical processes: 30-60 days
  - Standard processes: 90 days
  - Rarely-changing processes: 180 days
- **Last Reviewed Date**: Set to today when creating

### Step 6: Add Steps

1. Open the **ProcessSteps** list
2. For each step in your process:
   - Link to your process (Process field)
   - Set Step Number (1, 2, 3...)
   - Write clear Step Title (action-oriented)
   - Add Step Hint (optional warnings or tips)

---

## Process Entry Template

Use this template when creating new processes:

```markdown
### Process Information

**Title**: [Clear, action-oriented title starting with a verb]
Examples: "Request System Access", "Submit Expense Reimbursement", "Apply for Leave"

**Category**: [Select one]
- HR: Hiring, benefits, time off, performance
- IT: Systems, hardware, software, access
- Finance: Expenses, purchasing, invoices, budgets
- Legal: Contracts, compliance, IP, litigation
- Operations: Facilities, supplies, vendors, logistics

**Summary**: [2-3 sentences]
- Sentence 1: What does this process do?
- Sentence 2: Who is it for?
- Sentence 3: When should it be used?

**Keywords**: [5-8 searchable terms, semicolon-separated]
Examples: access;permissions;systems;onboarding;AD;active directory

**Synonyms**: [Alternative names users might search]
Examples: starter kit;new hire;beginner guide

### Steps

**Step 1 Title**: [Action verb + object]
**Hint**: [Optional warning or tip]

**Step 2 Title**: [Next action]
**Hint**: [Helpful context]

**Step 3 Title**: [Continue...]
**Hint**: [...]

*Aim for 3-8 steps. If you have more than 10 steps, consider breaking into multiple processes.*

### Actions

**Primary Action Type**: [Form | Ticket | Page | External]
**Primary Action URL**: [Full https:// URL]

**Secondary Actions** (if needed):
- Action 1: [Label] - [URL]
- Action 2: [Label] - [URL]

### Ownership

**Owner**: [Your name and email]
**Backup Owner**: [Optional - team member who can update in your absence]
**Review Interval**: [30 | 60 | 90 | 180 days]

### Audience (Optional)

**Audience Groups**: [Semicolon-separated SharePoint group names]
Examples: All Employees;IT Department;Managers

*If left blank, process is visible to everyone with list read access.*
```

---

## Quality Guidelines

### Title Best Practices

✅ **Good Titles** (action-oriented, clear):
- "Request System Access"
- "Submit Expense Reimbursement"
- "Apply for Parental Leave"
- "Book Business Travel"
- "Report a Security Incident"

❌ **Bad Titles** (vague, passive):
- "System Access" (What about it?)
- "Expenses" (Too broad)
- "Leave" (Ambiguous)
- "Travel Policy" (Is this instructions or documentation?)
- "Security" (Too vague)

### Summary Best Practices

✅ **Good Summary**:
> "Submit a request to gain access to company systems and applications. This process covers access to email, file shares, business applications, and development tools. Required for all new employees and role changes."

Explains: What, Who, When

❌ **Bad Summary**:
> "This is for system access."

Too brief, no context.

### Keywords Best Practices

Think like your users. What would they search for?

**Example Process**: New Employee Onboarding

✅ **Good Keywords**:
```
onboarding;new hire;starter;orientation;first day;benefits;equipment;training
```

Covers:
- Official term: "onboarding"
- Common phrase: "new hire"
- Informal term: "starter"
- Related concepts: "orientation", "first day"
- Sub-processes: "benefits", "equipment"

❌ **Bad Keywords**:
```
HR;process;employee
```

Too generic, not helpful for search.

### Step Writing Best Practices

✅ **Good Steps**:

**Step 1**: Review the access request form requirements
**Hint**: You'll need your employee ID, manager's name, and the specific systems you need

**Step 2**: Complete the online access request form
**Hint**: The form takes about 5 minutes. Save frequently as sessions timeout after 20 minutes.

**Step 3**: Submit for manager approval
**Hint**: Your manager has 2 business days to approve. You'll receive an email notification.

**Step 4**: Wait for IT provisioning
**Hint**: Access is typically granted within 24 hours of approval. Check your email for credentials.

**Characteristics**:
- Clear, action-oriented
- Scannable (not walls of text)
- Include time estimates
- Warn of common issues
- Tell users what to expect

❌ **Bad Steps**:

**Step 1**: Go to the form
**Step 2**: Fill it out
**Step 3**: Submit

**Problems**:
- Too vague
- No context or hints
- Doesn't help users succeed

### Action Configuration Best Practices

✅ **Good Action Setup**:

**Primary Action Type**: Ticket
**Primary Action Label**: "Create Access Request"
**Primary Action URL**: `https://servicenow.company.com/sp?id=sc_cat_item&sys_id=abc123`

**Why it works**:
- Clear label tells users what will happen
- Direct link to the exact form, not homepage
- Type matches the actual action

❌ **Bad Action Setup**:

**Primary Action Type**: External
**Primary Action Label**: "Click here"
**Primary Action URL**: `https://servicenow.company.com`

**Problems**:
- Generic label
- Link to homepage (users have to hunt for the form)
- Wrong type (should be Ticket)

---

## Maintenance and Updates

### Regular Review Schedule

Every review interval, you should:

1. **Verify Links**: Click all action links to ensure they still work
2. **Check Steps**: Walk through the process yourself or with a test user
3. **Review Feedback**: Check the ProcessFeedback list for your process
4. **Update Content**: Fix any outdated information
5. **Update Review Date**: Set "Last Reviewed Date" to today

### Triggering Updates

Update your process when:

- **System changes**: New form URL, different ticket system
- **Policy changes**: New approval requirements, different procedures
- **User feedback**: Multiple "Outdated" reports or low helpful ratings
- **Low usage**: Process has <10 uses/month but should be higher (might need better keywords)
- **Organizational changes**: Owner leaves, team restructures

### Change Log Best Practice

When making significant updates, document them in the **Change Log** field:

✅ **Good Change Log**:
```
Dec 15, 2024: Updated approval process to include finance review for amounts over $5,000. Added Step 4 for budget code entry.

Oct 3, 2024: Changed ticket system URL from ServiceNow to Jira Service Desk. No process changes.
```

This helps users understand what's new and why.

---

## Content Approval Workflow

### Approval Process

1. **Draft**: You create the process with Status = "Draft"
2. **Pending Review**: Submit for approval (change Status to "Pending Review")
3. **Approved**: Admin/reviewer approves and changes Status to "Approved"
4. **Published**: Process now appears in search results

### Approval Checklist

Before submitting for approval, verify:

- [ ] Title is clear and action-oriented
- [ ] Summary answers what, who, when
- [ ] Keywords include 5-8 relevant terms
- [ ] At least 3 steps defined in ProcessSteps list
- [ ] Primary action link tested and works
- [ ] Owner and review interval set
- [ ] All required fields filled
- [ ] Spelling and grammar checked

### Deprecating Processes

When a process is no longer used:

1. Change Status to "Deprecated"
2. Add note in Summary: "This process is no longer in use. See [Alternative Process] instead."
3. Optionally link to replacement in Related Processes
4. After 90 days with no usage, archive or delete

---

## Best Practices

### Make It Scannable

Users won't read walls of text. Use:

- **Short sentences**: One idea per sentence
- **Bullets and lists**: Break up long paragraphs
- **Numbers**: "3 business days" not "a few days"
- **Bold for emphasis**: **Important** or **Warning**

### Use Plain Language

Write for your audience, not for legal or technical perfection.

✅ **Good** (plain language):
> "Fill in the form. Your manager will review it within 2 days."

❌ **Bad** (jargon-heavy):
> "Complete the requisite documentation. The approval authority will adjudicate the request within the prescribed timeframe."

### Think Mobile

Many users will access this on their phones. Ensure:

- Summaries are 2-3 sentences max (readable on small screens)
- Steps are numbered and clear
- Links open in new tabs (use Primary Action)

### Link Directly, Not to Homepages

❌ **Bad**: `https://servicenow.company.com`
(Users have to hunt for the right form)

✅ **Good**: `https://servicenow.company.com/sp?id=sc_cat_item&sys_id=abc123`
(Takes users exactly where they need to go)

### Include Timelines

Users want to know "how long will this take?"

Include in steps or hints:
- "Form takes 5 minutes to complete"
- "Approval typically within 2 business days"
- "Hardware ships in 3-5 business days"

### Test with Real Users

Before publishing:
1. Ask a colleague (who doesn't know the process) to follow your steps
2. Watch where they get confused
3. Revise based on their feedback

---

## Common Mistakes to Avoid

### Mistake 1: Overly Technical Language

**Problem**: "Initiate the AD account provisioning workflow via the IAM portal"

**Fix**: "Request access to company systems through the IT portal"

### Mistake 2: Missing Prerequisites

**Problem**: Steps start with "Fill in the form" but don't mention you need your employee ID first

**Fix**: Add Step 1: "Gather required information: employee ID, manager's name, cost center"

### Mistake 3: No Error Handling

**Problem**: Steps assume everything goes perfectly

**Fix**: Add hints like "If you don't receive approval in 2 days, contact your manager directly"

### Mistake 4: Generic Keywords

**Problem**: Keywords like "form;process;request" (too common)

**Fix**: Specific keywords like "hardware;laptop;equipment;IT request"

### Mistake 5: Broken Links

**Problem**: Links go to old system or 404 errors

**Fix**: Test all links regularly, update in Primary Action URL field

### Mistake 6: Too Many Steps

**Problem**: 20-step process is overwhelming

**Fix**: Break into multiple related processes, link via Related Processes field

---

## Examples

### Example 1: Well-Written Process

**Title**: Request System Access

**Category**: IT

**Summary**:
> Submit a request to gain access to company systems and applications. Required for all new employees and whenever you need access to additional systems. Average approval time is 1-2 business days.

**Keywords**: `access;permissions;systems;onboarding;AD;active directory;network;login`

**Synonyms**: `starter;new hire;beginner;access rights`

**Steps**:

**1. Gather required information**
- Hint: You'll need your employee ID (on your badge), manager's name, and specific systems you need access to

**2. Complete the access request form**
- Hint: Form takes about 5 minutes. Be specific about which systems you need (e.g., "Salesforce" not "CRM")

**3. Submit for manager approval**
- Hint: Your manager will receive an email and has 48 hours to approve. Follow up if no response.

**4. Wait for IT provisioning**
- Hint: Access is granted within 24 hours of approval. You'll receive login credentials via email.

**5. Test your access**
- Hint: Log in to verify access works. Contact IT Help Desk if you have issues: ext. 5555

**Primary Action**:
- Type: Ticket
- URL: `https://servicenow.company.com/access-request?category=new`

**Review Interval**: 90 days

**Owner**: IT-HelpDesk@company.com

---

### Example 2: Process with Related Processes

**Title**: Business Travel Booking

**Category**: Finance

**Summary**:
> Book business travel including flights, hotels, and rental cars. All travel must follow corporate travel policy and use approved vendors for reimbursement eligibility.

**Keywords**: `travel;flights;hotels;booking;trip;business;conference`

**Synonyms**: `journey;airfare;lodging;accommodation`

**Related Processes** (IDs):
- 2 (Expense Reimbursement)
- 15 (Corporate Credit Card Request)

**Why this works**: Users booking travel will likely need to expense it or use a corporate card, so we link those processes.

---

## Summary Checklist

Use this checklist for every process you create or update:

### Content Quality
- [ ] Title starts with action verb
- [ ] Summary explains what, who, when
- [ ] 5-8 relevant keywords
- [ ] Synonyms include common alternatives
- [ ] 3-8 clear, scannable steps
- [ ] Steps include helpful hints
- [ ] Timelines specified where relevant

### Technical Setup
- [ ] Category selected
- [ ] Owner assigned
- [ ] Backup owner (optional but recommended)
- [ ] Primary action configured
- [ ] Primary action URL tested
- [ ] Review interval set appropriately
- [ ] Last reviewed date is current

### Discoverability
- [ ] Keywords match common search terms
- [ ] Related processes linked (if applicable)
- [ ] Audience groups set (if restricted)
- [ ] Status set to "Pending Review" for approval

### Maintenance
- [ ] Calendar reminder set for next review
- [ ] Process tested end-to-end
- [ ] All links verified working
- [ ] Feedback reviewed and addressed

---

**Questions?**

Contact the Process Finder administrators or your department's process coordinator for help.

**Document Version**: 1.0
**Last Updated**: December 2024
