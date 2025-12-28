# Process Finder

## Summary

The Process Finder Web Part helps users discover, navigate, and manage business processes within an organization. It provides a rich, responsive interface with search, filtering, and categorization capabilities, offering both grid and list views.

![Process Finder](./assets/screenshot.png)

## Used SharePoint Framework Version

![version](https://img.shields.io/badge/version-1.22.1-green.svg)

## Applies to

- [SharePoint Framework](https://aka.ms/spfx)
- [Microsoft 365 tenant](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/set-up-your-developer-tenant)

> Get your own free development tenant by subscribing to [Microsoft 365 developer program](http://aka.ms/o365devprogram)

## Prerequisites

- Node.js v18.17.1 or higher (v18 LTS recommended)
- SharePoint Online tenant with App Catalog

## Solution

| Solution             | Author(s)          |
| -------------------- | ------------------ |
| react-process-finder | Nicolas Kheirallah |

## Version history

| Version | Date              | Comments        |
| ------- | ----------------- | --------------- |
| 2.0.0   | December 28, 2025 | Initial release |

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

---

## Minimal path to awesome

- Clone this repository
- Ensure that you are at the solution folder
- In the command-line run:
  - `npm install`
  - `gulp serve`

> This sample can also be opened with [VS Code Remote Development](https://code.visualstudio.com/docs/remote/remote-overview). Visit https://aka.ms/spfx-devcontainer for more information.

## Features

This web part illustrates the following concepts:

- Building a responsive, accessible SPFx web part with Fluent UI
- Server-side search and filtering with SharePoint REST API
- User personalization (favorites, pins, recently viewed)
- Integration with PnP SPFx Controls (LivePersona)
- Dynamic grid layouts with CSS Grid
- Theming support with SharePoint theme colors

### Key Capabilities

| Feature                   | Description                                                                                           |
| ------------------------- | ----------------------------------------------------------------------------------------------------- |
| **Search & Filter**       | Real-time search by title or keywords, with filters for Categories (HR, IT, Finance, etc.) and Status |
| **Responsive Views**      | Toggle between Grid and List views. Supports single-column layouts for narrow zones                   |
| **Process Details**       | View detailed process steps with rich text descriptions                                               |
| **Personalization**       | Pin frequently used processes and favorite items for quick access                                     |
| **User Integration**      | Hover over Process Owners to see their Live Persona card                                              |
| **Dynamic Configuration** | Configure grid columns and display settings via Web Part Properties                                   |

## Web Part Properties

| Property               | Type    | Description                                      |
| ---------------------- | ------- | ------------------------------------------------ |
| List Name              | string  | Name of the SharePoint list containing processes |
| Grid Columns           | choice  | Number of columns (Auto, 1, 2, 3, 4)             |
| Enable Recently Viewed | boolean | Show recently viewed processes section           |
| Enable Pinned          | boolean | Show pinned processes section                    |
| Primary Color          | color   | Theme primary color                              |
| Background Color       | color   | Theme background color                           |

## Help

We do not support samples, but this community is always willing to help, and we want to improve these samples. We use GitHub to track issues and requests.

If you encounter any issues while using this sample, [create a new issue](https://github.com/pnp/sp-dev-fx-webparts/issues/new?assignees=&labels=Needs%3A+Triage+%3Amag%3A%2Ctype%3Abug-suspected%2Csample%3A%20react-process-finder&template=bug-report.yml&sample=react-process-finder&authors=@nicholaskheirallah&title=react-process-finder%20-%20).

For questions regarding this sample, [create a new question](https://github.com/pnp/sp-dev-fx-webparts/issues/new?assignees=&labels=Needs%3A+Triage+%3Amag%3A%2Ctype%3Aquestion%2Csample%3A%20react-process-finder&template=question.yml&sample=react-process-finder&authors=@nicholaskheirallah&title=react-process-finder%20-%20).

Finally, if you have an idea for improvement, [make a suggestion](https://github.com/pnp/sp-dev-fx-webparts/issues/new?assignees=&labels=Needs%3A+Triage+%3Amag%3A%2Ctype%3Aenhancement%2Csample%3A%20react-process-finder&template=suggestion.yml&sample=react-process-finder&authors=@nicholaskheirallah&title=react-process-finder%20-%20).

<img src="https://m365-visitor-stats.azurewebsites.net/sp-dev-fx-webparts/samples/react-process-finder" />
