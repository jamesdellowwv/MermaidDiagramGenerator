
# Mermaid Diagram Generator


## Summary


Mermaid Diagram Generator is a SharePoint Framework (SPFx) web part solution that enables users to create and render [Mermaid](https://mermaid-js.github.io/mermaid/#/) diagrams directly within SharePoint pages. This solution requires and works with the Microsoft 365 Copilot API, leveraging AI to generate diagrams based on the text content of the current page. It empowers users to visualize flowcharts, sequence diagrams, class diagrams, and more, using simple text-based definitions automatically extracted or summarized from page content. The solution is ideal for technical documentation, process mapping, and collaborative diagramming within Microsoft 365 environments.

Key features:
- Requires and integrates with the Microsoft 365 Copilot API
- Automatically generates diagrams from the text in the current SharePoint page
- Supports a wide range of Mermaid diagram types (flowcharts, sequence, class, state, and more)
- Live preview and editing of diagrams
- Seamless integration with SharePoint modern pages
- User-friendly interface for both technical and non-technical users

## Project Origin

This project is based on the js-mermaid-diagram sample from the Microsoft 365 Patterns and Practices (PnP) community.

[View the original sample on GitHub](https://github.com/pnp/sp-dev-fx-webparts/tree/main/samples/js-mermaid-diagram)


## Used SharePoint Framework Version

![version](https://img.shields.io/badge/version-1.22.1-green.svg)

## Applies to

- [SharePoint Framework](https://aka.ms/spfx)
- [Microsoft 365 tenant](https://docs.microsoft.com/sharepoint/dev/spfx/set-up-your-developer-tenant)

> Get your own free development tenant by subscribing to [Microsoft 365 developer program](http://aka.ms/o365devprogram)



## Prerequisites

To use this solution, you need:
- A Microsoft 365 tenant with SharePoint Online
- Permissions to add and configure SPFx web parts
- Access to the Microsoft 365 Copilot API (with appropriate licensing and admin consent)


## Solution

| Solution                  | Author(s)                                               |
| ------------------------- | ------------------------------------------------------- |
| MermaidDiagramGenerator   | James Dellow, WebVine Consulting Pty Ltd                |


## Version history

| Version | Date             | Comments        |
| ------- | ---------------- | --------------- |
| 1.1     | March 11, 2026 | Initial release |


## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

---

## Minimal Path to Awesome

- Clone this repository
- Ensure that you are at the solution folder
- in the command-line run:
  - `npm install -g @rushstack/heft`
  - `npm install`
  - `heft start`

> Include any additional steps as needed.

Other build commands can be listed using `heft --help`.


## Features

The Mermaid Diagram Generator web part provides the following features:

- Integration with the Microsoft 365 Copilot API to analyze and extract key information from the current SharePoint page
- Automatic generation of Mermaid diagrams based on page content, including flowcharts, sequence diagrams, class diagrams, and more
- Live preview and editing of Mermaid diagram definitions within the web part
- Support for a wide range of Mermaid diagram types
- Seamless integration with SharePoint modern pages for easy insertion and configuration
- User-friendly interface suitable for both technical and non-technical users

This extension demonstrates:
- AI-powered content extraction and visualization in SharePoint
- Advanced use of the Microsoft 365 Copilot API within SPFx solutions
- Dynamic diagram rendering using the Mermaid.js library

> Share your web part with others through Microsoft 365 Patterns and Practices program to get visibility and exposure. More details on the community, open-source projects and other activities from http://aka.ms/m365pnp.

## References

- [Getting started with SharePoint Framework](https://docs.microsoft.com/sharepoint/dev/spfx/set-up-your-developer-tenant)
- [Building for Microsoft teams](https://docs.microsoft.com/sharepoint/dev/spfx/build-for-teams-overview)
- [Use Microsoft Graph in your solution](https://docs.microsoft.com/sharepoint/dev/spfx/web-parts/get-started/using-microsoft-graph-apis)
- [Publish SharePoint Framework applications to the Marketplace](https://docs.microsoft.com/sharepoint/dev/spfx/publish-to-marketplace-overview)
- [Microsoft 365 Patterns and Practices](https://aka.ms/m365pnp) - Guidance, tooling, samples and open-source controls for your Microsoft 365 development
- [Heft Documentation](https://heft.rushstack.io/)