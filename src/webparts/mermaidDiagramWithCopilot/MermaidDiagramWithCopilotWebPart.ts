
import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField, PropertyPaneButton, PropertyPaneButtonType, PropertyPaneDropdown, IPropertyPaneDropdownOption } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { MessageBar, MessageBarType } from '@fluentui/react';

import MermaidPreview from './components/MermaidPreview';
import { GraphLicensing } from './services/GraphLicensing';
import { CopilotDiagramService } from './services/CopilotDiagramService';

export interface IMermaidDiagramWithCopilotWebPartProps {
  mermaidCode: string;
  description: string;
  diagramType: string;
  feedback: string;
  testMode: boolean;
}


export default class MermaidDiagramWithCopilotWebPart extends BaseClientSideWebPart<IMermaidDiagramWithCopilotWebPartProps> {
  private _hasLicense: boolean | null = null;
  private _isWorkbench: boolean = false;
  private _processing: boolean = false;
  private _mermaidError: boolean = false;
  private _statusMessage: string = '';

  public async onInit(): Promise<void> {
    console.log('[MermaidDiagramWithCopilot] onInit called');
    this._isWorkbench = window.location.pathname.toLowerCase().indexOf('workbench.aspx') > -1;
    if (!this._isWorkbench) {
      console.log('[MermaidDiagramWithCopilot] Checking Copilot license...');
      this._hasLicense = await new GraphLicensing(this.context).hasCopilotLicence();
      console.log('[MermaidDiagramWithCopilot] License check result:', this._hasLicense);
      this.context.propertyPane.refresh();
    }
  }

  public render(): void {
    const code = this.properties.mermaidCode;
    ReactDom.render(
      React.createElement('div', null,
        this._statusMessage
          ? React.createElement(MessageBar, { messageBarType: MessageBarType.warning }, this._statusMessage)
          : null,
        React.createElement(MermaidPreview, {
          mermaidCode: code,
          onError: (err: boolean) => {
            if (this._mermaidError !== err) {
              this._mermaidError = err;
              this.context.propertyPane.refresh();
            }
          }
        })
      ),
      this.domElement
    );
  }

  private _resetDiagram(): void {
    this.properties.mermaidCode = '';
    this.properties.feedback = '';
    this._statusMessage = '';
    this._mermaidError = false;
    this.context.propertyPane.refresh();
    this.render();
  }

  private async _generateDiagram(): Promise<void> {
    this._statusMessage = '';
    // If license check completed and user has no license, block immediately
    if (this._hasLicense === false) {
      this._statusMessage = 'You do not have a Microsoft 365 Copilot license. Diagram generation is not available.';
      this.context.propertyPane.refresh();
      return;
    }
    // If license check hasn't completed yet, re-check now
    if (this._hasLicense === null && !this._isWorkbench) {
      this._hasLicense = await new GraphLicensing(this.context).hasCopilotLicence();
      console.log('[MermaidDiagramWithCopilot] Late license check result:', this._hasLicense);
      if (this._hasLicense === false) {
        this._statusMessage = 'You do not have a Microsoft 365 Copilot license. Diagram generation is not available.';
        this.context.propertyPane.refresh();
        return;
      }
    }
    // Block in test mode if description is blank or matches any known placeholder/default (case-insensitive, trimmed)
    if (this._isWorkbench || this.properties.testMode) {
      const desc = (this.properties.description || '').trim().toLowerCase();
      const blockedPlaceholders = [
        '',
        'enter a description to generate a mermaid diagram with copilot',
        'generate a mermaid diagrams with copilot from page content'
      ];
      if (blockedPlaceholders.includes(desc)) {
        this._statusMessage = 'Please enter a valid description to generate a Mermaid diagram with Copilot.';
        this.context.propertyPane.refresh();
        this.render();
        return;
      }
    }
    this._processing = true;
    this.context.propertyPane.refresh();
    let promptText = '';
    let diagramType = this.properties.diagramType;
    let result;
    // If feedback is provided and there is an existing diagram, use refineDiagram
    if (this.properties.feedback && this.properties.feedback.trim() && this.properties.mermaidCode && this.properties.mermaidCode.trim()) {
      try {
        // Always create a new conversation for refinement
        const conversationId = await CopilotDiagramService.createConversation(this.context);
        result = await CopilotDiagramService.refineDiagram(
          this.context,
          conversationId,
          this.properties.mermaidCode,
          this.properties.feedback
        );
      } catch (err) {
        result = { status: 'failed', errorMessage: (err as any)?.message || 'Unknown error' };
      }
    } else {
      if (this._isWorkbench || this.properties.testMode) {
        promptText = this.properties.description;
      } else {
        try {
          const pageContext = this.context.pageContext;
          const listItem = pageContext.listItem;
          if (!listItem) {
            this.properties.mermaidCode = '';
            this._processing = false;
            this._statusMessage = 'No page content found. Please add this web part to a SharePoint page.';
            this.context.propertyPane.refresh();
            this.render();
            return;
          }
          const { PageContentExtractor } = await import('./services/PageContentExtractor');
          const pageContent = await PageContentExtractor.extractPageContent(
            this.context.spHttpClient,
            pageContext.web.absoluteUrl,
            listItem.id
          );
          promptText = pageContent.plainText;
        } catch {
          this.properties.mermaidCode = '';
          this._processing = false;
          this._statusMessage = 'Failed to extract page content.';
          this.context.propertyPane.refresh();
          this.render();
          return;
        }
      }
      result = await CopilotDiagramService.generateDiagram(
        this.context,
        { title: '', plainText: promptText },
        diagramType
      );
    }
    if (result.status === 'succeeded' && result.mermaidCode) {
      this.properties.mermaidCode = result.mermaidCode;
      this._statusMessage = '';
    } else {
      this.properties.mermaidCode = '';
      const msg = result.errorMessage || '';
      if (msg.includes('403')) {
        this._statusMessage = 'Copilot API returned 403 Forbidden. You do not have access to Copilot in this tenant.';
      } else {
        this._statusMessage = `Diagram generation failed: ${msg}`;
      }
    }
    this._processing = false;
    this.context.propertyPane.refresh();
    this.render();
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    console.log('[MermaidDiagramWithCopilot] getPropertyPaneConfiguration _hasLicense:', this._hasLicense, '_statusMessage:', this._statusMessage);
    const isTest = this._isWorkbench || this.properties.testMode || this._hasLicense === false;
    const diagramTypeOptions: IPropertyPaneDropdownOption[] = [
      { key: '', text: 'Auto (let Copilot choose)' },
      { key: 'timeline', text: 'Timeline' },
      { key: 'flowchart', text: 'Flowchart' },
      { key: 'mindmap', text: 'Mindmap' },
      { key: 'sequenceDiagram', text: 'Sequence Diagram' },
      { key: 'gantt', text: 'Gantt' }
    ];
    return {
      pages: [
        {
          header: {
            description: 'Generate a Mermaid Diagram with Copilot from your page content. (Requires Microsoft 365 Copilot license)'
          },
          groups: [
            {
              groupName: 'Diagram',
              groupFields: [
                ...(isTest ? [
                  PropertyPaneTextField('description', {
                    label: 'Diagram Description (for Copilot)',
                    multiline: true,
                    rows: 4
                  })
                ] : []),
                PropertyPaneDropdown('diagramType', {
                  label: 'Diagram Type',
                  options: diagramTypeOptions,
                  selectedKey: this.properties.diagramType || ''
                }),
                PropertyPaneTextField('feedback', {
                  label: 'Refinement Feedback (optional)',
                  multiline: true,
                  rows: 2,
                  disabled: !this.properties.mermaidCode || this._processing
                }),
                PropertyPaneButton('generateDiagram', {
                  text: this._processing ? 'Processing...' : (this.properties.mermaidCode ? 'Submit Feedback' : 'Generate Diagram'),
                  buttonType: PropertyPaneButtonType.Primary,
                  onClick: () => { if (!this._processing) { this._generateDiagram(); } return undefined; },
                  disabled: this._processing || (!!this.properties.mermaidCode && !this.properties.feedback)
                }),
                ...(this.properties.mermaidCode ? [
                  PropertyPaneButton('resetDiagram', {
                    text: 'Reset Diagram',
                    buttonType: PropertyPaneButtonType.Normal,
                    onClick: () => { this._resetDiagram(); return undefined; },
                    disabled: this._processing
                  })
                ] : []),
                ...(this._mermaidError ? [
                  PropertyPaneTextField('mermaidCode', {
                    label: 'Current Mermaid Diagram (error)',
                    multiline: true,
                    rows: 5,
                    disabled: true
                  })
                ] : [])
              ]
            }
          ]
        }
      ]
    };
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }
}
