import * as React from 'react';
import { PrimaryButton, DefaultButton, Dropdown, IDropdownOption, Spinner, TextField, MessageBar, MessageBarType } from '@fluentui/react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { GraphLicensing } from '../services/GraphLicensing';
import { CopilotDiagramService } from '../services/CopilotDiagramService';

interface ICopilotPanelProps {
  context: WebPartContext;
  currentMermaidCode: string;
  onDiagramGenerated: (code: string, conversationId: string) => void;
  onReset?: () => void;
}

const diagramTypeOptions: IDropdownOption[] = [
  { key: '', text: 'Auto (let Copilot choose)' },
  { key: 'flowchart', text: 'Flowchart' },
  { key: 'mindmap', text: 'Mindmap' },
  { key: 'sequenceDiagram', text: 'Sequence Diagram' },
  { key: 'timeline', text: 'Timeline' }
];

export const CopilotPanel: React.FC<ICopilotPanelProps> = ({ context, currentMermaidCode, onDiagramGenerated, onReset }) => {
  const [hasLicense, setHasLicense] = React.useState<boolean | null>(null);
  const [status, setStatus] = React.useState<'idle' | 'extracting' | 'generating' | 'succeeded' | 'failed'>('idle');
  const [error, setError] = React.useState<string>('');
  const [diagramType, setDiagramType] = React.useState<string>('');
  const [feedback, setFeedback] = React.useState<string>('');
  const [conversationId, setConversationId] = React.useState<string>('');
  const hasDiagram = !!currentMermaidCode;

  React.useEffect(() => {
    void new GraphLicensing(context).hasCopilotLicence().then(setHasLicense);
  }, [context]);

  const handleGenerate = async () => {
    setStatus('extracting');
    setError('');
    try {
      const pageContext = context.pageContext;
      const listItem = pageContext.listItem;
      if (!listItem) {
        setError('Add this web part to a SharePoint page to generate diagrams.');
        setStatus('failed');
        return;
      }
      const { PageContentExtractor } = await import('../services/PageContentExtractor');
      const pageContent = await PageContentExtractor.extractPageContent(
        context.spHttpClient,
        pageContext.web.absoluteUrl,
        listItem.id
      );
      setStatus('generating');
      const result = await CopilotDiagramService.generateDiagram(context, pageContent, diagramType);
      if (result.status === 'succeeded' && result.mermaidCode) {
        setConversationId(result.conversationId || '');
        onDiagramGenerated(result.mermaidCode, result.conversationId || '');
        setStatus('succeeded');
      } else {
        setError(result.errorMessage || 'Copilot failed to generate a diagram.');
        setStatus('failed');
      }
    } catch (err: any) {
      setError(err?.message || 'Unexpected error.');
      setStatus('failed');
    }
  };

  const handleRefine = async () => {
    setStatus('generating');
    setError('');
    try {
      const result = await CopilotDiagramService.refineDiagram(
        context,
        conversationId,
        currentMermaidCode,
        feedback
      );
      if (result.status === 'succeeded' && result.mermaidCode) {
        onDiagramGenerated(result.mermaidCode, result.conversationId || conversationId);
        setStatus('succeeded');
      } else {
        setError(result.errorMessage || 'Copilot failed to refine the diagram.');
        setStatus('failed');
      }
    } catch (err: any) {
      setError(err?.message || 'Unexpected error.');
      setStatus('failed');
    }
  };

  if (hasLicense === false) {
    return <MessageBar messageBarType={MessageBarType.info}>Microsoft 365 Copilot license required</MessageBar>;
  }

  return (
    <div style={{ marginTop: 16 }}>
      <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
        <Dropdown
          label="Diagram type"
          options={diagramTypeOptions}
          selectedKey={diagramType}
          onChange={(_, o) => setDiagramType(o?.key as string)}
          disabled={status === 'generating' || status === 'extracting' || hasDiagram}
          style={{ minWidth: 200 }}
        />
        <PrimaryButton
          text={hasDiagram ? 'Submit Feedback' : 'Generate Diagram'}
          onClick={hasDiagram ? handleRefine : handleGenerate}
          disabled={status === 'generating' || status === 'extracting' || (hasDiagram && !feedback)}
        />
        {hasDiagram && (
          <DefaultButton
            text="Reset Diagram"
            onClick={() => {
              setFeedback('');
              setDiagramType('');
              setConversationId('');
              setError('');
              setStatus('idle');
              if (onReset) onReset();
            }}
            disabled={status === 'generating' || status === 'extracting'}
          />
        )}
      </div>
      {status === 'extracting' && <Spinner label="Extracting page content..." />}
      {status === 'generating' && <Spinner label="Generating diagram with Copilot..." />}
      {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}
      <div style={{ marginTop: 16 }}>
        <TextField
          label="Refinement feedback (optional)"
          multiline
          rows={2}
          value={feedback}
          onChange={(_, v) => setFeedback(v || '')}
          disabled={!hasDiagram || status === 'generating'}
        />
      </div>
    </div>
  );
};

export default CopilotPanel;
