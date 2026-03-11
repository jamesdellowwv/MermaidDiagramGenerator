
import * as React from 'react';
import styles from './MermaidDiagramWithCopilot.module.scss';
import { IMermaidDiagramWithCopilotProps } from './IMermaidDiagramWithCopilotProps';
import MermaidPreview from './MermaidPreview';
import CopilotPanel from './CopilotPanel';
import { DisplayMode } from '@microsoft/sp-core-library';

const MermaidDiagramWithCopilot: React.FC<IMermaidDiagramWithCopilotProps> = (props) => {
  const { displayMode, mermaidCode, onMermaidCodeChange, context } = props;
  const [localCode, setLocalCode] = React.useState(mermaidCode);
  const [conversationId, setConversationId] = React.useState<string>('');

  const isEditMode = displayMode === DisplayMode.Edit;

  const handleDiagramGenerated = (code: string, convId: string) => {
    setLocalCode(code);
    setConversationId(convId);
    onMermaidCodeChange(code);  // persist to web part properties
  };

  const handleReset = () => {
    setLocalCode('');
    setConversationId('');
    onMermaidCodeChange('');
  };

  return (
    <div className={styles.mermaidDiagramWithCopilot}>
      {/* Always show preview if there's code */}
      {localCode ? (
        <MermaidPreview mermaidCode={localCode} />
      ) : (
        <div className={styles.placeholder}>
          {isEditMode
            ? 'Click "Generate Diagram" to create a Mermaid diagram from this page.'
            : 'No diagram has been generated yet.'}
        </div>
      )}

      {/* Copilot panel only in edit mode */}
      {isEditMode && (
        <CopilotPanel
          context={context}
          currentMermaidCode={localCode}
          onDiagramGenerated={handleDiagramGenerated}
          onReset={handleReset}
        />
      )}
    </div>
  );
};

export default MermaidDiagramWithCopilot;
