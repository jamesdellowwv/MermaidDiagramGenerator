import { DisplayMode } from '@microsoft/sp-core-library';
import { WebPartContext } from '@microsoft/sp-webpart-base';

export interface IMermaidDiagramWithCopilotProps {
  displayMode: DisplayMode;
  mermaidCode: string;
  onMermaidCodeChange: (code: string) => void;
  context: WebPartContext;
}
