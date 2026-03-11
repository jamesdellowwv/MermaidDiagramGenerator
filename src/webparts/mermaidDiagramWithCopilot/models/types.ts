export type DiagramGenerationStatus = 'idle' | 'extracting' | 'generating' | 'succeeded' | 'failed';

export interface DiagramState {
  status: DiagramGenerationStatus;
  mermaidCode: string;       // current Mermaid DSL
  errorMessage?: string;
  conversationId?: string;   // Copilot conversation ID for follow-up turns
}
