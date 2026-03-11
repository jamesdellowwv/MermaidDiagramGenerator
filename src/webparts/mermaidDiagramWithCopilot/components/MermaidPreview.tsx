
import * as React from 'react';
import mermaid from 'mermaid';
import { MessageBar, MessageBarType } from '@fluentui/react';

// Only initialize Mermaid once globally, outside the component
if (!(window as any).__mermaid_initialized) {
  mermaid.initialize({ startOnLoad: false });
  (window as any).__mermaid_initialized = true;
}

export interface IMermaidPreviewProps {
  mermaidCode: string;
  onError?: (hasError: boolean) => void;
}

const MermaidPreview: React.FC<IMermaidPreviewProps> = ({ mermaidCode, onError }) => {
  const containerRef = React.useRef<HTMLDivElement>(null);
  const [error, setError] = React.useState<string>('');

  React.useEffect(() => {
    if (!mermaidCode || !containerRef.current) {
      setError('');
      onError && onError(false);
      return;
    }
    setError('');
    const uniqueId = `mermaid_${Date.now()}`;
    mermaid
      .render(uniqueId, mermaidCode)
      .then(({ svg, bindFunctions }) => {
        if (containerRef.current) {
          containerRef.current.innerHTML = svg;
          if (bindFunctions) bindFunctions(containerRef.current);
        }
        onError && onError(false);
      })
      .catch((err) => {
        setError('Error rendering Mermaid diagram. Please check the syntax.');
        onError && onError(true);
      });
  }, [mermaidCode]);

  if (error) {
    return <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>;
  }
  return <div ref={containerRef} style={{ minHeight: 200 }} />;
};

export default MermaidPreview;
