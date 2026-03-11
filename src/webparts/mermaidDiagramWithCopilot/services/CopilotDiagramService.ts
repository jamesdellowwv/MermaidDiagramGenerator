import type { WebPartContext } from '@microsoft/sp-webpart-base';
import type { MSGraphClientV3 } from '@microsoft/sp-http';

export interface CopilotDiagramOutcome {
  status: 'succeeded' | 'failed';
  mermaidCode?: string;
  errorMessage?: string;
  conversationId?: string;
}

export class CopilotDiagramService {
  private static readonly GRAPH_ROOT = 'https://graph.microsoft.com';

  public static async generateDiagram(
    ctx: WebPartContext,
    pageContent: { title: string; plainText: string },
    diagramType?: string,
    abortSignal?: AbortSignal
  ): Promise<CopilotDiagramOutcome> {
    try {
      const token = await CopilotDiagramService.getGraphToken(ctx);
      const conversationId = await CopilotDiagramService.createConversation(ctx, abortSignal);
      const prompt = CopilotDiagramService.buildPrompt(pageContent, diagramType);
      const responseText = await CopilotDiagramService.sendPromptSync(token, conversationId, prompt, abortSignal);
      const mermaidCode = CopilotDiagramService.extractMermaidCode(responseText);
      if (!mermaidCode) {
        throw new Error('No Mermaid code found in Copilot response.');
      }
      return { status: 'succeeded', mermaidCode, conversationId };
    } catch (error: any) {
      return { status: 'failed', errorMessage: error?.message || 'Unknown error' };
    }
  }

  public static async refineDiagram(
    ctx: WebPartContext,
    conversationId: string,
    currentMermaidCode: string,
    feedback: string,
    abortSignal?: AbortSignal
  ): Promise<CopilotDiagramOutcome> {
    try {
      const token = await CopilotDiagramService.getGraphToken(ctx);
      const prompt = CopilotDiagramService.buildRefinePrompt(currentMermaidCode, feedback);
      const responseText = await CopilotDiagramService.sendPromptSync(token, conversationId, prompt, abortSignal);
      const mermaidCode = CopilotDiagramService.extractMermaidCode(responseText);
      if (!mermaidCode) {
        throw new Error('No Mermaid code found in Copilot response.');
      }
      return { status: 'succeeded', mermaidCode, conversationId };
    } catch (error: any) {
      return { status: 'failed', errorMessage: error?.message || 'Unknown error' };
    }
  }

  private static async getGraphToken(ctx: WebPartContext): Promise<string> {
    const provider = await ctx.aadTokenProviderFactory.getTokenProvider();
    return provider.getToken(CopilotDiagramService.GRAPH_ROOT);
  }

  public static async createConversation(ctx: WebPartContext, abortSignal?: AbortSignal): Promise<string> {
    const client: MSGraphClientV3 = await ctx.msGraphClientFactory.getClient('3');
    const data = await client.api('/copilot/conversations').version('beta').post({});
    if (!data?.id) throw new Error('Copilot conversation ID missing.');
    return data.id;
  }

  private static async sendPromptSync(
    token: string,
    conversationId: string,
    prompt: { system: string; user: string },
    abortSignal?: AbortSignal
  ): Promise<string> {
    const body = CopilotDiagramService.buildChatBody(prompt);
    const res = await fetch(
      `${CopilotDiagramService.GRAPH_ROOT}/beta/copilot/conversations/${conversationId}/chat`,
      {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${token}`,
          'Content-Type': 'application/json'
        },
        body: JSON.stringify(body),
        signal: abortSignal
      }
    );
    if (!res.ok) {
      throw new Error(`Copilot chat failed (${res.status}).`);
    }
    const rawBody = await res.text();
    const parsedBody = CopilotDiagramService.safeJsonParse(rawBody);
    const conversation = CopilotDiagramService.unwrapConversation(parsedBody ?? rawBody);
    const responseText = CopilotDiagramService.extractResponseTextFromConversation(conversation);
    if (!responseText) {
      throw new Error('Copilot chat response text missing.');
    }
    return responseText.trim();
  }

  private static buildPrompt(
    pageContent: { title: string; plainText: string },
    diagramType?: string
  ): { system: string; user: string } {
    const system = 'You are a diagram assistant. Given page content, generate a valid Mermaid diagram definition. Output ONLY the raw Mermaid code block, no markdown fences, no explanation.';
    const user = [
      `Page title: "${pageContent.title}"`,
      'Content:',
      pageContent.plainText.slice(0, 6000),
      `Diagram type preference: ${diagramType || 'choose the best type'}`
    ].join('\n');
    return { system, user };
  }

  private static buildRefinePrompt(
    currentMermaidCode: string,
    feedback: string
  ): { system: string; user: string } {
    const system = 'You are a diagram assistant. Given a Mermaid diagram and author feedback, update the diagram. Output ONLY the raw Mermaid code.';
    const user = [
      'Here is the current Mermaid diagram:',
      currentMermaidCode,
      '',
      `Author feedback: ${feedback}`,
      '',
      'Update the diagram accordingly. Output ONLY the raw Mermaid code.'
    ].join('\n');
    return { system, user };
  }

  private static buildChatBody(prompt: { system: string; user: string }): { message: { text: string }; locationHint: { timeZone: string } } {
    const messageText = [prompt.system, '', prompt.user].join('\n');
    return {
      message: { text: messageText },
      locationHint: { timeZone: CopilotDiagramService.getTimeZone() }
    };
  }

  private static getTimeZone(): string {
    try {
      return Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC';
    } catch {
      return 'UTC';
    }
  }

  private static unwrapConversation(payload: unknown): unknown {
    if (CopilotDiagramService.isRecord(payload) && 'copilotConversation' in payload) {
      return (payload as any).copilotConversation;
    }
    return payload;
  }

  private static isRecord(value: unknown): value is Record<string, unknown> {
    return typeof value === 'object' && value !== null;
  }

  private static safeJsonParse(text: string): unknown | null {
    if (!text) return null;
    try {
      return JSON.parse(text) as unknown;
    } catch {
      return null;
    }
  }

  private static extractResponseTextFromConversation(conversation: unknown): string {
    if (!CopilotDiagramService.isRecord(conversation)) return '';
    const messages = (conversation as any).messages;
    if (!Array.isArray(messages) || messages.length === 0) return '';
    const responseMessages = messages.filter(
      (message: any) => message?.['@odata.type'] === '#microsoft.graph.copilotConversationResponseMessage'
    );
    // Search all response messages for a mermaid code block
    let lastMermaidBlock = '';
    for (const msg of responseMessages) {
      if (typeof msg?.text === 'string') {
        const match = msg.text.match(/```mermaid\s*([\s\S]*?)```/i);
        if (match && match[1]) {
          lastMermaidBlock = match[1].trim();
        }
      }
    }
    if (lastMermaidBlock) return lastMermaidBlock;
    // Fallback: return last response text as before
    const response = responseMessages.length > 0
      ? responseMessages[responseMessages.length - 1]
      : messages[messages.length - 1];
    if (typeof response?.text === 'string') return response.text;
    if (Array.isArray(response?.text)) return response.text.filter((item: any) => typeof item === 'string').join('');
    return '';
  }

  private static extractMermaidCode(text: string): string | null {
    if (!text) return null;
    // Always extract the content inside ```mermaid ... ``` regardless of what it starts with
    const codeBlock = text.match(/```mermaid\s*([\s\S]*?)```/i);
    if (codeBlock && codeBlock[1]) {
      return codeBlock[1].trim();
    }
    // Heuristic: return the whole text if it looks like Mermaid DSL (any supported type)
    const trimmed = text.trim();
    if (/^(%%\{init:|graph|flowchart|sequenceDiagram|classDiagram|stateDiagram|erDiagram|gantt|pie|mindmap|timeline)/i.test(trimmed)) {
      return trimmed;
    }
    // Otherwise, try to find a code block in the text
    const match = trimmed.match(/(%%\{init:[^}]+}\s*)?([a-zA-Z]+[\s\S]*)/i);
    return match ? match[0].trim() : null;
  }
}
