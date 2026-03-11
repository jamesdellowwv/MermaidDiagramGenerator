import { SPHttpClient } from '@microsoft/sp-http';

export class PageContentExtractor {
  /**
   * Fetches the current page's CanvasContent1 (raw HTML) and title
   * via the SharePoint REST API.
   */
  public static async extractPageContent(
    spHttpClient: SPHttpClient,
    siteUrl: string,
    pageItemId: number
  ): Promise<{ title: string; plainText: string }> {
    const url = `${siteUrl}/_api/sitepages/pages(${pageItemId})?$select=Title,CanvasContent1`;
    const response = await spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      throw new Error('Failed to fetch page content');
    }
    const data = await response.json();
    const title = data?.Title || '';
    const html = data?.CanvasContent1 || '';
    const plainText = PageContentExtractor.htmlToPlainText(html);
    return { title, plainText };
  }

  /** Strip HTML to plain text, retaining paragraph breaks */
  private static htmlToPlainText(html: string): string {
    if (!html) return '';
    // Replace block tags with line breaks, then strip tags
    let text = html.replace(/<\/?(p|div|br|h[1-6]|li|ul|ol|table|tr|td|th)[^>]*>/gi, '\n');
    text = text.replace(/<[^>]+>/g, ''); // Remove all other tags
    text = text.replace(/\n{2,}/g, '\n'); // Collapse multiple line breaks
    return text.trim();
  }
}
