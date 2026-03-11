import { MSGraphClientV3 } from '@microsoft/sp-http';
import { WebPartContext } from '@microsoft/sp-webpart-base';

/**
 * Checks if the current user holds Microsoft 365 Copilot license.
 * Only the Copilot for Microsoft 365 SKU is considered.
 */
export class GraphLicensing {
  constructor(private ctx: WebPartContext) {}

  // Microsoft 365 Copilot (your tenant's skuId from /me/licenseDetails)
  private static readonly COPILOT_M365_SKU = '639dec6b-bb19-468b-871c-c5c441c4b0cb'.toLowerCase();
  private static readonly CACHE_KEY = 'mermaid.copilot.license';
  private static readonly CACHE_TTL_MS = 30 * 60 * 1000;

  public async hasCopilotLicence(): Promise<boolean> {
    const cached = GraphLicensing.readCachedResult();
    if (cached !== null) {
      console.log('[GraphLicensing] Returning cached license result:', cached);
      return cached;
    }
    try {
      const client: MSGraphClientV3 = await this.ctx.msGraphClientFactory.getClient('3');
      const res = await client.api('/me/licenseDetails').version('v1.0').get();
      const ids: string[] = (res?.value ?? [])
        .map((detail: any) => String(detail.skuId ?? '').toLowerCase())
        .filter(Boolean);
      const hasLicense = ids.includes(GraphLicensing.COPILOT_M365_SKU);
      console.log('[GraphLicensing] License IDs:', ids);
      console.log('[GraphLicensing] Has Copilot license:', hasLicense);
      GraphLicensing.writeCachedResult(hasLicense);
      return hasLicense;
    } catch (error) {
      console.error('[GraphLicensing] License check failed:', error);
      GraphLicensing.writeCachedResult(false);
      return false;
    }
  }

  private static readCachedResult(): boolean | null {
    try {
      const raw = sessionStorage.getItem(GraphLicensing.CACHE_KEY);
      if (!raw) {
        console.log('[GraphLicensing] No cache found for license check');
        return null;
      }
      const parsed = JSON.parse(raw) as { value?: boolean; timestamp?: number };
      if (typeof parsed?.value !== 'boolean' || typeof parsed?.timestamp !== 'number') {
        console.log('[GraphLicensing] Malformed cache:', parsed);
        return null;
      }
      if (Date.now() - parsed.timestamp > GraphLicensing.CACHE_TTL_MS) {
        console.log('[GraphLicensing] License cache expired');
        sessionStorage.removeItem(GraphLicensing.CACHE_KEY);
        return null;
      }
      console.log('[GraphLicensing] License cache hit:', parsed.value);
      return parsed.value;
    } catch (e) {
      console.log('[GraphLicensing] Error reading license cache:', e);
      return null;
    }
  }

  private static writeCachedResult(value: boolean): void {
    try {
      const payload = JSON.stringify({ value, timestamp: Date.now() });
      sessionStorage.setItem(GraphLicensing.CACHE_KEY, payload);
    } catch {
      // Ignore cache failures.
    }
  }
}
