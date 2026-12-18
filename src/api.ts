import * as SecureStore from 'expo-secure-store';

const API_URL = (process.env.EXPO_PUBLIC_API_URL || 'PASTE_YOUR_APPS_SCRIPT_WEB_APP_URL_HERE').trim();
const TOKEN_KEY = 'od_admin_session';

export type ApiAction =
  | 'getAuthBootstrapState' | 'bootstrapAdminPassword' | 'loginAdmin'
  | 'validateAdminSession' | 'logoutAdmin' | 'getWebAppData'
  | 'createWebOrderWithDp' | 'updateWebOrder' | 'archiveWebOrder'
  | 'voidWebPayment' | 'ensureWebInvoice' | 'createWebPaymentAuthenticated' | 'createCustomer' | 'createCustomerPaymentFifo' | 'getOrCreatePeriodInvoice';

export async function getToken() { return SecureStore.getItemAsync(TOKEN_KEY); }
export async function setToken(token: string) { await SecureStore.setItemAsync(TOKEN_KEY, token); }
export async function clearToken() { await SecureStore.deleteItemAsync(TOKEN_KEY); }

export async function api<T = any>(action: ApiAction, args: any[] = [], token?: string | null): Promise<T> {
  if (!API_URL || API_URL.includes('PASTE_YOUR')) {
    throw new Error('URL Apps Script belum diatur. Isi EXPO_PUBLIC_API_URL atau extra.apiUrl di app.json.');
  }
  const session = token === undefined ? await getToken() : token;
  const response = await fetch(API_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify({ action, args, token: session || '' }),
  });
  const raw = await response.text();
  let data: any;
  try {
    data = JSON.parse(raw);
  } catch {
    const preview = raw.replace(/\\s+/g, ' ').slice(0, 260);
    const finalUrl = (response as any).url || API_URL;
    throw new Error(
      `Server tidak mengirim JSON (HTTP ${response.status}). URL: ${finalUrl}. ` +
      `Isi respons: ${preview || '(kosong)'}. ` +
      `Pastikan MobileApi.gs sudah ditambahkan, deployment Web App dibuat versi baru, dan aksesnya Anyone.`
    );
  }
  if (!response.ok || data?.ok === false) throw new Error(data?.error || `Request gagal (${response.status}).`);
  return data.result as T;
}

export const rupiah = (v: number | string | null | undefined) => 'Rp' + Math.round(Number(v) || 0).toLocaleString('id-ID');
export const dateID = (s?: string) => s ? s.split('-').reverse().join('/') : '—';
export const today = () => {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
};
