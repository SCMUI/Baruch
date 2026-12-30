export type BaruchRequest = { id: string; type: string; unit: string; link: string; deadline: string; reminders: string; status: string; note?: string; email?: string; recipientEmails?:string[]; reportName?:string; folderUrl?:string };
export type BaruchCommittee = {id:string;name:string;head:string;email:string;programme:string;frequency:string;start:string;end:string;status:string;link?:string;reminders?:string;folderUrl?:string;archiveUrl?:string};
export type BaruchCompliance = { week:string; cycleStart:string; deadline:string; noticeSent:boolean; paused:boolean; schedule:{deadlineDay:string;deadlineTime:string;cycleNoticeTime:string;reminders:{day:string;time:string}[]}; expected:number; submittedCount:number; outstandingCount:number; overdueCount:number; overdue:string[]; unitStatuses:{unit:string;submitted:boolean;recipients:string[];name:string}[] };
export type BaruchCycle = { week:string; start:string; deadline:string; noticeSent:boolean; status:string };
export type BaruchData = { requests: BaruchRequest[]; submissions: {timestamp: string; requestId: string; type: string; unit: string; name: string; email: string; link: string; status: string}[]; contacts: {unit: string; name: string; email: string; phone: string; active: boolean}[]; committees: BaruchCommittee[]; links: {id:string;unit:string;type:string;url:string;owner:string;created:string}[]; settings: Record<string,string>; units: string[]; cycles: BaruchCycle[]; compliance: BaruchCompliance };

export async function getBaruchConfig() {
  const response = await fetch('/api/baruch?action=config', { cache: 'no-store' });
  return response.json() as Promise<{ok:boolean;clientId?:string;error?:string}>;
}
export async function baruchApi<T>(idToken: string, action: string, fields: Record<string, unknown> = {}): Promise<T> {
  const response = await fetch('/api/baruch', { method:'POST', headers:{'content-type':'application/json'}, body:JSON.stringify({idToken,action,...fields}) });
  const payload = await response.json();
  if (!response.ok || !payload.ok) throw new Error(payload.error || 'The request could not be completed.');
  return payload.result as T;
}
