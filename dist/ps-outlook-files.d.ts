export type Person = { name: string; email: string };
export type MailFile = { name: string; type: string; data: Uint8Array<ArrayBuffer>; /** the name a picture in the message goes by */ cid?: string; hidden?: boolean; /** when the attachment is an email */ message?: Mail };
export type Mail = {
  kind: 'mail' | 'meeting' | 'contact' | 'note' | 'task' | 'list';
  subject: string; from: Person; to: Person[]; cc: Person[]; bcc: Person[]; date: Date | null;
  id: string; replyTo: string; references: string;
  /** the original headers, when they were kept */
  headers: string;
  html: string; text: string; rtf: Uint8Array | null; files: MailFile[]; draft: boolean;
  event?: { start: Date; end: Date | null; where: string; allDay: boolean };
  contact?: { name: string; first: string; last: string; company: string; title: string; web: string; emails: string[]; phones: { type: string; number: string }[] };
  /** anything that couldn't be read, in plain words */
  notes: string[];
};
export function readWinmail(data: ArrayBuffer | Uint8Array): Mail;
export function readMsg(data: ArrayBuffer | Uint8Array): Mail;
export function unpackRtf(data: ArrayBuffer | Uint8Array): Uint8Array;
export function readRtf(data: ArrayBuffer | Uint8Array): { html: string; text: string };
/** `draft` makes Outlook open it ready to send */
export function toEml(mail: { subject: string; from?: Person; to?: Person[]; cc?: Person[]; bcc?: Person[]; date?: Date | null; html?: string; text?: string; headers?: string; files?: MailFile[]; id?: string; replyTo?: string; references?: string }, options?: { draft?: boolean }): string;
