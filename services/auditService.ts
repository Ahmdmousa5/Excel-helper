import { addDoc, collection, serverTimestamp } from 'firebase/firestore';
import { auth, db } from '../firebase';

export type AuditSeverity = 'info' | 'warning' | 'critical';
export type AuditStatus = 'started' | 'succeeded' | 'failed' | 'cancelled';

export interface AuditEvent {
  action: string;
  module: string;
  severity: AuditSeverity;
  status: AuditStatus;
  target?: string;
  metadata?: Record<string, unknown>;
}

export interface AuditLogger {
  record(event: AuditEvent): Promise<void>;
}

class FirestoreAuditLogger implements AuditLogger {
  async record(event: AuditEvent): Promise<void> {
    const user = auth.currentUser;
    if (!user) return;

    await addDoc(collection(db, 'auditLogs'), {
      ...event,
      userId: user.uid,
      userEmail: user.email || null,
      createdAt: serverTimestamp(),
    });
  }
}

class SafeAuditLogger implements AuditLogger {
  constructor(private readonly inner: AuditLogger) {}

  async record(event: AuditEvent): Promise<void> {
    try {
      await this.inner.record(event);
    } catch (error) {
      console.warn('Audit log write failed', error);
    }
  }
}

export const auditLogger: AuditLogger = new SafeAuditLogger(new FirestoreAuditLogger());
