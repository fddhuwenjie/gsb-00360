import { v4 as uuidv4 } from 'uuid';
import {
  CalcEngine,
  type CellChange,
  type SheetInfo,
  makeKey,
} from '@shared/index';
import {
  type ServerMessage,
  type BatchMessage,
  type SubscribeMessage,
} from '@shared/protocol';

export type ConnectionStatus = 'connecting' | 'connected' | 'disconnected';

export interface CollabClientOptions {
  spreadsheetId: string;
  getUrl: () => string;
  onUpdate: () => void;
  onStatus?: (status: ConnectionStatus) => void;
  createSocket?: (url: string) => WebSocket;
}

interface PendingBatch {
  batchId: string;
  baseVersion: number;
  changes: CellChange[];
}

export class CollabClient {
  public readonly engine: CalcEngine;
  public readonly clientId: string;
  public status: ConnectionStatus = 'disconnected';

  private ws: WebSocket | null = null;
  private serverVersion = 0;
  private appliedVersions = new Set<number>();
  private pending: PendingBatch[] = [];
  private reconnectAttempts = 0;
  private reconnectTimer: ReturnType<typeof setTimeout> | null = null;
  private intentionallyClosed = false;
  private options: CollabClientOptions;

  constructor(options: CollabClientOptions, sheets: SheetInfo[] = [], engine?: CalcEngine) {
    this.options = options;
    this.clientId = uuidv4();
    this.engine = engine ?? new CalcEngine(sheets);
  }

  connect(): void {
    this.intentionallyClosed = false;
    this.openSocket();
  }

  disconnect(): void {
    this.intentionallyClosed = true;
    if (this.reconnectTimer) {
      clearTimeout(this.reconnectTimer);
      this.reconnectTimer = null;
    }
    if (this.ws) {
      this.ws.close();
      this.ws = null;
    }
    this.setStatus('disconnected');
  }

  setSheets(sheets: SheetInfo[]): void {
    this.engine.setSheets(sheets);
  }

  getServerVersion(): number {
    return this.serverVersion;
  }

  getPendingCount(): number {
    return this.pending.length;
  }

  localEdit(changes: CellChange[]): string {
    const batchId = uuidv4();
    const baseVersion = this.serverVersion;
    const batch: PendingBatch = { batchId, baseVersion, changes };
    this.pending.push(batch);

    this.engine.applyBatch(changes, { now: Date.now() });
    this.options.onUpdate();

    this.sendBatch(batch);
    return batchId;
  }

  recalculateVolatile(): void {
    this.engine.recalculateVolatile(Date.now());
    this.options.onUpdate();
  }

  private sendBatch(batch: PendingBatch): void {
    if (!this.ws || this.ws.readyState !== WebSocket.OPEN) return;
    const msg: BatchMessage = {
      type: 'batch',
      spreadsheetId: this.options.spreadsheetId,
      clientId: this.clientId,
      batchId: batch.batchId,
      baseVersion: batch.baseVersion,
      changes: batch.changes,
    };
    this.ws.send(JSON.stringify(msg));
  }

  private openSocket(): void {
    this.setStatus('connecting');
    const url = this.options.getUrl();
    const ws = this.options.createSocket
      ? this.options.createSocket(url)
      : new WebSocket(url);
    this.ws = ws;

    ws.onopen = () => {
      this.reconnectAttempts = 0;
      this.setStatus('connected');
      const subscribe: SubscribeMessage = {
        type: 'subscribe',
        spreadsheetId: this.options.spreadsheetId,
        clientId: this.clientId,
        lastVersion: this.serverVersion,
      };
      ws.send(JSON.stringify(subscribe));
    };

    ws.onmessage = (event) => {
      try {
        const msg = JSON.parse(event.data as string) as ServerMessage;
        this.handleServerMessage(msg);
      } catch (e) {
        console.error('Failed to parse server message', e);
      }
    };

    ws.onclose = () => {
      this.ws = null;
      if (!this.intentionallyClosed) {
        this.scheduleReconnect();
      }
      this.setStatus('disconnected');
    };

    ws.onerror = () => {
      ws.close();
    };
  }

  private scheduleReconnect(): void {
    if (this.intentionallyClosed) return;
    this.reconnectAttempts += 1;
    const delay = Math.min(1000 * Math.pow(2, this.reconnectAttempts - 1), 15000);
    this.setStatus('connecting');
    this.reconnectTimer = setTimeout(() => this.openSocket(), delay);
  }

  private setStatus(status: ConnectionStatus): void {
    this.status = status;
    this.options.onStatus?.(status);
  }

  private handleServerMessage(msg: ServerMessage): void {
    if (msg.type === 'error') return;

    if (msg.type === 'snapshot') {
      this.engine.loadSnapshot(msg.snapshot);
      this.serverVersion = msg.version;
      this.appliedVersions = new Set<number>([msg.version]);
      this.pending = this.pending.map((p) => ({
        ...p,
        baseVersion: this.serverVersion,
      }));
      for (const p of this.pending) {
        this.engine.applyBatch(p.changes, { now: Date.now() });
      }
      this.options.onUpdate();
      return;
    }

    if (msg.type === 'ack' || msg.type === 'broadcast') {
      if (msg.version <= this.serverVersion) return;
      if (this.appliedVersions.has(msg.version)) return;
      this.appliedVersions.add(msg.version);
      if (this.appliedVersions.size > 1000) {
        const sorted = [...this.appliedVersions].sort((a, b) => a - b);
        this.appliedVersions = new Set(sorted.slice(-500));
      }

      const wasPendingAck =
        msg.type === 'ack' && this.pending.some((p) => p.batchId === msg.batchId);

      if (msg.type === 'ack') {
        this.pending = this.pending.filter((p) => p.batchId !== msg.batchId);
      }

      this.serverVersion = msg.version;
      this.engine.ingestResult(msg.result);

      for (const p of this.pending) {
        this.engine.applyBatch(p.changes, { now: Date.now() });
      }

      this.options.onUpdate();

      if (msg.type === 'broadcast' && !wasPendingAck) {
        // another client's edit was applied; nothing extra needed
      }
    }
  }

  getCellDisplayValue(sheetId: string, address: string): string {
    return this.engine.getComputedValue(sheetId, address);
  }

  hasCell(sheetId: string, address: string): boolean {
    return this.engine.cells.has(makeKey(sheetId, address));
  }

  getRawCell(sheetId: string, address: string) {
    return this.engine.getCellState(sheetId, address);
  }

  destroy(): void {
    this.disconnect();
  }
}

export function buildWebSocketUrl(spreadsheetId: string): string {
  const proto = window.location.protocol === 'https:' ? 'wss:' : 'ws:';
  const host = window.location.host;
  return `${proto}//${host}/ws?spreadsheetId=${encodeURIComponent(spreadsheetId)}`;
}
