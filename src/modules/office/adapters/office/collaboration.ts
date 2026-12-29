/** The authenticated host supplies complete, monotonically numbered snapshots. */
export interface OfficePresence {
  sessionId: string;
  userId: string;
  name: string;
  role: "viewer" | "editor";
  selection: string | null;
  idleMs: number;
}

export interface OfficePresenceSnapshot {
  documentId: number;
  version: number;
  sequence: number;
  participants: OfficePresence[];
}

export interface OfficeCollaborationPort {
  subscribe(documentId: number, receive: (snapshot: OfficePresenceSnapshot) => void,
    disconnected: () => void): () => void;
}

const colors = ["#1d4ed8", "#047857", "#b45309", "#9333ea", "#be123c", "#0e7490", "#4338ca", "#a21caf"];
const idleLimit = 120000;
const validText = (value: unknown, max: number): value is string =>
  typeof value === "string" && value.length <= max && value.trim().length > 0 &&
  !/[\u0000-\u001f\u007f\u202a-\u202e\u2066-\u2069]/.test(value);
const natural = (n: unknown): n is number => Number.isSafeInteger(n) && Number(n) >= 0;

function validSnapshot(value: unknown): value is OfficePresenceSnapshot {
  const packet = value as Partial<OfficePresenceSnapshot> | null;
  if (!packet || !natural(packet.documentId) || !natural(packet.version) || !natural(packet.sequence)
    || !Array.isArray(packet.participants) || packet.participants.length > 256) return false;
  const ids = new Set<string>();
  for (const member of packet.participants) {
    if (!member || !validText(member.sessionId, 128) || ids.has(member.sessionId)
      || !validText(member.userId, 128) || !validText(member.name, 80)
      || !["editor", "viewer"].includes(member.role) || !natural(member.idleMs)
      || !(member.selection === null || validText(member.selection, 160))) return false;
    ids.add(member.sessionId);
  }
  return true;
}

type Participant = Omit<OfficePresence, "idleMs"> & { color: string; expires: number };
export interface PresenceState {
  status: "waiting" | "online" | "offline" | "invalid" | "mismatch";
  sequence: number;
  version?: number;
  members: Participant[];
}

export function createOfficePresence(documentId: number, version: number, now = Date.now) {
  let state: PresenceState = {status:"waiting", sequence:-1, members:[]};

  function expire() {
    const time = now();
    const members = state.members.filter(member => member.expires > time);
    if (members.length !== state.members.length) state = {...state, members};
    return state;
  }

  function receive(packet: unknown) {
    if (!validSnapshot(packet)) {
      state = {...state, status:"invalid", members:[]};
      return state;
    }
    if (packet.documentId !== documentId || packet.sequence <= state.sequence) return expire();
    const {sequence, version: remote} = packet;
    if (remote !== version) {
      state = {status:"mismatch", sequence, version:remote, members:[]};
      return state;
    }
    const time = now();
    const active = packet.participants.filter(member => member.idleMs < idleLimit)
      .sort((a,b) => a.sessionId < b.sessionId ? -1 : a.sessionId > b.sessionId ? 1 : 0);
    const previous = new Map(expire().members.map(member => [member.sessionId, member]));
    const used = new Set(active.map(member => previous.get(member.sessionId)?.color));
    const members = active.map(({sessionId, userId, name, role, selection, idleMs}, index) => {
      const color = previous.get(sessionId)?.color ?? colors.find(c => !used.has(c)) ?? colors[index % colors.length];
      used.add(color);
      return {sessionId, userId, name, role, selection, color, expires:time + idleLimit - idleMs};
    });
    state = {status:"online", sequence, version:remote, members};
    return state;
  }

  function disconnect() {
    state = {...state, status:"offline", members:[]};
    return state;
  }
  return {receive, disconnect, expire};
}
