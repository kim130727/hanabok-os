/**
 * Hanabok Office — 공통 편집 명령 계층 (Command Adapter)
 * BetterOffice(DOCX/XLSX/PPTX) 및 rhwp(HWP/HWPX)의 내부 데이터 구조와
 * 상위 UI(리본 메뉴, 툴바, AI 사이드바)를 분리한다.
 */

export interface CommandState {
  enabled: boolean;
  disabledReason?: string;
  active?: boolean;
  mixed?: boolean;
  value?: unknown;
  label?: string;
}

export interface EditorSelectionSnapshot {
  kind: "text" | "cell" | "slide" | "field" | "none";
  summary?: string;
}

export interface CommandAdapterCapabilities {
  engine: "rhwp" | "betteroffice-docx" | "betteroffice-xlsx" | "betteroffice-pptx";
  supportsUndoRedo: boolean;
  supportsCommandStore: boolean;
  supportsStructuredExport: boolean;
  supportsContentControlsOrFields: boolean;
  supportsProposals: boolean;
}

export interface ChurchOfficeCommandAdapter {
  execute(commandId: string, args?: unknown): Promise<boolean>;
  executeWithFeedback?(commandId:string,args?:unknown):Promise<{ok:boolean;reason?:string}>;
  canExecute(commandId: string, args?: unknown): boolean;
  getCommandState(commandId: string, args?: unknown): CommandState;
  getSelection(): EditorSelectionSnapshot;
  getCapabilities(): CommandAdapterCapabilities;
  subscribe(listener: () => void): () => void;
  undo(): Promise<boolean>;
  redo(): Promise<boolean>;
}

/**
 * BetterOffice 공식 command store(api.commands)를 ChurchOfficeCommandAdapter로 감싼다.
 */
export function createBetterOfficeCommandAdapter(
  engine: "betteroffice-docx" | "betteroffice-xlsx" | "betteroffice-pptx",
  commandStore: {
    execute?: (id: string, payload?: unknown) => Promise<unknown> | unknown;
    getState: (id: string, args?: unknown) => { enabled: boolean; disabledReason?: string | {code:string;message:string}; active?: boolean | "mixed"; value?: unknown };
    subscribe?: (listener: () => void) => () => void;
  } | null
): ChurchOfficeCommandAdapter {
  function refused(error:unknown) {
    const e=error as {code?:string;status?:number;name?:string;message?:string}|null;
    const denied=e?.status===401 || e?.status===403 || e?.name==="NotAllowedError" ||
      ["FORBIDDEN","PERMISSION_DENIED","READ_ONLY","CLIPBOARD_DENIED","HOST_REFUSED","SHEET_PROTECTED"].includes(String(e?.code??error).toUpperCase().replaceAll("-","_"));
    return {ok:false,reason:denied?"명령을 실행할 권한이 없습니다.":e?.code ? e.message : undefined};
  }
  const explain=(reason?:string|{code:string;message:string})=>typeof reason==="string"?reason:refused(reason).reason;
  async function executeWithFeedback(id:string,args?:unknown) {
    if(!commandStore?.execute) return {ok:false,reason:"편집기가 준비되지 않았습니다."};
    try {
      const state=commandStore.getState(id,args??null);
      if(!state.enabled) return {ok:false,reason:explain(state.disabledReason)};
      const result=await commandStore.execute(id,args??null);
      if(result && typeof result==="object" && "ok" in result && result.ok) return {ok:true};
      return refused(result && typeof result==="object" && "failure" in result ? result.failure : result);
    } catch(error) {
      return refused(error);
    }
  }
  return {
    executeWithFeedback,
    async execute(commandId: string, args?: unknown): Promise<boolean> {
      return (await executeWithFeedback(commandId,args)).ok;
    },
    canExecute(commandId: string, args?: unknown): boolean {
      return this.getCommandState(commandId, args).enabled;
    },
    getCommandState(commandId: string, args?: unknown): CommandState {
      try {
        const state = commandStore?.getState(commandId, args ?? null);
        return { enabled: state?.enabled === true, ...(state?.disabledReason ? {disabledReason:explain(state.disabledReason)}:{}), active: state?.active === true, mixed: state?.active === "mixed", value: state?.value };
      } catch {
        return { enabled: false };
      }
    },
    getSelection(): EditorSelectionSnapshot {
      return {
        kind:
          engine === "betteroffice-xlsx"
            ? "cell"
            : engine === "betteroffice-pptx"
            ? "slide"
            : "text",
      };
    },
    getCapabilities(): CommandAdapterCapabilities {
      return {
        engine,
        supportsUndoRedo: Boolean(commandStore?.execute),
        supportsCommandStore: Boolean(commandStore),
        supportsStructuredExport: true,
        supportsContentControlsOrFields: engine === "betteroffice-docx",
        supportsProposals: true,
      };
    },
    subscribe(listener: () => void): () => void {
      if (commandStore?.subscribe) {
        return commandStore.subscribe(listener);
      }
      return () => {};
    },
    async undo(): Promise<boolean> {
      return this.execute("undo");
    },
    async redo(): Promise<boolean> {
      return this.execute("redo");
    },
  };
}
