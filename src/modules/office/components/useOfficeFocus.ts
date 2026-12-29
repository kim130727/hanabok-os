import { useId, useLayoutEffect, type RefObject } from "react";

const controls = 'button:enabled,input:enabled:not([type="hidden"]),select:enabled,textarea:enabled,a[href],summary,[tabindex],[contenteditable="true"]';

function trapTab(event: KeyboardEvent) {
  if (event.key !== "Tab" || event.defaultPrevented || event.isComposing || event.altKey || event.metaKey || event.ctrlKey) return;
  const dialog = event.currentTarget as HTMLDialogElement;
  const items = Array.from(dialog.querySelectorAll<HTMLElement>(controls)).filter(el =>
    el.tabIndex >= 0 && !el.matches(":disabled") && !el.closest("[inert],[hidden]") &&
    el.getClientRects().length && getComputedStyle(el).visibility === "visible"
  );
  const index = items.indexOf(dialog.ownerDocument.activeElement as HTMLElement);
  if (index < 0 || (event.shiftKey ? index === 0 : index === items.length - 1)) {
    event.preventDefault();
    (event.shiftKey ? items.at(-1) : items[0])?.focus();
  }
}

// Capture the invoker before showModal moves focus. Close before React detaches the node.
export function useModalFocus(ref: RefObject<HTMLDialogElement|null>, active = true) {
  useLayoutEffect(()=>{
    const dialog = ref.current;
    if (!active || !dialog) return;
    const invoker = dialog.ownerDocument.activeElement;
    dialog.showModal();
    dialog.querySelector<HTMLElement>("[data-initial-focus]")?.focus();
    dialog.addEventListener("keydown",trapTab);
    return ()=>{
      dialog.removeEventListener("keydown",trapTab);
      dialog.close();
      if (invoker instanceof HTMLElement && invoker.isConnected && !invoker.matches(":disabled") &&
          dialog.ownerDocument.activeElement === dialog.ownerDocument.body) invoker.focus();
    };
  },[ref,active]);
}

// Keep native pointer titles and expose the same hint on keyboard focus.
export function useRibbonHints(ref:RefObject<HTMLDivElement|null>) {
  const id=useId();
  useLayoutEffect(()=>{
    const root=ref.current;
    if(!root) return;
    const hint=root.ownerDocument.createElement("span");
    hint.id=id;
    hint.setAttribute("role","tooltip");
    hint.className="hb-keyboard-hint";
    let anchor:HTMLElement|null=null;
    function hide(){
      if(!anchor) return;
      const other=(anchor.getAttribute("aria-describedby")||"").split(/\s+/).filter(token=>token && token!==id);
      if(other.length) anchor.setAttribute("aria-describedby",other.join(" "));
      else anchor.removeAttribute("aria-describedby");
      anchor=null;
      hint.remove();
    }
    function show(event:FocusEvent){
      hide();
      const el=event.target;
      if(!(el instanceof HTMLElement) || !el.title || !el.matches("button:focus-visible,input:focus-visible") ||
         el.closest("dialog,[popover]")) return;
      anchor=el;
      hint.textContent=el.title;
      root!.append(hint);
      el.setAttribute("aria-describedby",[el.getAttribute("aria-describedby"),id].filter(Boolean).join(" "));
      const box=el.getBoundingClientRect();
      hint.style.left=Math.max(4,Math.min(box.left,window.innerWidth-hint.offsetWidth-4))+"px";
      hint.style.top=(box.bottom+hint.offsetHeight+8<window.innerHeight ? box.bottom+4 : Math.max(4,box.top-hint.offsetHeight-4))+"px";
    }
    function escape(event:KeyboardEvent){
      if(anchor && event.key==="Escape" && !event.isComposing) {
        hide();
        event.preventDefault();
        event.stopPropagation();
      }
    }
    root.addEventListener("focusin",show);
    root.addEventListener("focusout",hide);
    root.addEventListener("keydown",escape,true);
    root.addEventListener("pointerdown",hide);
    window.addEventListener("resize",hide);
    window.addEventListener("scroll",hide,true);
    return ()=>{
      hide();
      root.removeEventListener("focusin",show);
      root.removeEventListener("focusout",hide);
      root.removeEventListener("keydown",escape,true);
      root.removeEventListener("pointerdown",hide);
      window.removeEventListener("resize",hide);
      window.removeEventListener("scroll",hide,true);
    };
  },[ref,id]);
}
