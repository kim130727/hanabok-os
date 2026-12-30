import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import "./index.css";
import { App } from "./App";

window.addEventListener("vite:preloadError", (event) => {
  event.preventDefault();
  const key = "hanabok:chunk-reload";
  const now = Date.now();
  try {
    const last = Number(sessionStorage.getItem(key) || "0");
    if (now - last > 15_000) {
      sessionStorage.setItem(key, String(now));
      window.location.reload();
    }
  } catch {
    window.location.reload();
  }
});

createRoot(document.getElementById("root")!).render(
  <StrictMode>
    <App />
  </StrictMode>,
);
