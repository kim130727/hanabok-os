import { TenantProvider } from "./tenant/TenantContext";
import { HanabokShell } from "./shell/HanabokShell";

export function App() {
  return (
    <TenantProvider>
      <HanabokShell />
    </TenantProvider>
  );
}
