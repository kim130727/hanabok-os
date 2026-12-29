import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useState,
  type ReactNode,
} from "react";
import {
  createUserWithEmailAndPassword,
  onAuthStateChanged,
  signInWithEmailAndPassword,
  signOut as firebaseSignOut,
  type User,
} from "firebase/auth";
import {
  fetchChurchAccessGrant,
  getTenantFirebase,
  type TenantFirebaseBundle,
} from "./firebasePool";
import {
  fetchRemoteTenantConfig,
  listKnownTenants,
  removeCustomTenant,
  resolveTenantFromLocation,
  saveCustomTenant,
} from "./registry";
import type {
  ChurchAccessGrant,
  ChurchTenantConfig,
  HanabokModuleId,
} from "./types";

interface TenantContextValue {
  resolving: boolean;
  selectedChurchId: string | null;
  tenants: ChurchTenantConfig[];
  activeTenant: ChurchTenantConfig | null;
  activeModule: HanabokModuleId | null;
  setActiveModule: (moduleId: HanabokModuleId | null) => void;
  firebase: TenantFirebaseBundle | null;
  user: User | null;
  access: ChurchAccessGrant | null;
  authReady: boolean;
  accessLoading: boolean;
  selectChurch: (churchId: string | null) => void;
  upsertCustomTenant: (tenant: ChurchTenantConfig) => void;
  deleteCustomTenant: (churchId: string) => void;
  signIn: (email: string, password: string) => Promise<void>;
  signUp: (email: string, password: string) => Promise<void>;
  signOut: () => Promise<void>;
  getIdToken: () => Promise<string | null>;
}

const TenantContext = createContext<TenantContextValue | null>(null);

export function TenantProvider({ children }: { children: ReactNode }) {
  const [tenants, setTenants] = useState<ChurchTenantConfig[]>(() =>
    listKnownTenants(),
  );

  const initialResolution = useMemo(
    () =>
      resolveTenantFromLocation(
        typeof window !== "undefined"
          ? window.location
          : { hostname: "localhost", pathname: "/", search: "" },
      ),
    [],
  );

  const selectedChurchId = initialResolution.churchId;
  const [resolving, setResolving] = useState(!!selectedChurchId && selectedChurchId !== "demo");
  const [activeModule, setActiveModuleState] = useState<HanabokModuleId | null>(
    initialResolution.moduleId,
  );

  const activeTenant = useMemo(
    () => tenants.find((t) => t.id === selectedChurchId) ?? null,
    [tenants, selectedChurchId],
  );

  // 런타임 Cloudflare Pages Function(/api/tenants/:churchId)에서 최신 공개 설정 보강
  useEffect(() => {
    if (!selectedChurchId || selectedChurchId === "demo") return;
    let cancelled = false;
    void fetchRemoteTenantConfig(selectedChurchId).then((remote) => {
      if (cancelled) return;
      setResolving(false);
      if (!remote) return;
      setTenants((prev) => {
        const exists = prev.some((t) => t.id === remote.id);
        if (!exists) return [...prev, remote];
        return prev.map((t) => (t.id === remote.id ? { ...t, ...remote } : t));
      });
    });
    return () => {
      cancelled = true;
    };
  }, [selectedChurchId]);

  const firebase = useMemo(
    () => (!resolving && activeTenant ? getTenantFirebase(activeTenant) : null),
    [activeTenant, resolving],
  );

  const [user, setUser] = useState<User | null>(null);
  const [authReady, setAuthReady] = useState(false);
  const [access, setAccess] = useState<ChurchAccessGrant | null>(null);
  const [accessLoading, setAccessLoading] = useState(false);

  // 선택된 교회의 독립 Firebase Auth 상태 구독
  useEffect(() => {
    if (!firebase) {
      setUser(null);
      setAccess(null);
      setAuthReady(true);
      return;
    }
    setAuthReady(false);
    const unsubscribe = onAuthStateChanged(
      firebase.auth,
      (nextUser) => {
        setAccess(null);
        setAccessLoading(!!nextUser);
        setUser(nextUser);
        setAuthReady(true);
      },
      () => {
        setUser(null);
        setAuthReady(true);
      },
    );
    return unsubscribe;
  }, [firebase]);

  // 로그인된 사용자의 교회 접근 권한(access/{uid}) 조회
  useEffect(() => {
    if (!activeTenant) {
      setAccess(null);
      return;
    }
    if (activeTenant.isDemo) {
      setAccess({
        active: true,
        roles: ["CHURCH_ADMIN", "PASTOR", "FINANCE"],
        departmentIds: ["dept-admin", "dept-edu"],
        displayName: "체험 관리자",
      });
      return;
    }
    if (!firebase || !user) {
      setAccess(null);
      return;
    }
    let cancelled = false;
    setAccessLoading(true);
    void fetchChurchAccessGrant(activeTenant, firebase.db, user.uid)
      .then((grant) => {
        if (!cancelled) setAccess(grant);
      })
      .finally(() => {
        if (!cancelled) setAccessLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, [activeTenant, firebase, user]);

  const selectChurch = useCallback((churchId: string | null) => {
    // New documents isolate each church's auth and module state.
    window.location.assign(churchId ? `/c/${churchId}` : "/login");
  }, []);

  useEffect(() => {
    function restoreRoute() {
      const route = resolveTenantFromLocation(window.location);
      if (route.churchId !== selectedChurchId) {
        // Reinitialize authentication when history crosses church boundaries.
        window.location.reload();
        return;
      }
      setActiveModuleState(route.moduleId);
    }
    window.addEventListener("popstate", restoreRoute);
    return () => window.removeEventListener("popstate", restoreRoute);
  }, [selectedChurchId]);

  const setActiveModule = useCallback(
    (moduleId: HanabokModuleId | null) => {
      setActiveModuleState(moduleId);
      if (typeof window !== "undefined" && selectedChurchId) {
        const path = `/c/${selectedChurchId}${moduleId ? "/" + moduleId : ""}`;
        if (window.location.pathname !== path) window.history.pushState(null, "", path);
        window.scrollTo(0, 0);
      }
    },
    [selectedChurchId],
  );

  const upsertCustomTenant = useCallback((tenant: ChurchTenantConfig) => {
    saveCustomTenant(tenant);
    setTenants(listKnownTenants());
  }, []);

  const deleteCustomTenant = useCallback(
    (churchId: string) => {
      removeCustomTenant(churchId);
      setTenants(listKnownTenants());
      if (selectedChurchId === churchId) {
        selectChurch(null);
      }
    },
    [selectedChurchId, selectChurch],
  );

  const signIn = useCallback(
    async (email: string, password: string) => {
      if (!firebase) throw new Error("이 교회의 Firebase 인증이 아직 연결되지 않았습니다.");
      await signInWithEmailAndPassword(firebase.auth, email, password);
    },
    [firebase],
  );

  const signUp = useCallback(
    async (email: string, password: string) => {
      if (!firebase) throw new Error("이 교회의 Firebase 인증이 아직 연결되지 않았습니다.");
      await createUserWithEmailAndPassword(firebase.auth, email, password);
    },
    [firebase],
  );

  const signOut = useCallback(async () => {
    if (!firebase) return;
    await firebaseSignOut(firebase.auth);
  }, [firebase]);

  const getIdToken = useCallback(async () => {
    if (!firebase?.auth.currentUser) return null;
    return firebase.auth.currentUser.getIdToken();
  }, [firebase]);

  const value = useMemo<TenantContextValue>(
    () => ({
      resolving,
      selectedChurchId,
      tenants,
      activeTenant,
      activeModule,
      setActiveModule,
      firebase,
      user,
      access,
      authReady,
      accessLoading,
      selectChurch,
      upsertCustomTenant,
      deleteCustomTenant,
      signIn,
      signUp,
      signOut,
      getIdToken,
    }),
    [
      resolving,
      selectedChurchId,
      tenants,
      activeTenant,
      activeModule,
      setActiveModule,
      firebase,
      user,
      access,
      authReady,
      accessLoading,
      selectChurch,
      upsertCustomTenant,
      deleteCustomTenant,
      signIn,
      signUp,
      signOut,
      getIdToken,
    ],
  );

  return (
    <TenantContext.Provider value={value}>{children}</TenantContext.Provider>
  );
}

export function useTenant(): TenantContextValue {
  const ctx = useContext(TenantContext);
  if (!ctx) throw new Error("useTenant는 TenantProvider 내부에서 사용해야 합니다.");
  return ctx;
}
