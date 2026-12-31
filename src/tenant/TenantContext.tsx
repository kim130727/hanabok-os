import {
  createContext,
  useCallback,
  useContext,
  useEffect,
  useMemo,
  useRef,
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
  fetchPlatformAdminGrant,
  fetchUserMemberships,
  getTenantFirebase,
  getUnifiedFirebase,
  type TenantFirebaseBundle,
} from "./firebasePool";
import {
  fetchRemoteTenantConfig,
  fetchUnifiedRuntimeConfig,
  getEnvUnifiedFirebaseConfig,
  listKnownTenants,
  removeCustomTenant,
  resolveTenantFromLocation,
  saveCustomTenant,
} from "./registry";
import type {
  ChurchAccessGrant,
  ChurchFirebaseConfig,
  ChurchTenantConfig,
  HanabokModuleId,
  PlatformAdminGrant,
  TenantResolution,
  UserChurchMembership,
} from "./types";

interface TenantContextValue {
  resolving: boolean;
  unifiedConfig: ChurchFirebaseConfig | null;
  isUnifiedMode: boolean;
  routeKind: NonNullable<TenantResolution["routeKind"]>;
  selectedChurchId: string | null;
  tenants: ChurchTenantConfig[];
  activeTenant: ChurchTenantConfig | null;
  activeModule: HanabokModuleId | null;
  setActiveModule: (moduleId: HanabokModuleId | null) => void;
  firebase: TenantFirebaseBundle | null;
  user: User | null;
  access: ChurchAccessGrant | null;
  memberships: UserChurchMembership[];
  platformAdmin: PlatformAdminGrant | null;
  authReady: boolean;
  accessLoading: boolean;
  selectChurch: (churchId: string | null) => void;
  refreshAccess: () => Promise<void>;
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
  const [unifiedConfig, setUnifiedConfig] = useState<ChurchFirebaseConfig | null>(
    () => getEnvUnifiedFirebaseConfig(),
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
  const routeKind = initialResolution.routeKind ?? "portal";
  const isLocalId = selectedChurchId === "demo" || selectedChurchId === "local";
  const [resolving, setResolving] = useState(!!selectedChurchId && !isLocalId);
  const [activeModule, setActiveModuleState] = useState<HanabokModuleId | null>(
    initialResolution.moduleId,
  );

  // 통합형 공용 Firebase 런타임 설정 조회 (/api/config)
  useEffect(() => {
    if (unifiedConfig) return;
    let cancelled = false;
    void fetchUnifiedRuntimeConfig().then((cfg) => {
      if (cancelled || !cfg?.firebase) return;
      setUnifiedConfig(cfg.firebase);
    });
    return () => {
      cancelled = true;
    };
  }, [unifiedConfig]);

  // 런타임 Cloudflare Worker(/api/tenants/:churchId)에서 최신 공개 설정 보강
  useEffect(() => {
    if (!selectedChurchId || isLocalId) return;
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

  const activeTenant = useMemo(() => {
    if (!selectedChurchId) return null;
    const found = tenants.find((t) => t.id === selectedChurchId);
    if (found) {
      if (unifiedConfig && !found.isDemo && found.mode !== "standalone") {
        return {
          ...found,
          mode: "unified" as const,
          firestoreLayout: "scoped" as const,
        };
      }
      return found;
    }
    // 통합 모드에서 원격 조회 실패 시에도 미등록 교회를 임의로 생성하지 않음
    return null;
  }, [tenants, selectedChurchId, unifiedConfig]);

  const isUnifiedMode = Boolean(
    unifiedConfig && (!activeTenant || (!activeTenant.isDemo && activeTenant.mode !== "standalone")),
  );

  const firebase = useMemo(() => {
    if (activeTenant?.isDemo) return null;
    if (activeTenant) {
      if (resolving && !unifiedConfig) return null;
      return getTenantFirebase(activeTenant, unifiedConfig);
    }
    // 교회가 선택되지 않은 /login, /admin 등에서도 통합형 Firebase 인증을 사용할 수 있도록 공용 번들 제공
    if (unifiedConfig) {
      return getUnifiedFirebase(unifiedConfig);
    }
    return null;
  }, [activeTenant, resolving, unifiedConfig]);

  const [user, setUser] = useState<User | null>(null);
  const [authReady, setAuthReady] = useState(false);
  const [access, setAccess] = useState<ChurchAccessGrant | null>(null);
  const [accessLoading, setAccessLoading] = useState(false);
  const [memberships, setMemberships] = useState<UserChurchMembership[]>([]);
  const [platformAdmin, setPlatformAdmin] = useState<PlatformAdminGrant | null>(null);

  // 교회 전환 시 뒤늦게 도착한 이전 요청 결과를 폐기하기 위한 세대 카운터
  const accessEpochRef = useRef(0);

  // Firebase Auth 상태 구독
  useEffect(() => {
    if (!firebase) {
      setUser(null);
      setAccess(null);
      setMemberships([]);
      setPlatformAdmin(null);
      setAuthReady(true);
      return;
    }
    setAuthReady(false);
    const unsubscribe = onAuthStateChanged(
      firebase.auth,
      (nextUser) => {
        accessEpochRef.current += 1;
        setAccess(null);
        setAccessLoading(!!nextUser && !!activeTenant && !activeTenant.isDemo);
        setUser(nextUser);
        setAuthReady(true);
      },
      () => {
        setUser(null);
        setMemberships([]);
        setPlatformAdmin(null);
        setAuthReady(true);
      },
    );
    return unsubscribe;
  }, [firebase, activeTenant]);

  // 통합 모드: 내 교회 목록(memberships) 및 플랫폼 운영자 권한 조회
  useEffect(() => {
    if (!firebase || !user || firebase.mode !== "unified") {
      setMemberships([]);
      setPlatformAdmin(null);
      return;
    }
    let cancelled = false;
    void Promise.all([
      fetchUserMemberships(firebase.db, user.uid),
      fetchPlatformAdminGrant(firebase.db, user.uid),
    ]).then(([nextMemberships, nextPlatformAdmin]) => {
      if (cancelled) return;
      setMemberships(nextMemberships);
      setPlatformAdmin(nextPlatformAdmin);
      // memberships 색인에 있는 교회를 로컬 목록에 보강 (권한 근거는 아니며 표시용)
      if (nextMemberships.length > 0) {
        setTenants((prev) => {
          const map = new Map(prev.map((t) => [t.id, t]));
          for (const m of nextMemberships) {
            if (!map.has(m.churchId)) {
              map.set(m.churchId, {
                id: m.churchId,
                name: m.churchName,
                storageProvider: "r2",
                mode: "unified",
                firestoreLayout: "scoped",
                firebase: null,
              });
            }
          }
          return Array.from(map.values());
        });
      }
    });
    return () => {
      cancelled = true;
    };
  }, [firebase, user]);

  const loadCurrentAccess = useCallback(async () => {
    const epoch = ++accessEpochRef.current;
    if (!activeTenant) {
      setAccess(null);
      setAccessLoading(false);
      return;
    }
    if (activeTenant.isDemo) {
      setAccess({
        active: true,
        roles: ["CHURCH_ADMIN", "PASTOR", "FINANCE"],
        departmentIds: ["dept-admin", "dept-edu"],
        roleAssignments: [{ roleId: "CHURCH_ADMIN", departmentId: null }],
        displayName: "로컬 사용자",
      });
      setAccessLoading(false);
      return;
    }
    if (!firebase || !user) {
      setAccess(null);
      setAccessLoading(false);
      return;
    }
    setAccess(null);
    setAccessLoading(true);
    try {
      const grant = await fetchChurchAccessGrant(activeTenant, firebase.db, user.uid);
      if (accessEpochRef.current !== epoch) return;
      setAccess(grant);
    } finally {
      if (accessEpochRef.current === epoch) {
        setAccessLoading(false);
      }
    }
  }, [activeTenant, firebase, user]);

  // 로그인된 사용자의 교회 접근 권한(churches/{churchId}/access/{uid}) 조회
  useEffect(() => {
    void loadCurrentAccess();
    return () => {
      accessEpochRef.current += 1;
    };
  }, [loadCurrentAccess]);

  const selectChurch = useCallback((churchId: string | null) => {
    // 교회 전환 시 이전 구독·캐시·모듈 상태를 완전히 초기화하기 위해 문서 전환을 수행합니다.
    accessEpochRef.current += 1;
    setAccess(null);
    window.location.assign(churchId ? `/c/${churchId}` : "/login");
  }, []);

  useEffect(() => {
    function restoreRoute() {
      const route = resolveTenantFromLocation(window.location);
      if (route.churchId !== selectedChurchId || (route.routeKind ?? "portal") !== routeKind) {
        window.location.reload();
        return;
      }
      setActiveModuleState(route.moduleId);
    }
    window.addEventListener("popstate", restoreRoute);
    return () => window.removeEventListener("popstate", restoreRoute);
  }, [selectedChurchId, routeKind]);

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
      if (!firebase) throw new Error("Firebase 인증이 아직 연결되지 않았습니다.");
      await signInWithEmailAndPassword(firebase.auth, email, password);
    },
    [firebase],
  );

  const signUp = useCallback(
    async (email: string, password: string) => {
      if (!firebase) throw new Error("Firebase 인증이 아직 연결되지 않았습니다.");
      await createUserWithEmailAndPassword(firebase.auth, email, password);
    },
    [firebase],
  );

  const signOut = useCallback(async () => {
    if (!firebase) return;
    accessEpochRef.current += 1;
    setAccess(null);
    setMemberships([]);
    setPlatformAdmin(null);
    await firebaseSignOut(firebase.auth);
  }, [firebase]);

  const getIdToken = useCallback(async () => {
    if (!firebase?.auth.currentUser) return null;
    return firebase.auth.currentUser.getIdToken();
  }, [firebase]);

  const value = useMemo<TenantContextValue>(
    () => ({
      resolving,
      unifiedConfig,
      isUnifiedMode,
      routeKind,
      selectedChurchId,
      tenants,
      activeTenant,
      activeModule,
      setActiveModule,
      firebase,
      user,
      access,
      memberships,
      platformAdmin,
      authReady,
      accessLoading,
      selectChurch,
      refreshAccess: loadCurrentAccess,
      upsertCustomTenant,
      deleteCustomTenant,
      signIn,
      signUp,
      signOut,
      getIdToken,
    }),
    [
      resolving,
      unifiedConfig,
      isUnifiedMode,
      routeKind,
      selectedChurchId,
      tenants,
      activeTenant,
      activeModule,
      setActiveModule,
      firebase,
      user,
      access,
      memberships,
      platformAdmin,
      authReady,
      accessLoading,
      selectChurch,
      loadCurrentAccess,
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
