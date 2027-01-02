import React, { useState } from "react";
import { createRoot } from "react-dom/client";
import { fixture, forms } from "./office-fixture.mjs";
import { loadOfficeReview } from "../src/agent/Review";
import { createTenantOfficePort } from "../src/adapters/officeAdapter";
import { subscribeLocalWorkspace } from "../src/local/localWorkspaceStore";
import { OfficeStorage } from "../src/modules/office/adapters/office/storage";
import { useOfficeFile } from "../src/modules/office/components/useOfficeFile";
import "../src/index.css";

async function mount() {
  const { OfficeReview } = await loadOfficeReview();
  const f = fixture();
  const { buildBoundOfficeBinary } =
    await import("../src/modules/office/adapters/office/templateBinder");
  const source = await buildBoundOfficeBinary({
    ...forms[0],
    dataJson: { subject: "원본", date: "2027-01-02" },
    documentTitle: "원본",
  });
  const api = createTenantOfficePort(
    {
      id: "local",
      name: "합성교회",
      storageProvider: "local",
      firebase: null,
      isDemo: true,
    },
    null,
    null,
    null,
  );
  const { document: doc } = await api.uploadDocument({
    file: new File([source.bytes!.slice().buffer], "source.docx"),
    title: "합성 원본",
    visibility: "PRIVATE",
  });
  const snapshot = async () =>
    JSON.stringify([
      await api.listDocuments(),
      await api.getDocument(doc.id),
      Array.from(new Uint8Array((await api.getDocumentBytes(doc.id)).buffer)),
    ]);
  const before = await snapshot();
  const counts = {
    autoSave: 0,
    saveDocumentBytes: 0,
    uploadDocument: 0,
    writes: 0,
  };
  subscribeLocalWorkspace(() => counts.writes++);
  const tracked = new Proxy(api, {
    get(port, k) {
      const fn = Reflect.get(port, k);
      if (k !== "saveDocumentBytes" && k !== "uploadDocument") return fn;
      return (...args: unknown[]) => {
        counts[k]++;
        return fn.apply(port, args);
      };
    },
  });
  function Editor() {
    const editor = useOfficeFile(
      doc,
      "DOCX",
      true,
      async () => {
        counts.autoSave++;
        return source.bytes;
      },
      () => {},
      { autoSaveDelayMs: 40 },
    );
    return (
      <output data-testid="editor">
        {editor.autoSaveEnabled && !editor.dirty ? "원본 유지" : "변경"}
      </output>
    );
  }
  function Demo() {
    const [key, setKey] = useState(0);
    const [notice, setNotice] = useState("");
    return (
      <main className="mx-auto max-w-2xl p-3">
        <OfficeStorage.Provider value={tracked}>
          <Editor />
        </OfficeStorage.Provider>
        <button
          onClick={() => {
            f.p.document.tab += "x";
            setKey(key + 1);
            setNotice("활성 탭 변경 · 다시 검토하세요.");
          }}
        >
          탭 변경
        </button>
        <p>{notice}</p>
        <OfficeReview
          viewKey={String(key)}
          activeId={f.p.document.id}
          select={(id) => {
            f.p.document.id = id;
            setKey(key + 1);
          }}
          session={f.session}
        />
        <button
          onClick={async () => {
            setNotice(
              JSON.stringify({
                same: before === (await snapshot()),
                ...counts,
                builds: f.metrics.filter((m: unknown[]) => m[0] === "build")
                  .length,
              }),
            );
          }}
        >
          원본 대조
        </button>
      </main>
    );
  }
  createRoot(document.getElementById("root")!).render(<Demo />);
}
if (
  import.meta.env.DEV &&
  ["localhost", "127.0.0.1"].includes(location.hostname)
)
  void mount();
