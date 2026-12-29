import { cpSync, existsSync, mkdirSync, rmSync, writeFileSync } from "node:fs";
import { execSync } from "node:child_process";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = dirname(fileURLToPath(import.meta.url));
const OS_ROOT = resolve(__dirname, "..");
const PROJECTS_ROOT = resolve(OS_ROOT, "..");
const MODULES_DIR = resolve(OS_ROOT, "src", "modules");

const MODULE_MAP = {
  office: {
    repoDir: resolve(PROJECTS_ROOT, "hanabok-office"),
    copies: [
      { from: "src", to: resolve(MODULES_DIR, "office") },
      { from: "font", to: resolve(OS_ROOT, "public", "fonts"), optional: true },
    ],
  },
  erp: {
    repoDir: resolve(PROJECTS_ROOT, "hanabok-erp"),
    copies: [
      { from: "src", to: resolve(MODULES_DIR, "erp") },
      { from: "contracts", to: resolve(MODULES_DIR, "contracts") },
    ],
  },
  members: {
    repoDir: resolve(PROJECTS_ROOT, "hanabok-members"),
    copies: [{ from: "src", to: resolve(MODULES_DIR, "members") }],
  },
};

function getGitInfo(repoDir) {
  try {
    const commit = execSync("git rev-parse --short HEAD", {
      cwd: repoDir,
      encoding: "utf8",
      stdio: ["ignore", "pipe", "ignore"],
    }).trim();
    const branch = execSync("git rev-parse --abbrev-ref HEAD", {
      cwd: repoDir,
      encoding: "utf8",
      stdio: ["ignore", "pipe", "ignore"],
    }).trim();
    const dirty =
      execSync("git status --porcelain", {
        cwd: repoDir,
        encoding: "utf8",
        stdio: ["ignore", "pipe", "ignore"],
      }).trim().length > 0;
    return { branch, commit, dirty };
  } catch {
    return { branch: "unknown", commit: "unknown", dirty: false };
  }
}

const args = process.argv.slice(2).map((a) => a.trim().toLowerCase()).filter(Boolean);
const targets = args.length > 0 ? args : ["office", "erp", "members"];

for (const name of targets) {
  if (!(name in MODULE_MAP)) {
    console.error(`알 수 없는 모듈입니다: "${name}" (사용 가능: office, erp, members)`);
    process.exit(1);
  }
}

mkdirSync(MODULES_DIR, { recursive: true });

const manifestPath = resolve(MODULES_DIR, "SYNC_MANIFEST.json");
let manifest = { updatedAt: "", modules: {} };
if (existsSync(manifestPath)) {
  try {
    manifest = JSON.parse(
      execSync(`node -e "console.log(require('fs').readFileSync(process.argv[1],'utf8'))" "${manifestPath}"`, {
        encoding: "utf8",
      }),
    );
  } catch {
    manifest = { updatedAt: "", modules: {} };
  }
}

for (const name of targets) {
  const spec = MODULE_MAP[name];
  if (!existsSync(spec.repoDir)) {
    console.error(`원본 저장소를 찾을 수 없습니다: ${spec.repoDir}`);
    process.exit(1);
  }

  for (const item of spec.copies) {
    const srcPath = resolve(spec.repoDir, item.from);
    if (!existsSync(srcPath)) {
      if (item.optional) continue;
      console.error(`원본 경로가 없습니다: ${srcPath}`);
      process.exit(1);
    }
    rmSync(item.to, { recursive: true, force: true });
    mkdirSync(dirname(item.to), { recursive: true });
    cpSync(srcPath, item.to, { recursive: true });
  }

  const git = getGitInfo(spec.repoDir);
  manifest.modules[name] = {
    sourceRepo: spec.repoDir,
    ...git,
    syncedAt: new Date().toISOString(),
  };
  console.log(
    `[완료] ${name} 동기화됨 (${git.branch}@${git.commit}${git.dirty ? ", 미커밋 변경 포함" : ""})`,
  );
}

manifest.updatedAt = new Date().toISOString();
writeFileSync(manifestPath, JSON.stringify(manifest, null, 2) + "\n", "utf8");
console.log(`\n동기화 기록 저장: src/modules/SYNC_MANIFEST.json`);
console.log(`다음 단계: npm test && npm run build 로 검증 후 배포하세요.`);
