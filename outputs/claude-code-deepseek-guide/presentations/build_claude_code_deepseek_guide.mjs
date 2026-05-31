import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const workspace = __dirname;
const outputDir = path.join(workspace, "output");
const previewDir = path.join(workspace, "preview");
const finalPptx = path.join(outputDir, "Claude-Code-DeepSeek-CC-Switch-新手安装指南.pptx");
const utilsPath = "C:/Users/41198/.codex/plugins/cache/openai-primary-runtime/presentations/26.521.10419/skills/presentations/scripts/artifact_tool_utils.mjs";

const {
  createSlideContext,
  ensureArtifactToolWorkspace,
  importArtifactTool,
  saveBlobToFile,
} = await import(pathToFileURL(utilsPath).href);

const C = {
  ink: "#1A2428",
  muted: "#5C6A70",
  soft: "#7A8A8F",
  paper: "#F8F4EC",
  panel: "#FFFDF8",
  line: "#DCD2C3",
  sage: "#2F725E",
  sageSoft: "#E4F0EA",
  blue: "#355F8A",
  blueSoft: "#E7EEF6",
  gold: "#A77A2E",
  goldSoft: "#F2E7D0",
  coral: "#A95A4D",
  coralSoft: "#F2DFDB",
  dark: "#223034",
};

const deck = [
  {
    phase: "Start",
    title: "Claude Code + DeepSeek 新手安装指南",
    subtitle: "面向首次安装者：从 Windows 环境准备，到 CC Switch 配置，再到 Claude Code 成功调用 DeepSeek。",
    kind: "cover",
    note: "完成标志：Claude Code 测试请求返回 OK。",
  },
  {
    phase: "Overview",
    title: "先理解整体流程，再开始操作",
    kind: "overview",
    steps: [
      ["准备环境", "确认 Node.js 与 npm 可用"],
      ["安装工具", "安装 Claude Code 与 CC Switch"],
      ["配置接口", "写入 DeepSeek API Key 与官方地址"],
      ["验证运行", "发送最小请求确认成功"],
    ],
    caution: "登录选择页不是切换 DeepSeek 的入口。应先完成配置，再启动 Claude Code。",
  },
  {
    phase: "01 准备环境",
    title: "确认 Windows 已具备 Node.js 与 npm",
    commands: ["node --version", "npm.cmd --version"],
    notes: [
      "Node.js 建议使用 18 或更新版本。",
      "Windows 上使用 npm.cmd 可以避开 PowerShell 脚本策略拦截。",
    ],
    caution: "如果 npm 被提示“禁止运行脚本”，通常不是安装失败，改用 npm.cmd 即可。",
  },
  {
    phase: "02 安装 Claude Code",
    title: "通过官方 npm 包安装 Claude Code",
    commands: ["npm.cmd install -g @anthropic-ai/claude-code", "claude --version"],
    notes: [
      "安装后先查看版本号，确认命令已可用。",
      "如果终端刚安装完仍找不到命令，关闭窗口后重新打开。",
    ],
    caution: "安装到全局工具目录时，系统可能要求授权。只应使用官方包名。",
  },
  {
    phase: "03 打开方式",
    title: "根据终端类型选择启动命令",
    kind: "terminal",
    commands: ["命令提示符 cmd：claude", "PowerShell：claude.cmd"],
    notes: [
      "cmd 通常可以直接运行 claude。",
      "PowerShell 可能会优先执行 claude.ps1，而脚本策略会拦截它。",
    ],
    caution: "看到 PS C:\\...> 说明是 PowerShell；看到 C:\\...> 通常是 cmd。",
  },
  {
    phase: "04 安装 CC Switch",
    title: "安装命令行版 CC Switch，让 provider 可切换",
    commands: ["npm.cmd install -g @adithya-13/cc-switch", "cc-switch --help", "cc-switch list"],
    notes: [
      "如果系统提示 cc-switch 不是命令，说明命令行版尚未安装或终端未刷新。",
      "安装后使用 cc-switch list 查看可用 provider。",
    ],
    caution: "桌面版或其他来源的配置，不一定会自动同步到命令行版。",
  },
  {
    phase: "05 DeepSeek Key",
    title: "DeepSeek 使用 API Key，不使用 Claude 账号登录",
    commands: ["cc-switch doctor", "cc-switch status"],
    notes: [
      "API Key 可在 DeepSeek 平台创建并管理。",
      "Claude Code 读取的是本机配置中的环境变量。",
    ],
    caution: "不要把 API Key 写进聊天、截图或公开文档。只在本机配置或受信工具提示中输入。",
  },
  {
    phase: "06 官方接口",
    title: "Claude Code 应使用 DeepSeek 的 Anthropic 兼容地址",
    commands: [
      "ANTHROPIC_BASE_URL=https://api.deepseek.com/anthropic",
      "ANTHROPIC_MODEL=deepseek-v4-pro[1m]",
      "ANTHROPIC_DEFAULT_HAIKU_MODEL=deepseek-v4-flash",
    ],
    notes: [
      "该地址来自 DeepSeek 官方 Claude Code 集成文档。",
      "它是程序接口，不是网页；浏览器打不开属于正常现象。",
    ],
    caution: "不要使用 platform.deepseek.com/usage 作为 base URL。那是用量网页，不是 API。",
    source: "DeepSeek 官方文档：api-docs.deepseek.com/guides/agent_integrations/claude_code",
  },
  {
    phase: "07 写入配置",
    title: "把 DeepSeek 配置写入 Claude Code 设置文件",
    commands: [
      "%USERPROFILE%\\.claude\\settings.json",
      "ANTHROPIC_AUTH_TOKEN=<DeepSeek API Key>",
      "ANTHROPIC_BASE_URL=https://api.deepseek.com/anthropic",
    ],
    notes: [
      "Claude Code 启动时会读取 settings.json 中的 env 配置。",
      "如果 cc-switch status 显示 unknown，但 URL 是 /anthropic，仍可能是正确配置。",
    ],
    caution: "修改配置后，应关闭旧 Claude Code 窗口并重新启动。",
  },
  {
    phase: "08 验证",
    title: "发送最小请求，确认 Claude Code 已真正连上 DeepSeek",
    commands: ["claude -p \"Reply with OK only\""],
    notes: [
      "成功时，输出应为 OK。",
      "只看到版本号不代表模型可用，必须进行一次真实请求验证。",
    ],
    caution: "如果提示模型不存在，优先检查 base URL 与模型名是否按官方文档填写。",
  },
  {
    phase: "09 日常使用",
    title: "完成配置后，日常启动会变得很简单",
    commands: ["cmd：claude", "PowerShell：claude.cmd"],
    notes: [
      "后续不需要重复安装 Claude Code 或 CC Switch。",
      "更换 API Key、provider 或模型配置后，需要重新打开 Claude Code。",
    ],
    caution: "如果启动后再次出现登录选择页，先退出并检查 settings.json 的 env 配置。",
  },
  {
    phase: "Troubleshooting",
    title: "常见问题可以按这张表排查",
    kind: "table",
    rows: [
      ["现象", "常见原因", "建议处理"],
      ["cc-switch 不是命令", "命令行版未安装或 PATH 未刷新", "安装 @adithya-13/cc-switch 后新开 cmd"],
      ["npm 被禁止运行脚本", "PowerShell 拦截 .ps1 脚本", "改用 npm.cmd"],
      ["模型不存在", "接口地址或模型名不匹配", "使用 DeepSeek 官方 /anthropic 配置"],
      ["浏览器打不开 API 地址", "API 不是网页", "用 Claude Code 测试请求判断"],
    ],
    caution: "最终判断标准是 Claude Code 能否返回内容，而不是 API 地址能否在浏览器里打开。",
  },
];

function addBg(slide, ctx, index, phase) {
  ctx.addShape(slide, { left: 0, top: 0, width: ctx.W, height: ctx.H, fill: C.paper });
  ctx.addShape(slide, { left: 48, top: 42, width: 1184, height: 1, fill: C.line });
  const total = deck.length - 1;
  const progress = Math.max(0.05, Math.min(1, index / total));
  ctx.addShape(slide, { left: 48, top: 42, width: 1184 * progress, height: 3, fill: C.sage });
  ctx.addText(slide, { text: phase, left: 64, top: 58, width: 260, height: 22, fontSize: 12, bold: true, color: C.sage });
  ctx.addText(slide, { text: String(index + 1).padStart(2, "0"), left: 1170, top: 646, width: 48, height: 24, fontSize: 13, color: C.soft, align: "right" });
}

function addTitle(slide, ctx, item) {
  ctx.addText(slide, {
    text: item.title,
    left: 64,
    top: 96,
    width: 770,
    height: 92,
    fontSize: 34,
    bold: true,
    color: C.ink,
    typeface: ctx.fonts.title,
    insets: { left: 0, right: 0, top: 0, bottom: 0 },
  });
}

function addCaution(slide, ctx, item, y = 96) {
  if (!item.caution) return;
  ctx.addShape(slide, { left: 850, top: y, width: 342, height: 126, fill: C.goldSoft, line: ctx.line("#D6B36E", 1) });
  ctx.addText(slide, { text: "注意", left: 876, top: y + 22, width: 70, height: 20, fontSize: 15, bold: true, color: C.gold });
  ctx.addText(slide, {
    text: item.caution,
    left: 876,
    top: y + 52,
    width: 282,
    height: 54,
    fontSize: 15,
    color: C.ink,
    insets: { left: 0, right: 0, top: 0, bottom: 0 },
  });
}

function addFooter(slide, ctx, item) {
  const text = item.source || "Claude Code + CC Switch + DeepSeek Windows 安装流程";
  ctx.addText(slide, { text, left: 64, top: 654, width: 920, height: 18, fontSize: 9, color: C.soft });
}

function addCommandBlock(slide, ctx, commands, x = 64, y = 260, w = 700, h = 210) {
  ctx.addShape(slide, { left: x, top: y, width: w, height: h, fill: C.dark, line: ctx.line("#314347", 1) });
  ctx.addShape(slide, { left: x, top: y, width: w, height: 30, fill: "#2D3D42" });
  ctx.addShape(slide, { left: x + 18, top: y + 11, width: 8, height: 8, fill: "#E88370" });
  ctx.addShape(slide, { left: x + 34, top: y + 11, width: 8, height: 8, fill: "#DAB85E" });
  ctx.addShape(slide, { left: x + 50, top: y + 11, width: 8, height: 8, fill: "#7EBB8D" });
  let top = y + 52;
  for (const cmd of commands || []) {
    ctx.addText(slide, {
      text: cmd,
      left: x + 28,
      top,
      width: w - 56,
      height: 28,
      fontSize: 18,
      color: "#F7F3EA",
      typeface: ctx.fonts.mono,
    });
    top += 43;
  }
}

function addNotes(slide, ctx, notes, x = 812, y = 278, w = 378) {
  let top = y;
  for (const note of notes || []) {
    ctx.addShape(slide, { left: x, top: top + 5, width: 8, height: 8, fill: C.sage });
    ctx.addText(slide, {
      text: note,
      left: x + 22,
      top: top - 4,
      width: w - 22,
      height: 54,
      fontSize: 17,
      color: C.ink,
      insets: { left: 0, right: 0, top: 0, bottom: 0 },
    });
    top += 82;
  }
}

function cover(slide, ctx, item) {
  ctx.addShape(slide, { left: 0, top: 0, width: ctx.W, height: ctx.H, fill: "#162225" });
  ctx.addShape(slide, { left: 0, top: 0, width: 20, height: ctx.H, fill: C.sage });
  ctx.addShape(slide, { left: 760, top: 98, width: 370, height: 390, fill: "#213238", line: ctx.line("#526A69", 1) });
  ctx.addText(slide, { text: "新手安装指南", left: 74, top: 70, width: 170, height: 24, fontSize: 14, bold: true, color: "#93D5B8" });
  ctx.addText(slide, { text: item.title, left: 74, top: 122, width: 650, height: 130, fontSize: 45, bold: true, color: "#FBF7ED", typeface: ctx.fonts.title });
  ctx.addText(slide, { text: item.subtitle, left: 78, top: 304, width: 600, height: 78, fontSize: 22, color: "#DCE5DD" });
  ctx.addText(slide, { text: "完成标志", left: 816, top: 156, width: 110, height: 24, fontSize: 16, bold: true, color: "#9ED8BE" });
  ctx.addText(slide, { text: "OK", left: 816, top: 212, width: 260, height: 96, fontSize: 84, bold: true, color: "#FFFFFF", align: "center" });
  ctx.addText(slide, { text: item.note, left: 822, top: 342, width: 250, height: 58, fontSize: 18, color: "#DCE5DD", align: "center" });
  ctx.addText(slide, { text: "适用于 Windows 终端环境", left: 78, top: 636, width: 260, height: 20, fontSize: 12, color: "#B9C7BE" });
}

function overview(slide, ctx, item) {
  addTitle(slide, ctx, item);
  addCaution(slide, ctx, item);
  const colors = [C.sage, C.blue, C.gold, C.coral];
  let x = 68;
  for (let i = 0; i < item.steps.length; i += 1) {
    const [name, detail] = item.steps[i];
    ctx.addShape(slide, { left: x, top: 304, width: 238, height: 166, fill: C.panel, line: ctx.line(C.line, 1) });
    ctx.addShape(slide, { left: x, top: 304, width: 238, height: 8, fill: colors[i] });
    ctx.addText(slide, { text: `0${i + 1}`, left: x + 22, top: 330, width: 50, height: 34, fontSize: 23, bold: true, color: colors[i] });
    ctx.addText(slide, { text: name, left: x + 22, top: 372, width: 190, height: 30, fontSize: 22, bold: true, color: C.ink });
    ctx.addText(slide, { text: detail, left: x + 22, top: 420, width: 188, height: 36, fontSize: 15, color: C.muted });
    if (i < item.steps.length - 1) {
      ctx.addShape(slide, { left: x + 258, top: 382, width: 32, height: 1, fill: C.line });
      ctx.addText(slide, { text: ">", left: x + 266, top: 362, width: 20, height: 32, fontSize: 24, color: C.line });
    }
    x += 292;
  }
}

function terminalSlide(slide, ctx, item) {
  addTitle(slide, ctx, item);
  addCaution(slide, ctx, item);
  ctx.addShape(slide, { left: 64, top: 270, width: 320, height: 188, fill: C.blueSoft, line: ctx.line("#BCD0E4", 1) });
  ctx.addText(slide, { text: "cmd", left: 96, top: 310, width: 90, height: 30, fontSize: 26, bold: true, color: C.blue });
  ctx.addText(slide, { text: "claude", left: 96, top: 372, width: 200, height: 32, fontSize: 24, color: C.ink, typeface: ctx.fonts.mono });
  ctx.addShape(slide, { left: 440, top: 270, width: 320, height: 188, fill: C.sageSoft, line: ctx.line("#B9D7CB", 1) });
  ctx.addText(slide, { text: "PowerShell", left: 472, top: 310, width: 180, height: 30, fontSize: 26, bold: true, color: C.sage });
  ctx.addText(slide, { text: "claude.cmd", left: 472, top: 372, width: 220, height: 32, fontSize: 24, color: C.ink, typeface: ctx.fonts.mono });
  addNotes(slide, ctx, item.notes);
}

function standard(slide, ctx, item) {
  addTitle(slide, ctx, item);
  addCaution(slide, ctx, item);
  addCommandBlock(slide, ctx, item.commands);
  addNotes(slide, ctx, item.notes);
  addFooter(slide, ctx, item);
}

function tableSlide(slide, ctx, item) {
  addTitle(slide, ctx, item);
  addCaution(slide, ctx, item);
  const x = 64;
  const y = 268;
  const widths = [270, 334, 430];
  const rowH = 58;
  for (let r = 0; r < item.rows.length; r += 1) {
    let left = x;
    for (let c = 0; c < item.rows[r].length; c += 1) {
      const head = r === 0;
      ctx.addShape(slide, {
        left,
        top: y + r * rowH,
        width: widths[c],
        height: rowH,
        fill: head ? C.dark : r % 2 ? "#FFFFFF" : "#FBF8F0",
        line: ctx.line(C.line, 1),
      });
      ctx.addText(slide, {
        text: item.rows[r][c],
        left: left + 16,
        top: y + r * rowH + 13,
        width: widths[c] - 32,
        height: 32,
        fontSize: head ? 16 : 14,
        bold: head,
        color: head ? "#FFFFFF" : C.ink,
      });
      left += widths[c];
    }
  }
}

async function build() {
  await fs.mkdir(outputDir, { recursive: true });
  await fs.mkdir(previewDir, { recursive: true });
  await ensureArtifactToolWorkspace(workspace);
  const artifact = await importArtifactTool(workspace);
  const { Presentation, PresentationFile } = artifact;
  const presentation = Presentation.create({ slideSize: { width: 1280, height: 720 } });

  for (let i = 0; i < deck.length; i += 1) {
    const slide = presentation.slides.add();
    const ctx = createSlideContext(artifact, {
      slideSize: { width: 1280, height: 720 },
      slideNumber: i + 1,
      outputDir,
      workspaceDir: workspace,
      assetDir: path.join(workspace, "assets"),
      titleFont: "Microsoft YaHei UI",
      bodyFont: "Microsoft YaHei UI",
      monoFont: "Consolas",
    });
    const item = deck[i];
    if (item.kind === "cover") {
      cover(slide, ctx, item);
    } else {
      addBg(slide, ctx, i, item.phase);
      if (item.kind === "overview") overview(slide, ctx, item);
      else if (item.kind === "terminal") terminalSlide(slide, ctx, item);
      else if (item.kind === "table") tableSlide(slide, ctx, item);
      else standard(slide, ctx, item);
    }
  }

  for (let i = 0; i < presentation.slides.count; i += 1) {
    const slide = presentation.slides.getItem(i);
    const preview = await presentation.export({ slide, format: "png", scale: 1 });
    await saveBlobToFile(preview, path.join(previewDir, `slide-${String(i + 1).padStart(2, "0")}.png`));
  }

  const pptx = await PresentationFile.exportPptx(presentation);
  await pptx.save(finalPptx);
  const stat = await fs.stat(finalPptx);
  console.log(JSON.stringify({ finalPptx, slideCount: presentation.slides.count, bytes: stat.size }, null, 2));
}

build().catch((error) => {
  console.error(error.stack || error.message || String(error));
  process.exit(1);
});
