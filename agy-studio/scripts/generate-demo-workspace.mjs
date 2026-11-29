#!/usr/bin/env node
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawn } from 'node:child_process';
import { applyAiSpreadsheetEdits } from '../server/office-xlsx.mjs';
import { applyAiDocxEdits } from '../server/office-docx.mjs';
import { applyAiPptxEdits } from '../server/office-pptx.mjs';
import { resolveFfmpegBinaries } from '../server/media-tools.mjs';
import { writeFileAtomic } from '../server/live-hub.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const STUDIO_ROOT = path.resolve(__dirname, '..');
const DEFAULT_DEMO_DIR = path.resolve(STUDIO_ROOT, '..', 'demo-workspace');

function runCmd(cmd, args) {
  return new Promise((resolve, reject) => {
    const p = spawn(cmd, args, { windowsHide: true, stdio: ['ignore', 'pipe', 'pipe'] });
    let err = '';
    p.stderr.on('data', (d) => { err += d.toString('utf8'); });
    p.on('error', reject);
    p.on('close', (code) => (code === 0 ? resolve() : reject(new Error(`${cmd} exited ${code}: ${err.slice(-500)}`))));
  });
}

export async function generateDemoWorkspace(targetDir = DEFAULT_DEMO_DIR) {
  const outDir = path.resolve(targetDir);
  await fsp.mkdir(outDir, { recursive: true });
  await fsp.mkdir(path.join(outDir, 'assets'), { recursive: true });

  // Generate a crisp PNG diagram in assets/ to verify relative Markdown image rendering (<base> /markpilot/img/...)
  const { ffmpeg } = resolveFfmpegBinaries();
  const sampleBannerPng = path.join(outDir, 'assets', 'phase-portrait.png');
  await runCmd(ffmpeg, [
    '-y',
    '-f', 'lavfi',
    '-i', 'color=c=0x0f172a:s=720x220:d=1,drawgrid=w=45:h=45:t=1:c=0x1e293b',
    '-frames:v', '1',
    sampleBannerPng,
  ]);

  // 1. Rich Markdown + LaTeX + Table Math + Relative Image + Mermaid
  const mdContent = `# 随机最优控制与连续时间 HJB 方程推导笔记

> **MarkPilot Studio 验收导览**：
> 1. **点击公式符号跳源码**：点击下方渲染公式中的 $\\nabla_x V$、$\\Sigma\\Sigma^\\top$ 或下标 $t$，光标精准定位到对应 LaTeX 源码位置；
> 2. **表格单元格独立公式投影**：点击下方算子对照表中的任意公式单元格单独编辑；
> 3. **选中浮条协同**：用鼠标选中任意段落或公式，点击浮出的 **「＋ 引用」** 或 **「修改此处」** 与右侧反重力 AI 实时共编；
> 4. **透明底 / 主题 / PDF**：点击顶栏「✨ 透明底」透出反重力宿主背景，或在工具岛导出印刷级 A4 PDF。

---

## 1. 状态空间动态系统与代价泛函

考虑带布朗运动扰动的非线性受控随机微分方程（Itô SDE）：

$$
\\mathrm{d}X_t = f(t, X_t, u_t)\\,\\mathrm{d}t + \\Sigma(t, X_t, u_t)\\,\\mathrm{d}W_t, \\qquad X_{t_0} = x_0 \\in \\mathbb{R}^n \\tag{1}
$$

定义有限时域期望累积代价泛函 $J(t, x; u)$ 与最优值函数 $V(t, x)$：

$$
\\begin{aligned}
J(t, x; u) &= \\mathbb{E}_{t,x}\\left[ \\Phi(X_T) + \\int_t^T \\mathcal{L}(s, X_s, u_s)\\,\\mathrm{d}s \\right], \\\\
V(t, x) &= \\inf_{u \\in \\mathcal{U}[t,T]} J(t, x; u).
\\end{aligned} \\tag{2}
$$

![相平面网格示意](assets/phase-portrait.png)

---

## 2. Hamilton–Jacobi–Bellman (HJB) 偏微分方程

由动态规划原理与二阶 Itô 引理展开，值函数 $V \\in C^{1,2}([0,T]\\times\\mathbb{R}^n)$ 满足非线性抛物型偏微分方程：

$$
\\begin{aligned}
-\\frac{\\partial V}{\\partial t}(t,x) &= \\inf_{u \\in U} \\left\\{ \\mathcal{L}(t,x,u) + \\langle \\nabla_x V(t,x), f(t,x,u) \\rangle + \\frac{1}{2}\\operatorname{Tr}\\!\\left( \\Sigma(t,x,u)\\Sigma(t,x,u)^\\top \\nabla_x^2 V(t,x) \\right) \\right\\}, \\\\
V(T, x) &= \\Phi(x), \\qquad \\forall x \\in \\mathbb{R}^n.
\\end{aligned} \\tag{3}
$$

当系统退化为线性二次型调节器（Stochastic LQR，$f = Ax + Bu$，$\\mathcal{L} = x^\\top Q x + u^\\top R u$）时，设 $V(t,x) = x^\\top P_t x + c_t$，则反馈律与矩阵 Riccati 微分方程具有闭式结构：

$$
u_t^* = -R^{-1} B^\\top P_t X_t, \\qquad
-\\dot{P}_t = Q + A^\\top P_t + P_t A - P_t B R^{-1} B^\\top P_t \\tag{4}
$$

其中正定对称增益矩阵块可写为：

$$
\\mathcal{M}(P_t) = \\begin{pmatrix}
Q + A^\\top P_t + P_t A & P_t B \\\\
B^\\top P_t & R
\\end{pmatrix} \\succ 0
$$

---

## 3. 核心算子与边界条件速查表（支持单元格内独立改公式）

| 算子模块 | 数学表达式 | 物理/控制含义 | 正则性要求 |
| :--- | :--- | :--- | :--- |
| 漂移对流项 | $\\langle \\nabla_x V, f(t,x,u) \\rangle$ | 确定性轨线方向导数 | $f \\in \\operatorname{Lip}(x)$ |
| Itô 二阶扩散项 | $\\frac{1}{2}\\operatorname{Tr}(\\Sigma\\Sigma^\\top \\nabla_x^2 V)$ | 随机波动率引起的曲率修正 | $\\Sigma\\Sigma^\\top \\succeq \\lambda I$ |
| 哈密顿量极小化 | $H^*(t,x,p,M) = \\inf_{u\\in U} H(t,x,u,p,M)$ | 逐点最优控制闭环映射 | $R \\succ 0$ 强凸 |
| 终端横截条件 | $V(T,x) = \\frac{1}{2} x^\\top Q_f x$ | 终端状态惩罚锚点 | $Q_f \\succeq 0$ |

---

## 4. 人机协同求解与仿真架构图（离线 Mermaid）

\`\`\`mermaid
flowchart LR
    SDE["随机受控系统 SDE\n dX = f dt + Σ dW"] --> HJB["HJB 偏微分方程\n -∂t V = inf H(x, ∇V, ∇²V)"]
    HJB --> Riccati["Riccati 矩阵求解器\n P(t) 反向积分"]
    Riccati --> Policy["最优反馈控制律\n u*(t) = -R⁻¹BᵀP(t)X(t)"]
    Policy --> Backtest["蒙特卡洛闭环轨迹回测\n 02-quant-backtest.py"]
\`\`\`

---

## 5. 数值离散参考代码片段

\`\`\`python
import numpy as np

def riccati_euler_step(P: np.ndarray, A: np.ndarray, B: np.ndarray, Q: np.ndarray, R_inv: np.ndarray, dt: float) -> np.ndarray:
    """Backward Euler step for continuous-time Riccati ODE."""
    dP = -(Q + A.T @ P + P @ A - P @ B @ R_inv @ B.T @ P)
    return P - dP * dt
\`\`\`
`;
  await writeFileAtomic(path.join(outDir, '01-stochastic-control-notes.md'), Buffer.from(mdContent, 'utf8'));

  // 2. Python Quantitative Backtest Script
  const pyContent = `#!/usr/bin/env python3
"""
02-quant-backtest.py — Stochastic LQR Optimal Execution & Portfolio Backtest
Select any function in MarkPilot Studio to test 「＋ 引用」 or 「修改此处」 + side-by-side Diff!
"""
from dataclasses import dataclass
import math
from typing import List, Tuple


@dataclass
class BacktestConfig:
    horizon_days: int = 60
    dt: float = 1.0 / 252.0
    risk_aversion: float = 1.85
    volatility: float = 0.24
    mean_reversion: float = 4.2
    transaction_cost_bps: float = 6.5


def simulate_ornstein_uhlenbeck_alpha(cfg: BacktestConfig, seed: int = 42) -> List[Tuple[int, float, float, float]]:
    """Deterministic LCG pseudo-normal trajectory for zero-dependency reproducibility."""
    state = seed & 0xFFFFFFFF
    def rand_u() -> float:
        nonlocal state
        state = (1664525 * state + 1013904223) & 0xFFFFFFFF
        return (state + 0.5) / 4294967296.0

    def rand_n() -> float:
        u1, u2 = max(1e-9, rand_u()), rand_u()
        return math.sqrt(-2.0 * math.log(u1)) * math.cos(2.0 * math.pi * u2)

    signal = 0.0
    position = 0.0
    equity = 100_000.0
    records: List[Tuple[int, float, float, float]] = []

    for step in range(1, cfg.horizon_days + 1):
        shock = rand_n() * cfg.volatility * math.sqrt(cfg.dt)
        signal += -cfg.mean_reversion * signal * cfg.dt + shock
        target_pos = signal / max(0.1, cfg.risk_aversion * (cfg.volatility ** 2))
        turnover = abs(target_pos - position)
        cost = turnover * (cfg.transaction_cost_bps * 1e-4) * equity
        pnl = position * shock * equity - cost
        equity += pnl
        position = target_pos
        records.append((step, round(signal, 4), round(position, 4), round(equity, 2)))

    return records


def summarize_performance(records: List[Tuple[int, float, float, float]]) -> dict:
    equities = [r[3] for r in records]
    rets = [(equities[i] - equities[i - 1]) / equities[i - 1] for i in range(1, len(equities))]
    mean_ret = sum(rets) / max(1, len(rets))
    var_ret = sum((x - mean_ret) ** 2 for x in rets) / max(1, len(rets) - 1)
    sharpe = (mean_ret / math.sqrt(var_ret)) * math.sqrt(252.0) if var_ret > 0 else 0.0
    return {
        "final_equity": equities[-1] if equities else 100_000.0,
        "total_return_pct": round(((equities[-1] / 100_000.0) - 1.0) * 100, 2) if equities else 0.0,
        "annualized_sharpe": round(sharpe, 3),
    }


if __name__ == "__main__":
    cfg = BacktestConfig()
    traj = simulate_ornstein_uhlenbeck_alpha(cfg)
    print("Performance Summary:", summarize_performance(traj))
`;
  await writeFileAtomic(path.join(outDir, '02-quant-backtest.py'), Buffer.from(pyContent, 'utf8'));

  // 3. Multi-sheet Excel Financial Model (.xlsx)
  const xlsxPath = path.join(outDir, '03-financial-model.xlsx');
  if (fs.existsSync(xlsxPath)) await fsp.unlink(xlsxPath);
  await applyAiSpreadsheetEdits({
    filePath: xlsxPath,
    createIfMissing: true,
    sheetName: 'RevenueModel',
    addSheets: ['RevenueModel', 'CostAssumptions'],
    merges: ['A1:G1'],
    columnWidths: { A: 24, B: 14, C: 14, D: 14, E: 14, F: 16, G: 16 },
    cells: [
      {
        sheet: 'RevenueModel',
        address: 'A1',
        value: 'MarkPilot Studio 2027 经营预测与财务模型 (单位: $K)',
        style: { bold: true, fontSize: 13, color: '#F8FAFC', fill: '#0F172A', align: 'center', valign: 'middle' },
      },
    ],
    table: {
      sheet: 'RevenueModel',
      startCell: 'A2',
      headers: ['业务线 / 指标', 'Q1', 'Q2', 'Q3', 'Q4', '全年合计 (SUM)', '季度均值 (AVG)'],
      rows: [
        ['Enterprise SaaS 订阅', 420, 495, 580, 690, '=SUM(B3:E3)', '=AVERAGE(B3:E3)'],
        ['AI Co-Editing 算力包', 180, 245, 340, 465, '=SUM(B4:E4)', '=AVERAGE(B4:E4)'],
        ['私有化部署与服务', 110, 130, 155, 210, '=SUM(B5:E5)', '=AVERAGE(B5:E5)'],
        ['营业总收入 (Total Rev)', '=SUM(B3:B5)', '=SUM(C3:C5)', '=SUM(D3:D5)', '=SUM(E3:E5)', '=SUM(F3:F5)', '=AVERAGE(B6:E6)'],
        ['云推理与研发成本', 260, 295, 340, 390, '=SUM(B7:E7)', '=AVERAGE(B7:E7)'],
        ['经营毛利 (Gross Profit)', '=B6-B7', '=C6-C7', '=D6-D7', '=E6-E7', '=F6-F7', '=AVERAGE(B8:E8)'],
      ],
    },
  });
  await applyAiSpreadsheetEdits({
    filePath: xlsxPath,
    sheetName: 'CostAssumptions',
    columnWidths: { A: 26, B: 16, C: 28 },
    table: {
      sheet: 'CostAssumptions',
      startCell: 'A1',
      headers: ['关键假设参数', '设定值', '说明备注'],
      rows: [
        ['单席位 ARPU ($/月)', 29, '标准专业版订阅均价'],
        ['AI Token 毛利率', 0.74, '混合缓存命中后目标毛利'],
        ['净收入留存率 (NDR)', 1.28, '含团队扩席与算力增购'],
      ],
    },
    cells: [
      { sheet: 'RevenueModel', address: 'F6', style: { bold: true, fill: '#DBEAFE', numFmt: '$#,##0' } },
      { sheet: 'RevenueModel', address: 'F8', style: { bold: true, fill: '#DCFCE7', color: '#166534', numFmt: '$#,##0' } },
    ],
  });

  // 4. Styled Word Proposal (.docx) with Header, Footer, Headings 1-3 & Table
  const docxPath = path.join(outDir, '04-product-architecture.docx');
  if (fs.existsSync(docxPath)) await fsp.unlink(docxPath);
  await applyAiDocxEdits({
    filePath: docxPath,
    createIfMissing: true,
    headerText: 'MarkPilot Studio for Antigravity · 产品技术白皮书 v1.0',
    footerText: 'Confidential · Human + AI Collaborative Office Architecture',
    replaceAllBlocks: [
      { kind: 'paragraph', headingLevel: 1, text: 'MarkPilot Studio 全能人机协同工作台技术架构方案' },
      {
        kind: 'paragraph',
        text: '本文档用于验收内置 A4 分页 Word 工作台（@hufe921/canvas-editor）与 OpenXML 节点级无损回写引擎。在右侧栏直接编辑正文、插入表格或公式并保存后，页眉、页脚与页面排版参数均完整保留。',
      },
      { kind: 'paragraph', headingLevel: 2, text: '1. 核心设计原则与零侵入内核' },
      {
        kind: 'paragraph',
        text: '插件严格遵循上游 MarkPilot CM6 内核零字节修改准则（124 个核心文件通过 SHA-256 强校验），通过本地受控令牌服务与 MCP Apps 双入口桥接，实现人类编辑者与反重力 AI 模型的毫秒级状态同步。',
      },
      { kind: 'paragraph', headingLevel: 2, text: '2. 六大内置协同引擎能力矩阵' },
      {
        kind: 'table',
        rows: [
          ['工作台模块', '前端渲染核心', '后端保真引擎', '人机协同特性'],
          ['Markdown / 数学', '原装 MarkPilot CM6', 'LiveDocuments SQLite 房间', '点公式跳源码、表内公式、A4 PDF'],
          ['Excel 电子表格', 'Univer Sheets Core', 'ExcelJS 4.4 双向映射', '多表公式重算、选区引用、AI 写公式'],
          ['Word 分页文档', 'Canvas-Editor A4 画布', 'JSZip + OpenXML 节点替换', '保留页眉页脚与节属性、按段润色'],
          ['PPT 演示文稿', '矢量缩放对齐吸附画布', 'OpenXML 解析 + PptxGenJS', '8向手柄、旋转、双击改表、演讲备注'],
          ['流媒体工作台', 'HTTP 206 Pro Video', 'FFmpeg 截帧与区间切片', '逐帧步进、AB循环、截帧入MD、AI看片'],
        ],
      },
      { kind: 'paragraph', headingLevel: 3, text: '2.1 多轮人机修改台账与一键回退保障' },
      {
        kind: 'paragraph',
        text: '每一次 AI 工具写入均在 studio-ledger.sqlite 中保存前后完整字节快照与文本预览，用户可在顶栏「🕓 Diff 台账」抽屉随时核查双栏对比并一键回滚。',
      },
    ],
  });

  // 5. Visual 5-Slide PowerPoint Deck (.pptx) with Dark Cover, Architecture Shapes, Table & Speaker Notes
  const pptxPath = path.join(outDir, '05-launch-deck.pptx');
  if (fs.existsSync(pptxPath)) await fsp.unlink(pptxPath);
  await applyAiPptxEdits({
    filePath: pptxPath,
    createIfMissing: true,
    layout: '16:9',
    replaceAllSlides: [
      {
        template: 'cover',
        background: '#0F172A',
        title: 'MarkPilot Studio for Antigravity',
        subtitle: '超越 Typora 的 Markdown 公式专武 · 内置全功能 Office 三件套 · 流媒体多模态协同',
        notes: '开场介绍：欢迎体验反重力内置的 MarkPilot Studio 全能协同工作台。支持左侧缩略图切页、画布拖拽对齐、双击改字与全屏放映。',
      },
      {
        background: '#F8FAFC',
        notes: '第二页展示核心架构：左侧人类实时可视化编辑，右侧反重力 AI 模型结构化读写，底层共享 SQLite Diff 回滚台账。',
        elements: [
          {
            type: 'text',
            x: 56, y: 36, w: 848, h: 52,
            text: '一、 零侵入双通道人机同屏架构',
            style: { color: '#0F172A', fontSize: 30, bold: true, align: 'left' },
          },
          {
            type: 'shape', shapeType: 'roundRect',
            x: 60, y: 126, w: 260, h: 280,
            text: '👤 人类沉浸编辑端\n\n• MarkPilot 公式/Mermaid\n• Univer 电子表格\n• A4 Word / PPT 画布\n• HTTP 206 逐帧播放器',
            style: { fill: '#E0F2FE', stroke: '#0284C7', strokeWidth: 2, color: '#0C4A6E', fontSize: 17, bold: true, align: 'left', borderRadius: 14 },
          },
          {
            type: 'shape', shapeType: 'roundRect',
            x: 350, y: 126, w: 260, h: 280,
            text: '⚡ 实时协同守护层\n\n• 256-bit 令牌安全回环\n• LiveDocuments 协同房间\n• OpenXML 节点保真读写\n• 多轮 SQLite Diff 回退',
            style: { fill: '#EDE9FE', stroke: '#6366F1', strokeWidth: 2, color: '#312E81', fontSize: 17, bold: true, align: 'left', borderRadius: 14 },
          },
          {
            type: 'shape', shapeType: 'roundRect',
            x: 640, y: 126, w: 260, h: 280,
            text: '🤖 反重力 AI 智能体\n\n• 选中即聊 / 修改此处\n• 14 个专用结构化工具\n• 按格写公式 / 按页改PPT\n• FFmpeg 切片多模态看片',
            style: { fill: '#DCFCE7', stroke: '#10B981', strokeWidth: 2, color: '#064E3B', fontSize: 17, bold: true, align: 'left', borderRadius: 14 },
          },
          {
            type: 'text',
            x: 60, y: 440, w: 840, h: 48,
            text: '提示：单击上方任意圆角卡片可拖拽吸附对齐、8 向缩放或旋转；双击卡片可直接编辑文案。',
            style: { color: '#475569', fontSize: 15, align: 'center' },
          },
        ],
      },
      {
        background: '#FFFFFF',
        title: '二、 传统只读预览 vs MarkPilot Studio 实测对比',
        table: [
          ['体验维度', '原版侧边栏预览', '普通 HTML 转换插件', 'MarkPilot Studio'],
          ['Markdown 复杂公式', '仅静态浏览，不可改', '源码闪烁、无双向定位', '点符号跳源码 + 表内独立编辑'],
          ['Excel / Word / PPT', '需切出外部软件打开', '排版页眉公式全部丢失', '原生级画布 + OpenXML 保真往返'],
          ['大体积视频复盘', '无法边看边截帧记笔记', '整文件加载卡顿', 'HTTP 206 秒开 + 截帧入MD + AI看片'],
          ['AI 修改安全性', '改坏文件难以逐轮对比', '覆盖未保存人工草稿', '乐观锁协同 + 一键撤回任意轮修改'],
        ],
        notes: '第三页通过对比表格直观展示为什么要采用重型前端画布配合后端 OpenXML 保真回写。双击任意单元格可直接修改数据。',
      },
      {
        background: '#0F172A',
        elements: [
          {
            type: 'text',
            x: 60, y: 42, w: 840, h: 54,
            text: '三、 典型高频生产力工作流演练',
            style: { color: '#F8FAFC', fontSize: 30, bold: true, align: 'left' },
          },
          {
            type: 'shape', shapeType: 'roundRect',
            x: 60, y: 126, w: 405, h: 165,
            text: '📐 科研论文与公式推导\n选中复杂 HJB/PDE 方程 → 点「修改此处」→ 让 AI 校验推导并在下方补全离散化代码',
            style: { fill: '#1E293B', stroke: '#38BDF8', strokeWidth: 2, color: '#E2E8F0', fontSize: 17, align: 'left', borderRadius: 12 },
          },
          {
            type: 'shape', shapeType: 'roundRect',
            x: 495, y: 126, w: 405, h: 165,
            text: '📊 经营模型与智能报表\n框选 B3:E8 区域 → 点「AI 写公式」→ 自动生成跨表汇总、同比增速与条件配色',
            style: { fill: '#1E293B', stroke: '#34D399', strokeWidth: 2, color: '#E2E8F0', fontSize: 17, align: 'left', borderRadius: 12 },
          },
          {
            type: 'shape', shapeType: 'roundRect',
            x: 60, y: 318, w: 840, h: 150,
            text: '🎬 技术视频精读工作流\n打开教学/会议录像 → 设 [A, B] 循环区间 → 一键「📸 截帧入笔记」自动插图到 Markdown，或点「🤖 切片发给 AI 看片」让多模态模型逐帧总结！',
            style: { fill: '#1E293B', stroke: '#A78BFA', strokeWidth: 2, color: '#F8FAFC', fontSize: 17, align: 'left', borderRadius: 12 },
          },
        ],
        notes: '第四页介绍三大黄金使用场景：科研公式共编、财务表格自动化、视频学习笔记。',
      },
    ],
  });

  // 6. Demo MP4 Video (12s 1280x720 30fps H.264 + AAC) + Bilingual WebVTT Subtitles
  const mp4Path = path.join(outDir, '06-demo-clip.mp4');
  await runCmd(ffmpeg, [
    '-y',
    '-f', 'lavfi',
    '-i', 'testsrc2=size=1280x720:rate=30:duration=12',
    '-f', 'lavfi',
    '-i', 'sine=frequency=440:sample_rate=44100:duration=12',
    '-c:v', 'libx264',
    '-pix_fmt', 'yuv420p',
    '-preset', 'veryfast',
    '-crf', '24',
    '-c:a', 'aac',
    '-b:a', '128k',
    '-movflags', '+faststart',
    mp4Path,
  ]);

  const vttContent = `WEBVTT

00:00:00.000 --> 00:00:04.000
欢迎体验 MarkPilot Studio HTTP 206 流媒体工作台（支持 , / . 逐帧步进）

00:00:04.000 --> 00:00:08.000
按 [ 与 ] 键可设定 A-B 循环区间，点击顶栏「📸 截帧入笔记」直插 Markdown

00:00:08.000 --> 00:00:12.000
点击「🤖 切片发给 AI 看片」可调用 FFmpeg 截取片段交由反重力多模态模型分析
`;
  await writeFileAtomic(path.join(outDir, '06-demo-clip.vtt'), Buffer.from(vttContent, 'utf8'));

  const created = await fsp.readdir(outDir);
  console.log(`[demo] Generated ${created.length} entries in ${outDir}:`, created.join(', '));
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const customDir = process.argv[2] ? path.resolve(process.argv[2]) : DEFAULT_DEMO_DIR;
  generateDemoWorkspace(customDir).catch((err) => {
    console.error('[demo] FAILED:', err);
    process.exit(1);
  });
}

