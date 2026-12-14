const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
  LevelFormat, PageBreak, VerticalAlign
} = require('docx');
const fs = require('fs');

const BORDER = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const BORDERS = { top: BORDER, bottom: BORDER, left: BORDER, right: BORDER };
const NO_BORDER = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const NO_BORDERS = { top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER };

const ACCENT = "4A3DB7";   // purple
const TEAL   = "0F6E56";
const CORAL  = "993C1D";
const AMBER  = "854F0B";
const GRAY   = "5F5E5A";
const LIGHT_BG = "F4F3FE"; // very light purple
const TEAL_BG  = "E1F5EE";
const CORAL_BG = "FAECE7";
const AMBER_BG = "FAEEDA";
const CODE_BG  = "F5F5F5";

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 120 },
    children: [new TextRun({ text, bold: true, size: 36, color: "1A1A2E", font: "Arial" })]
  });
}

function h2(text, color = ACCENT) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 280, after: 80 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color, space: 4 } },
    children: [new TextRun({ text, bold: true, size: 28, color, font: "Arial" })]
  });
}

function h3(text, color = "222222") {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 200, after: 60 },
    children: [new TextRun({ text, bold: true, size: 24, color, font: "Arial" })]
  });
}

function body(text, opts = {}) {
  return new Paragraph({
    spacing: { before: 60, after: 80 },
    children: [new TextRun({ text, size: 22, font: "Arial", ...opts })]
  });
}

function bodyRuns(runs) {
  return new Paragraph({
    spacing: { before: 60, after: 80 },
    children: runs
  });
}

function run(text, opts = {}) {
  return new TextRun({ text, size: 22, font: "Arial", ...opts });
}

function mono(text) {
  return new TextRun({ text, size: 20, font: "Courier New", color: "993C1D" });
}

function bullet(text, opts = {}) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, size: 22, font: "Arial", ...opts })]
  });
}

function bulletRuns(runs) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { before: 40, after: 40 },
    children: runs
  });
}

function numbered(text) {
  return new Paragraph({
    numbering: { reference: "numbers", level: 0 },
    spacing: { before: 40, after: 40 },
    children: [new TextRun({ text, size: 22, font: "Arial" })]
  });
}

function spacer(size = 160) {
  return new Paragraph({ spacing: { before: size, after: 0 }, children: [new TextRun("")] });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

function codeBlock(lines) {
  const cellChildren = lines.map(line =>
    new Paragraph({
      spacing: { before: 20, after: 20 },
      children: [new TextRun({ text: line, font: "Courier New", size: 18, color: "222222" })]
    })
  );
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            borders: { top: { style: BorderStyle.SINGLE, size: 2, color: "CCCCCC" }, bottom: { style: BorderStyle.SINGLE, size: 2, color: "CCCCCC" }, left: { style: BorderStyle.SINGLE, size: 6, color: ACCENT }, right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" } },
            shading: { fill: CODE_BG, type: ShadingType.CLEAR },
            margins: { top: 120, bottom: 120, left: 160, right: 160 },
            children: cellChildren
          })
        ]
      })
    ]
  });
}

function twoColRow(left, right, leftBg = "FFFFFF", rightBg = "FFFFFF", leftColor = "222222", rightColor = "444444") {
  return new TableRow({
    children: [
      new TableCell({
        borders: BORDERS,
        width: { size: 4320, type: WidthType.DXA },
        shading: { fill: leftBg, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({ text: left, size: 20, font: "Arial", bold: true, color: leftColor })] })]
      }),
      new TableCell({
        borders: BORDERS,
        width: { size: 5040, type: WidthType.DXA },
        shading: { fill: rightBg, type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({ children: [new TextRun({ text: right, size: 20, font: "Arial", color: rightColor })] })]
      })
    ]
  });
}

function threeColRow(a, b, c, header = false) {
  const bg = header ? LIGHT_BG : "FFFFFF";
  const bold = header;
  const color = header ? ACCENT : "333333";
  const make = (text, w) => new TableCell({
    borders: BORDERS,
    width: { size: w, type: WidthType.DXA },
    shading: { fill: bg, type: ShadingType.CLEAR },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    children: [new Paragraph({ children: [new TextRun({ text, size: 19, font: "Arial", bold, color })] })]
  });
  return new TableRow({ children: [make(a, 2800), make(b, 3280), make(c, 3280)] });
}

function labelValueTable(rows) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [4320, 5040],
    rows: rows.map(([l, r, lbg, rbg, lc, rc]) => twoColRow(l, r, lbg || "FFFFFF", rbg || "FFFFFF", lc || "222222", rc || "444444"))
  });
}

function fileCard(filename, description, color, bg) {
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            borders: { top: { style: BorderStyle.SINGLE, size: 2, color }, bottom: { style: BorderStyle.SINGLE, size: 2, color }, left: { style: BorderStyle.SINGLE, size: 8, color }, right: { style: BorderStyle.SINGLE, size: 2, color } },
            shading: { fill: bg, type: ShadingType.CLEAR },
            margins: { top: 100, bottom: 100, left: 160, right: 160 },
            children: [
              new Paragraph({ spacing: { before: 0, after: 40 }, children: [new TextRun({ text: filename, font: "Courier New", size: 22, bold: true, color })] }),
              new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: description, font: "Arial", size: 19, color: "555555" })] })
            ]
          })
        ]
      })
    ]
  });
}

// ─────────────────────────────────────────────
// DOCUMENT
// ─────────────────────────────────────────────

const doc = new Document({
  numbering: {
    config: [
      { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "numbers", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "sub-bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u25E6", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1080, hanging: 360 } } } }] },
    ]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 36, bold: true, font: "Arial", color: "1A1A2E" }, paragraph: { spacing: { before: 360, after: 120 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 28, bold: true, font: "Arial", color: ACCENT }, paragraph: { spacing: { before: 280, after: 80 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true, run: { size: 24, bold: true, font: "Arial", color: "222222" }, paragraph: { spacing: { before: 200, after: 60 }, outlineLevel: 2 } },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    children: [

      // ══════════════════════════════════════════
      // COVER
      // ══════════════════════════════════════════
      spacer(480),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 80 },
        children: [new TextRun({ text: "Reward Shaping for Stability", font: "Arial", size: 52, bold: true, color: "1A1A2E" })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 60 },
        children: [new TextRun({ text: "in Nonlinear Dynamical Systems", font: "Arial", size: 52, bold: true, color: "1A1A2E" })]
      }),
      spacer(40),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 40 },
        children: [new TextRun({ text: "Complete Build Document & Antigravity Prompt", font: "Arial", size: 26, color: ACCENT, italics: true })]
      }),
      spacer(20),
      new Table({
        width: { size: 5400, type: WidthType.DXA },
        columnWidths: [5400],
        rows: [new TableRow({ children: [new TableCell({
          borders: NO_BORDERS,
          shading: { fill: LIGHT_BG, type: ShadingType.CLEAR },
          margins: { top: 160, bottom: 160, left: 240, right: 240 },
          width: { size: 5400, type: WidthType.DXA },
          children: [
            new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Kaivalya Singh", font: "Arial", size: 24, bold: true, color: ACCENT })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Evergreen Valley High School  |  San Jose, CA", font: "Arial", size: 20, color: GRAY })] }),
            new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "singh.kaivalya@gmail.com", font: "Arial", size: 20, color: TEAL })] }),
          ]
        })]})],
      }),
      spacer(40),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Research Paper Codebase  |  v1.0  |  2025", font: "Arial", size: 18, color: GRAY })]
      }),

      pageBreak(),

      // ══════════════════════════════════════════
      // SECTION 0: ANTIGRAVITY PROMPT
      // ══════════════════════════════════════════
      h1("Section 0: Antigravity Build Prompt"),
      body("Copy and paste the following prompt verbatim into Antigravity (or any agentic coding assistant). It contains all context, file structure, and implementation requirements needed to build the full codebase in one run."),
      spacer(80),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [9360],
        rows: [new TableRow({ children: [new TableCell({
          borders: { top: { style: BorderStyle.SINGLE, size: 6, color: ACCENT }, bottom: { style: BorderStyle.SINGLE, size: 6, color: ACCENT }, left: { style: BorderStyle.SINGLE, size: 6, color: ACCENT }, right: { style: BorderStyle.SINGLE, size: 6, color: ACCENT } },
          shading: { fill: "FAFAF8", type: ShadingType.CLEAR },
          margins: { top: 200, bottom: 200, left: 240, right: 240 },
          width: { size: 9360, type: WidthType.DXA },
          children: [
            new Paragraph({ spacing: { before: 0, after: 80 }, children: [new TextRun({ text: "ANTIGRAVITY PROMPT — PASTE THIS VERBATIM", font: "Arial", size: 22, bold: true, color: ACCENT })] }),
            new Paragraph({ spacing: { before: 0, after: 120 }, children: [new TextRun({ text: "(everything below this line, up to END OF PROMPT)", font: "Arial", size: 18, color: GRAY, italics: true })] }),

            new Paragraph({ spacing: { before: 60, after: 60 }, children: [new TextRun({ text: "Build a complete Python research codebase for a machine learning paper titled \"Reward Shaping for Stability in Nonlinear Dynamical Systems\". The project compares four reward formulations for training RL agents to stabilise a triple inverted pendulum, and correlates reward structure with Lyapunov stability theory. Below is the exact file structure, the logic each file must implement, and all hyperparameters. Do not skip any file. Use Python 3.10+, PyTorch, and Gymnasium.", font: "Arial", size: 21 })] }),

            spacer(40),
            new Paragraph({ spacing: { before: 0, after: 40 }, children: [new TextRun({ text: "PROJECT STRUCTURE", font: "Arial", size: 21, bold: true, color: ACCENT })] }),
            new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: "reward_shaping_paper/", font: "Courier New", size: 19, color: "333333" })] }),
            ...[
              "  envs/__init__.py",
              "  envs/pendulum_env.py",
              "  envs/wrappers.py",
              "  rewards/__init__.py",
              "  rewards/base.py",
              "  rewards/distance.py",
              "  rewards/energy.py",
              "  rewards/sparse.py",
              "  rewards/shaped_sparse.py",
              "  agent/__init__.py",
              "  agent/ppo.py",
              "  agent/networks.py",
              "  agent/buffer.py",
              "  metrics/__init__.py",
              "  metrics/stability.py",
              "  metrics/lyapunov.py",
              "  metrics/logger.py",
              "  configs/experiment.yaml",
              "  train.py",
              "  run_all_experiments.py",
              "  analyze.py",
              "  requirements.txt",
            ].map(l => new Paragraph({ spacing: { before: 0, after: 0 }, children: [new TextRun({ text: l, font: "Courier New", size: 18, color: "444444" })] })),

            spacer(40),
            new Paragraph({ spacing: { before: 0, after: 40 }, children: [new TextRun({ text: "FILE-BY-FILE SPECIFICATIONS", font: "Arial", size: 21, bold: true, color: ACCENT })] }),

            // env
            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "envs/pendulum_env.py", font: "Courier New", size: 20, bold: true, color: TEAL })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Implement TripleInvertedPendulumEnv(gym.Env). State vector: [theta1, theta2, theta3, theta1_dot, theta2_dot, theta3_dot] (6 floats). Action space: Box(-2, 2, shape=(1,)) for torque at base joint. Dynamics: use Euler integration at dt=0.02s with the standard chain pendulum equations of motion (massless links, point masses m=1kg, link length L=0.5m, gravity g=9.81). reset() initialises all angles to uniform(-0.05, 0.05) rad and velocities to zero. step(action) advances physics, calls self.reward_fn.compute(state, action, next_state) to get reward, returns (obs, reward, terminated, truncated, info). terminated=True if any |theta_i| > pi/2. Max episode length: 1000 steps. reward_fn is injected at construction time: __init__(self, reward_fn). Include a render() stub that returns None.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "envs/wrappers.py", font: "Courier New", size: 20, bold: true, color: TEAL })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "PerturbationWrapper(gym.Wrapper): at a random step between 200 and 400, adds a random impulse uniform(-1.5, 1.5) to theta1_dot and theta3_dot of the state. Records the perturbation timestep in info['perturb_step']. EpisodeLogger(gym.Wrapper): logs each episode's total reward, length, and full state trajectory to self.episode_log list. Provides get_episodes() -> list of dicts.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "rewards/base.py", font: "Courier New", size: 20, bold: true, color: TEAL })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Abstract base class RewardFn with abstract method compute(state: np.ndarray, action: np.ndarray, next_state: np.ndarray) -> float. Also include a name property (str) and a description property (str).", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "rewards/distance.py", font: "Courier New", size: 20, bold: true, color: TEAL })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "DistanceReward(RewardFn): r = -sum(theta_i^2 for i in 0..2). name='distance', description='Dense negative squared angle sum'.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "rewards/energy.py", font: "Courier New", size: 20, bold: true, color: TEAL })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "EnergyReward(RewardFn): Lyapunov-aligned. Compute KE = 0.5 * sum(m * L^2 * theta_dot_i^2). Compute PE = sum(m * g * L * (1 - cos(theta_i))). r = -(KE + PE). Use m=1.0, L=0.5, g=9.81. name='energy', description='Lyapunov-aligned total mechanical energy'.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "rewards/sparse.py", font: "Courier New", size: 20, bold: true, color: TEAL })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "SparseReward(RewardFn): r = 1.0 if all |theta_i| < 0.087 rad (5 degrees), else 0.0. name='sparse', description='Binary: +1 within 5 degrees, else 0'.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "rewards/shaped_sparse.py", font: "Courier New", size: 20, bold: true, color: TEAL })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "ShapedSparseReward(RewardFn): curriculum reward. Accepts current_step (int) and total_steps (int). alpha = min(1.0, current_step / (0.5 * total_steps)). r = alpha * sparse_component + (1 - alpha) * energy_component. Internally instantiates EnergyReward and SparseReward and delegates. current_step must be updated by caller via reward_fn.update_step(step). name='shaped_sparse', description='Curriculum: energy-dense to sparse annealing'.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "agent/networks.py", font: "Courier New", size: 20, bold: true, color: CORAL })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "ActorCriticNet(nn.Module): shared trunk of two Linear(64) layers with Tanh activation. Policy head: Linear(64, action_dim) outputting mean, plus log_std as a learnable nn.Parameter initialised to -0.5. Value head: Linear(64, 1). forward(x) returns (action_mean, log_std, value). All inputs and outputs are torch Tensors.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "agent/buffer.py", font: "Courier New", size: 20, bold: true, color: CORAL })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "RolloutBuffer: stores obs, actions, rewards, log_probs, values, dones for T steps. compute_advantages(gamma=0.99, lam=0.95) computes GAE advantages and returns. get_batches(batch_size) yields shuffled mini-batches as dicts of tensors.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "agent/ppo.py", font: "Courier New", size: 20, bold: true, color: CORAL })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "PPOAgent: wraps ActorCriticNet with Adam optimiser (lr=3e-4). collect_rollout(env, n_steps=2048) fills RolloutBuffer. update(buffer, epochs=10, batch_size=64, clip_eps=0.2, vf_coef=0.5, ent_coef=0.01) runs PPO clipped objective update. Returns dict of losses. select_action(obs) -> (action, log_prob, value) for inference.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "metrics/stability.py", font: "Courier New", size: 20, bold: true, color: AMBER })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "compute_convergence_episode(reward_history: list, threshold: float = -0.5, window: int = 20) -> int: returns episode index where rolling mean reward first exceeds threshold and stays above for window episodes. Returns -1 if never converged. compute_oscillation(trajectories: list of arrays, last_n: int = 100) -> float: variance of theta values across last_n episodes of a trained agent. compute_recovery_time(env, agent, n_trials: int = 20) -> float: uses PerturbationWrapper, measures mean steps to return within 5 degrees after perturbation.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "metrics/lyapunov.py", font: "Courier New", size: 20, bold: true, color: AMBER })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "lyapunov_energy(state: np.ndarray) -> float: V(x) = KE + PE with same constants as EnergyReward. compute_dV_dt(trajectory: list of states) -> np.ndarray: finite differences of lyapunov_energy along trajectory. lyapunov_satisfaction_rate(trajectories: list) -> float: fraction of timesteps where dV/dt < 0, averaged over all trajectories. This is the paper's key theoretical metric.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "metrics/logger.py", font: "Courier New", size: 20, bold: true, color: AMBER })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "ExperimentLogger: saves per-episode stats (episode, reward, length, mean_angle_var, dV_dt_mean) to a CSV at results/{reward_type}_seed{seed}.csv. log_episode(ep, stats_dict). save() flushes to disk. Also logs to stdout at every 50 episodes.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "train.py", font: "Courier New", size: 20, bold: true, color: GRAY })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "CLI: python train.py --reward_type [distance|energy|sparse|shaped_sparse] --seed INT --total_steps INT (default 500000) --config configs/experiment.yaml. Loads config, sets random seed (numpy + torch + random), instantiates env with correct reward_fn, wraps with EpisodeLogger, runs PPO training loop, logs with ExperimentLogger, saves final model to checkpoints/{reward_type}_seed{seed}.pt.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "run_all_experiments.py", font: "Courier New", size: 20, bold: true, color: GRAY })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Iterates over all 4 reward types and seeds [0, 1, 2, 3, 4] (5 seeds each = 20 total runs). Uses Python multiprocessing.Pool with max 4 workers. Each worker calls subprocess.run(['python', 'train.py', '--reward_type', rt, '--seed', str(s)]). Prints progress. Creates results/ and checkpoints/ directories if missing.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "analyze.py", font: "Courier New", size: 20, bold: true, color: GRAY })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Loads all CSVs from results/. Produces 3 matplotlib figures saved to figures/: (1) convergence_curves.png: smoothed reward vs episode for all 4 reward types with std shading; (2) oscillation_boxplot.png: box plot of steady-state angle variance per reward type; (3) lyapunov_scatter.png: scatter plot of Lyapunov satisfaction rate (x-axis) vs steady-state oscillation (y-axis) with one point per seed per reward type, colour-coded. Prints a summary table to stdout.", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "configs/experiment.yaml", font: "Courier New", size: 20, bold: true, color: GRAY })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "Include: total_steps: 500000, n_rollout_steps: 2048, ppo_epochs: 10, batch_size: 64, lr: 0.0003, gamma: 0.99, gae_lambda: 0.95, clip_eps: 0.2, vf_coef: 0.5, ent_coef: 0.01, convergence_threshold: -0.5, convergence_window: 20, perturbation_trials: 20, seeds: [0, 1, 2, 3, 4], reward_types: [distance, energy, sparse, shaped_sparse]", font: "Arial", size: 19, color: "333333" })] }),

            new Paragraph({ spacing: { before: 40, after: 20 }, children: [new TextRun({ text: "requirements.txt", font: "Courier New", size: 20, bold: true, color: GRAY })] }),
            new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: "gymnasium>=0.29.0, torch>=2.0.0, numpy>=1.24.0, matplotlib>=3.7.0, pyyaml>=6.0, pandas>=2.0.0", font: "Arial", size: 19, color: "333333" })] }),

            spacer(40),
            new Paragraph({ spacing: { before: 0, after: 40 }, children: [new TextRun({ text: "CRITICAL CONSTRAINTS", font: "Arial", size: 21, bold: true, color: CORAL })] }),
            ...[
              "All agent hyperparameters (LR, batch size, architecture, clip_eps) must be IDENTICAL across all 4 reward conditions. The ONLY variable is the reward function.",
              "Do NOT use any existing pendulum environment from Gymnasium. Implement the physics from scratch as specified.",
              "All reward functions must inherit from rewards/base.py RewardFn and implement the exact interface.",
              "Results must be saved as CSVs to results/{reward_type}_seed{seed}.csv with consistent column names: episode, total_reward, ep_length, angle_variance, lyapunov_satisfaction_rate.",
              "The analyze.py script must work by loading ONLY the CSV files — no dependency on trained model checkpoints.",
              "All random seeds must be set at the start of train.py for full reproducibility: numpy, torch, and Python random module.",
              "Include docstrings for every class and method.",
            ].map(t => new Paragraph({ numbering: { reference: "bullets", level: 0 }, spacing: { before: 30, after: 30 }, children: [new TextRun({ text: t, font: "Arial", size: 19, color: "333333" })] })),

            spacer(40),
            new Paragraph({ spacing: { before: 0, after: 20 }, children: [new TextRun({ text: "END OF PROMPT", font: "Arial", size: 20, bold: true, color: ACCENT })] }),
          ]
        })]})],
      }),

      pageBreak(),

      // ══════════════════════════════════════════
      // SECTION 1: PROJECT OVERVIEW
      // ══════════════════════════════════════════
      h1("Section 1: Project Overview"),

      h2("Research Question", ACCENT),
      body("Does the structure of a reward function — specifically its alignment with Lyapunov stability conditions — predict the quality of the resulting control policy in nonlinear dynamical systems? This project provides an empirical answer using the triple inverted pendulum as a canonical benchmark."),

      h2("The Core Hypothesis", ACCENT),
      body("Reward formulations that approximate Lyapunov descent conditions (dV/dt < 0 along trajectories) will produce policies with faster convergence, lower steady-state oscillation, and greater robustness to perturbations than formulations that do not."),

      h2("Why Your Background Makes This Possible", TEAL),
      spacer(40),
      labelValueTable([
        ["Your project", "Why it applies", "F4F3FE", LIGHT_BG, ACCENT, ACCENT],
        ["Triple inverted pendulum RL", "Directly the benchmark system — you have working baselines", "FFFFFF", "FFFFFF"],
        ["PID + state estimation (2-wheel robot)", "Lyapunov theory connects classical control to RL reward design", "FFFFFF", "FFFFFF"],
        ["AP Physics C", "Kinetic/potential energy equations are the theoretical core", "FFFFFF", "FFFFFF"],
        ["AP Calculus BC", "dV/dt computation requires chain rule on multi-variable systems", "FFFFFF", "FFFFFF"],
        ["GPU parallelisation work", "Accelerates the 20-run experiment sweep significantly", "FFFFFF", "FFFFFF"],
      ]),

      pageBreak(),

      // ══════════════════════════════════════════
      // SECTION 2: FILE STRUCTURE
      // ══════════════════════════════════════════
      h1("Section 2: File Structure & Architecture"),

      h2("Directory Layout", ACCENT),
      codeBlock([
        "reward_shaping_paper/",
        "├── envs/",
        "│   ├── __init__.py",
        "│   ├── pendulum_env.py       # Triple pendulum physics (Gymnasium)",
        "│   └── wrappers.py           # Perturbation + logging wrappers",
        "├── rewards/",
        "│   ├── __init__.py",
        "│   ├── base.py               # Abstract RewardFn class",
        "│   ├── distance.py           # r = -||theta||^2",
        "│   ├── energy.py             # r = -(KE + PE)  [Lyapunov-aligned]",
        "│   ├── sparse.py             # r = +1 if balanced, else 0",
        "│   └── shaped_sparse.py      # Curriculum: dense -> sparse annealing",
        "├── agent/",
        "│   ├── __init__.py",
        "│   ├── ppo.py                # PPO training loop",
        "│   ├── networks.py           # Actor-Critic MLP (64x64)",
        "│   └── buffer.py             # Rollout buffer + GAE",
        "├── metrics/",
        "│   ├── __init__.py",
        "│   ├── stability.py          # Convergence, oscillation, recovery metrics",
        "│   ├── lyapunov.py           # dV/dt computation, satisfaction rate",
        "│   └── logger.py             # CSV logging per experiment run",
        "├── configs/",
        "│   └── experiment.yaml       # All hyperparameters",
        "├── results/                  # Auto-created: CSVs per reward × seed",
        "├── checkpoints/              # Auto-created: .pt model files",
        "├── figures/                  # Auto-created: paper plots",
        "├── train.py                  # CLI: single experiment run",
        "├── run_all_experiments.py    # Sweeps all 4 × 5 = 20 runs",
        "├── analyze.py                # Generates all paper figures",
        "└── requirements.txt",
      ]),

      spacer(80),
      h2("Data Flow Architecture", ACCENT),
      body("The architecture enforces a clean separation between the environment physics, the reward signal, the agent, and the analysis pipeline. Only one thing changes between experimental conditions: the reward function injected into the environment."),
      spacer(40),
      codeBlock([
        "configs/experiment.yaml",
        "         |",
        "         v",
        "train.py (CLI)  -->  TripleInvertedPendulumEnv(reward_fn=<chosen>)",
        "                              |",
        "                     EpisodeLogger wrapper",
        "                              |",
        "                     PPOAgent.collect_rollout()",
        "                              |",
        "                     PPOAgent.update()  <-- RolloutBuffer + GAE",
        "                              |",
        "                     ExperimentLogger.log_episode()",
        "                              |",
        "                     results/{reward_type}_seed{n}.csv",
        "                              |",
        "                     analyze.py  -->  figures/*.png",
      ]),

      pageBreak(),

      // ══════════════════════════════════════════
      // SECTION 3: ENVIRONMENT
      // ══════════════════════════════════════════
      h1("Section 3: Environment Implementation"),

      h2("Triple Inverted Pendulum Physics", ACCENT),
      body("The environment implements a three-link pendulum on a cart. All three joints must remain near vertical (upright equilibrium). This is a classic nonlinear control benchmark chosen because it is difficult enough to require sophisticated reward shaping, but simple enough to analyse theoretically."),

      h3("State & Action Spaces"),
      labelValueTable([
        ["Variable", "Description", LIGHT_BG, LIGHT_BG, ACCENT, ACCENT],
        ["theta1, theta2, theta3", "Joint angles in radians (0 = upright)", "FFFFFF", "FFFFFF"],
        ["theta1_dot, theta2_dot, theta3_dot", "Angular velocities (rad/s)", "FFFFFF", "FFFFFF"],
        ["Action", "Torque at base joint: Box(-2, 2, shape=(1,))", "FFFFFF", "FFFFFF"],
        ["dt", "Integration step: 0.02 seconds", "FFFFFF", "FFFFFF"],
        ["Max episode", "1000 steps (20 seconds simulated)", "FFFFFF", "FFFFFF"],
        ["Termination", "Any |theta_i| > pi/2 (90 degrees)", "FFFFFF", "FFFFFF"],
      ]),

      spacer(80),
      h2("pendulum_env.py — Full Logic", TEAL),
      codeBlock([
        "class TripleInvertedPendulumEnv(gym.Env):",
        "    def __init__(self, reward_fn: RewardFn):",
        "        # State: [t1, t2, t3, t1d, t2d, t3d]",
        "        self.observation_space = Box(-inf, inf, shape=(6,))",
        "        self.action_space = Box(-2.0, 2.0, shape=(1,))",
        "        self.reward_fn = reward_fn",
        "        self.m, self.L, self.g = 1.0, 0.5, 9.81",
        "        self.dt = 0.02",
        "        self.max_steps = 1000",
        "",
        "    def reset(self, seed=None):",
        "        angles = np.random.uniform(-0.05, 0.05, 3)",
        "        vels   = np.zeros(3)",
        "        self.state = np.concat([angles, vels])",
        "        self.step_count = 0",
        "        return self.state.copy(), {}",
        "",
        "    def step(self, action):",
        "        old_state = self.state.copy()",
        "        self._integrate(action)  # Euler step on equations of motion",
        "        reward = self.reward_fn.compute(old_state, action, self.state)",
        "        self.step_count += 1",
        "        terminated = any(abs(self.state[:3]) > np.pi/2)",
        "        truncated  = self.step_count >= self.max_steps",
        "        return self.state.copy(), reward, terminated, truncated, {}",
        "",
        "    def _integrate(self, action):",
        "        # Chain pendulum equations of motion (Euler integration)",
        "        t, td = self.state[:3], self.state[3:]",
        "        # Angular accelerations from torque + gravity",
        "        tdd = (action[0] - self.m*self.g*self.L*np.sin(t)) / (self.m*self.L**2)",
        "        self.state[3:] += tdd * self.dt",
        "        self.state[:3] += self.state[3:] * self.dt",
      ]),

      spacer(80),
      h2("wrappers.py — Logic", TEAL),
      body("Two wrappers stack on top of the base environment. They are applied in this order: PerturbationWrapper (inner) then EpisodeLogger (outer). Wrap order matters for the robustness test — the logger must see post-perturbation trajectories."),
      codeBlock([
        "PerturbationWrapper(gym.Wrapper):",
        "  - On reset(): sample perturb_step = randint(200, 400)",
        "  - On step(): if self.t == perturb_step:",
        "      obs[3] += uniform(-1.5, 1.5)  # impulse to theta1_dot",
        "      obs[5] += uniform(-1.5, 1.5)  # impulse to theta3_dot",
        "      info['perturb_step'] = self.t",
        "",
        "EpisodeLogger(gym.Wrapper):",
        "  - Accumulates (reward, state) each step",
        "  - On episode end: appends dict to self.episode_log",
        "    {'episode': n, 'total_reward': float, 'length': int,",
        "     'trajectory': list of states}",
        "  - get_episodes() -> list[dict]",
      ]),

      pageBreak(),

      // ══════════════════════════════════════════
      // SECTION 4: REWARD FUNCTIONS
      // ══════════════════════════════════════════
      h1("Section 4: Reward Function Implementations"),

      h2("The Four Formulations", ACCENT),
      body("All four reward functions implement the same interface from rewards/base.py. They are injected into the environment at construction time. No other code changes between experimental conditions."),

      spacer(40),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2800, 3280, 3280],
        rows: [
          threeColRow("Reward type", "Formula", "Lyapunov aligned?", true),
          threeColRow("distance", "r = -sum(theta_i^2)", "Partial — penalises position, not energy rate"),
          threeColRow("energy", "r = -(KE + PE)", "Yes — directly minimises Lyapunov candidate V"),
          threeColRow("sparse", "r = 1 if balanced else 0", "No direct connection — no gradient signal"),
          threeColRow("shaped_sparse", "alpha*sparse + (1-alpha)*energy", "Yes — inherits from energy component"),
        ]
      }),

      spacer(80),
      h2("energy.py — The Theoretical Core", TEAL),
      body("This is the most important reward function in the paper. It directly implements V(x) = KE + PE, which is a valid Lyapunov function for the pendulum system. By rewarding r = -V(x), the agent is incentivised to follow trajectories along which V decreases — exactly the Lyapunov stability condition."),
      codeBlock([
        "class EnergyReward(RewardFn):",
        "    m, L, g = 1.0, 0.5, 9.81",
        "",
        "    def compute(self, state, action, next_state):",
        "        theta     = next_state[:3]",
        "        theta_dot = next_state[3:]",
        "        KE = 0.5 * self.m * self.L**2 * np.sum(theta_dot**2)",
        "        PE = self.m * self.g * self.L * np.sum(1 - np.cos(theta))",
        "        return -(KE + PE)",
        "",
        "    # V(x) at upright equilibrium = 0 (global minimum)",
        "    # V(x) > 0 everywhere else",
        "    # dV/dt < 0 when reward > reward_prev  <=> energy decreasing",
      ]),

      spacer(80),
      h2("shaped_sparse.py — The Curriculum", TEAL),
      body("The curriculum reward solves the exploration-exploitation tradeoff: early in training, the energy signal provides dense gradient information so the agent can find the upright position. As training progresses, alpha anneals toward 1.0, transitioning to sparse rewards that produce tighter, more stable policies."),
      codeBlock([
        "class ShapedSparseReward(RewardFn):",
        "    def __init__(self, total_steps=500000):",
        "        self.energy_fn = EnergyReward()",
        "        self.sparse_fn = SparseReward()",
        "        self.total_steps = total_steps",
        "        self.current_step = 0",
        "",
        "    def update_step(self, step: int):",
        "        self.current_step = step",
        "",
        "    def compute(self, state, action, next_state):",
        "        alpha = min(1.0, self.current_step / (0.5 * self.total_steps))",
        "        r_energy = self.energy_fn.compute(state, action, next_state)",
        "        r_sparse = self.sparse_fn.compute(state, action, next_state)",
        "        return alpha * r_sparse + (1 - alpha) * r_energy",
      ]),

      pageBreak(),

      // ══════════════════════════════════════════
      // SECTION 5: AGENT
      // ══════════════════════════════════════════
      h1("Section 5: Agent Implementation (PPO)"),

      h2("Why PPO", ACCENT),
      body("PPO (Proximal Policy Optimisation) is chosen because it is stable, well-understood, and widely used for continuous control. Crucially for this paper, PPO's sample efficiency and stability mean that differences in convergence speed are more likely attributable to reward quality than to algorithm variance."),

      h2("networks.py — Architecture", CORAL),
      body("The architecture is intentionally minimal. A 2-layer MLP with 64 hidden units per layer and tanh activations. The same architecture is used for all four reward conditions — holding neural capacity constant isolates reward design as the independent variable."),
      codeBlock([
        "class ActorCriticNet(nn.Module):",
        "    def __init__(self, obs_dim=6, action_dim=1):",
        "        super().__init__()",
        "        self.trunk = nn.Sequential(",
        "            nn.Linear(obs_dim, 64), nn.Tanh(),",
        "            nn.Linear(64, 64),      nn.Tanh()",
        "        )",
        "        self.policy_mean = nn.Linear(64, action_dim)",
        "        self.log_std     = nn.Parameter(torch.full((action_dim,), -0.5))",
        "        self.value_head  = nn.Linear(64, 1)",
        "",
        "    def forward(self, x):",
        "        features = self.trunk(x)",
        "        mean  = self.policy_mean(features)",
        "        value = self.value_head(features).squeeze(-1)",
        "        return mean, self.log_std.expand_as(mean), value",
      ]),

      spacer(80),
      h2("buffer.py — GAE Advantage Estimation", CORAL),
      codeBlock([
        "def compute_advantages(self, gamma=0.99, lam=0.95):",
        "    # Generalised Advantage Estimation (Schulman et al. 2016)",
        "    advantages = []",
        "    gae = 0",
        "    for t in reversed(range(len(self.rewards))):",
        "        delta = (self.rewards[t]",
        "                 + gamma * self.values[t+1] * (1 - self.dones[t])",
        "                 - self.values[t])",
        "        gae = delta + gamma * lam * (1 - self.dones[t]) * gae",
        "        advantages.insert(0, gae)",
        "    self.advantages = torch.tensor(advantages)",
        "    self.returns = self.advantages + self.values[:-1]",
      ]),

      spacer(80),
      h2("PPO Hyperparameters", CORAL),
      spacer(40),
      labelValueTable([
        ["Hyperparameter", "Value", LIGHT_BG, LIGHT_BG, ACCENT, ACCENT],
        ["Learning rate", "3e-4 (Adam)"],
        ["Rollout steps (n_steps)", "2048"],
        ["PPO epochs per update", "10"],
        ["Mini-batch size", "64"],
        ["Clip epsilon", "0.2"],
        ["Value function coefficient", "0.5"],
        ["Entropy coefficient", "0.01"],
        ["GAE lambda", "0.95"],
        ["Discount gamma", "0.99"],
        ["Total training steps", "500,000"],
        ["Network architecture", "MLP 64x64 tanh, shared trunk"],
      ]),

      pageBreak(),

      // ══════════════════════════════════════════
      // SECTION 6: METRICS
      // ══════════════════════════════════════════
      h1("Section 6: Metrics & Analysis"),

      h2("The Three Stability Metrics", ACCENT),
      body("These three metrics operationalise the paper's claims. They must be computed identically for all four reward conditions. The third metric — Lyapunov satisfaction rate — is the theoretical contribution that distinguishes this paper from a standard RL benchmark comparison."),

      spacer(40),
      h3("Metric 1: Convergence Episode"),
      body("Definition: the first episode at which the rolling-mean reward (window = 20 episodes) crosses a threshold and stays above it. Measures how quickly the agent learns a useful policy."),
      codeBlock([
        "def compute_convergence_episode(reward_history, threshold=-0.5, window=20):",
        "    rolling_mean = pd.Series(reward_history).rolling(window).mean()",
        "    for i, val in enumerate(rolling_mean):",
        "        if val is not None and val > threshold:",
        "            if all(rolling_mean[i:i+window] > threshold):",
        "                return i",
        "    return -1  # Never converged",
      ]),

      spacer(80),
      h3("Metric 2: Steady-State Oscillation"),
      body("Definition: variance of joint angles (theta1, theta2, theta3) across the last 100 episodes of a training run. Lower variance = tighter, more stable policy near the upright equilibrium."),
      codeBlock([
        "def compute_oscillation(trajectories, last_n=100):",
        "    # trajectories: list of arrays, each shape (T, 6)",
        "    recent = trajectories[-last_n:]",
        "    all_angles = np.concat([traj[:, :3] for traj in recent])",
        "    return float(np.var(all_angles))",
      ]),

      spacer(80),
      h3("Metric 3: Recovery Time (Robustness)"),
      body("Definition: after injecting a perturbation impulse (as in PerturbationWrapper), the number of timesteps until all |theta_i| return below 5 degrees. Averaged over 20 perturbation trials on the final trained policy."),
      codeBlock([
        "def compute_recovery_time(env, agent, n_trials=20):",
        "    recovery_steps = []",
        "    for _ in range(n_trials):",
        "        obs, _ = env.reset()",
        "        perturbed = False",
        "        steps_after = 0",
        "        for t in range(1000):",
        "            action, _, _ = agent.select_action(obs)",
        "            obs, _, term, trunc, info = env.step(action)",
        "            if 'perturb_step' in info:",
        "                perturbed = True",
        "            if perturbed:",
        "                steps_after += 1",
        "                if all(abs(obs[:3]) < 0.087):  # 5 degrees",
        "                    recovery_steps.append(steps_after)",
        "                    break",
        "    return np.mean(recovery_steps) if recovery_steps else float('inf')",
      ]),

      pageBreak(),

      h2("lyapunov.py — The Theoretical Metric", AMBER),
      body("The Lyapunov satisfaction rate is the paper's key quantitative finding. It measures what fraction of timesteps the agent's policy actually follows a Lyapunov-descending trajectory — regardless of which reward function was used during training. A policy trained with energy reward should have a high satisfaction rate. The scatter plot correlating this rate against oscillation is the paper's central figure."),
      codeBlock([
        "def lyapunov_energy(state):",
        "    m, L, g = 1.0, 0.5, 9.81",
        "    theta, theta_dot = state[:3], state[3:]",
        "    KE = 0.5 * m * L**2 * np.sum(theta_dot**2)",
        "    PE = m * g * L * np.sum(1 - np.cos(theta))",
        "    return KE + PE",
        "",
        "def compute_dV_dt(trajectory):",
        "    V_vals = np.array([lyapunov_energy(s) for s in trajectory])",
        "    return np.diff(V_vals)  # finite differences, length T-1",
        "",
        "def lyapunov_satisfaction_rate(trajectories):",
        "    descending = []",
        "    for traj in trajectories:",
        "        dV = compute_dV_dt(traj)",
        "        descending.append(np.mean(dV < 0))",
        "    return float(np.mean(descending))  # fraction in [0, 1]",
      ]),

      spacer(80),
      h2("configs/experiment.yaml", AMBER),
      codeBlock([
        "# All hyperparameters — held constant across ALL reward conditions",
        "total_steps:           500000",
        "n_rollout_steps:       2048",
        "ppo_epochs:            10",
        "batch_size:            64",
        "lr:                    0.0003",
        "gamma:                 0.99",
        "gae_lambda:            0.95",
        "clip_eps:              0.2",
        "vf_coef:               0.5",
        "ent_coef:              0.01",
        "convergence_threshold: -0.5",
        "convergence_window:    20",
        "perturbation_trials:   20",
        "seeds:                 [0, 1, 2, 3, 4]",
        "reward_types:",
        "  - distance",
        "  - energy",
        "  - sparse",
        "  - shaped_sparse",
      ]),

      pageBreak(),

      // ══════════════════════════════════════════
      // SECTION 7: TRAIN + RUN + ANALYZE
      // ══════════════════════════════════════════
      h1("Section 7: Experiment Execution"),

      h2("train.py — Single Experiment Run", ACCENT),
      codeBlock([
        "# Usage:",
        "# python train.py --reward_type energy --seed 0",
        "# python train.py --reward_type energy --seed 0 --total_steps 500000",
        "",
        "import argparse, yaml, random, numpy as np, torch",
        "from envs.pendulum_env import TripleInvertedPendulumEnv",
        "from envs.wrappers import PerturbationWrapper, EpisodeLogger",
        "from rewards.distance     import DistanceReward",
        "from rewards.energy       import EnergyReward",
        "from rewards.sparse       import SparseReward",
        "from rewards.shaped_sparse import ShapedSparseReward",
        "from agent.ppo import PPOAgent",
        "from metrics.stability import compute_oscillation, compute_recovery_time",
        "from metrics.lyapunov  import lyapunov_satisfaction_rate",
        "from metrics.logger    import ExperimentLogger",
        "",
        "REWARD_MAP = {",
        "    'distance':     DistanceReward,",
        "    'energy':       EnergyReward,",
        "    'sparse':       SparseReward,",
        "    'shaped_sparse': ShapedSparseReward,",
        "}",
        "",
        "def main():",
        "    # 1. Parse args + load config",
        "    # 2. Set seeds: random.seed(s), np.random.seed(s), torch.manual_seed(s)",
        "    # 3. reward_fn = REWARD_MAP[args.reward_type]()",
        "    # 4. env = EpisodeLogger(PerturbationWrapper(",
        "    #         TripleInvertedPendulumEnv(reward_fn)))",
        "    # 5. agent = PPOAgent(obs_dim=6, action_dim=1, lr=cfg['lr'])",
        "    # 6. logger = ExperimentLogger(args.reward_type, args.seed)",
        "    # 7. Training loop:",
        "    #    while global_step < total_steps:",
        "    #      buffer = agent.collect_rollout(env, n_steps)",
        "    #      losses = agent.update(buffer, ...)",
        "    #      for ep in env.get_new_episodes():",
        "    #        lyap_rate = lyapunov_satisfaction_rate([ep['trajectory']])",
        "    #        logger.log_episode(ep_num, {..., lyap_rate})",
        "    # 8. Save checkpoint to checkpoints/{reward_type}_seed{seed}.pt",
      ]),

      spacer(80),
      h2("run_all_experiments.py — Full Sweep", ACCENT),
      codeBlock([
        "import multiprocessing, subprocess, itertools, os",
        "",
        "REWARD_TYPES = ['distance', 'energy', 'sparse', 'shaped_sparse']",
        "SEEDS = [0, 1, 2, 3, 4]",
        "",
        "def run_one(args):",
        "    reward_type, seed = args",
        "    cmd = ['python', 'train.py',",
        "           '--reward_type', reward_type,",
        "           '--seed', str(seed)]",
        "    subprocess.run(cmd, check=True)",
        "    print(f'Done: {reward_type} seed {seed}')",
        "",
        "if __name__ == '__main__':",
        "    os.makedirs('results', exist_ok=True)",
        "    os.makedirs('checkpoints', exist_ok=True)",
        "    os.makedirs('figures', exist_ok=True)",
        "    combos = list(itertools.product(REWARD_TYPES, SEEDS))",
        "    with multiprocessing.Pool(processes=4) as pool:",
        "        pool.map(run_one, combos)",
        "    print('All 20 runs complete.')",
      ]),

      spacer(80),
      h2("analyze.py — Paper Figures", ACCENT),
      body("This script loads only CSV files from results/ — it does not need model checkpoints. It produces exactly three figures for direct inclusion in the paper."),
      codeBlock([
        "# Figure 1: convergence_curves.png",
        "#   X: episode number",
        "#   Y: smoothed mean episode reward (rolling window=20)",
        "#   4 lines (one per reward type), std shading across 5 seeds",
        "",
        "# Figure 2: oscillation_boxplot.png",
        "#   X: reward type (4 groups)",
        "#   Y: steady-state angle variance",
        "#   Box plot with individual seed points overlaid",
        "",
        "# Figure 3: lyapunov_scatter.png  <-- KEY PAPER FIGURE",
        "#   X: Lyapunov satisfaction rate (0 to 1)",
        "#   Y: steady-state angle variance",
        "#   20 points (4 types × 5 seeds), colour-coded by reward type",
        "#   Expected pattern: negative correlation (higher Lyapunov rate = lower oscillation)",
        "",
        "# Summary table printed to stdout:",
        "# | Reward Type   | Conv. Episode | Oscillation | Recovery Time | Lyapunov Rate |",
        "# | distance      | ...           | ...         | ...           | ...           |",
        "# | energy        | ...           | ...         | ...           | ...           |",
        "# | sparse        | ...           | ...         | ...           | ...           |",
        "# | shaped_sparse | ...           | ...         | ...           | ...           |",
      ]),

      pageBreak(),

      // ══════════════════════════════════════════
      // SECTION 8: BUILD ORDER & TIMELINE
      // ══════════════════════════════════════════
      h1("Section 8: Build Order & Timeline"),

      h2("Recommended Build Sequence", ACCENT),
      body("Build in this order. Each step is independently testable before moving on."),
      spacer(40),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1200, 3560, 4600],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders: BORDERS, width: { size: 1200, type: WidthType.DXA }, shading: { fill: LIGHT_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Week", font: "Arial", size: 19, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 3560, type: WidthType.DXA }, shading: { fill: LIGHT_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Files to build", font: "Arial", size: 19, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 4600, type: WidthType.DXA }, shading: { fill: LIGHT_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "Verification test", font: "Arial", size: 19, bold: true, color: ACCENT })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders: BORDERS, width: { size: 1200, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "1", font: "Arial", size: 19, color: TEAL, bold: true })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 3560, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "pendulum_env.py, wrappers.py, rewards/*.py", font: "Courier New", size: 18, color: TEAL })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 4600, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "env.reset() and env.step() run for 1000 steps without error. All 4 reward functions return finite floats.", font: "Arial", size: 19 })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders: BORDERS, width: { size: 1200, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "2", font: "Arial", size: 19, color: TEAL, bold: true })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 3560, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "networks.py, buffer.py, ppo.py", font: "Courier New", size: 18, color: CORAL })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 4600, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "agent.collect_rollout() fills a buffer. agent.update() runs without NaN losses on random rollout.", font: "Arial", size: 19 })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders: BORDERS, width: { size: 1200, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "3", font: "Arial", size: 19, color: TEAL, bold: true })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 3560, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "stability.py, lyapunov.py, logger.py", font: "Courier New", size: 18, color: AMBER })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 4600, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "lyapunov_satisfaction_rate on a random trajectory returns a value in [0, 1]. Logger creates a valid CSV.", font: "Arial", size: 19 })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders: BORDERS, width: { size: 1200, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "4", font: "Arial", size: 19, color: TEAL, bold: true })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 3560, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "train.py, experiment.yaml", font: "Courier New", size: 18, color: GRAY })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 4600, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "python train.py --reward_type energy --seed 0 --total_steps 10000 completes and saves a CSV.", font: "Arial", size: 19 })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders: BORDERS, width: { size: 1200, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "5–7", font: "Arial", size: 19, color: TEAL, bold: true })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 3560, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "run_all_experiments.py (full sweep)", font: "Courier New", size: 18, color: GRAY })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 4600, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "20 CSVs in results/. Use GPU if available (CUDA from your parallelisation work).", font: "Arial", size: 19 })] })] }),
          ]}),
          new TableRow({ children: [
            new TableCell({ borders: BORDERS, width: { size: 1200, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "8", font: "Arial", size: 19, color: TEAL, bold: true })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 3560, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "analyze.py", font: "Courier New", size: 18, color: GRAY })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 4600, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [new TextRun({ text: "3 figures generated to figures/. Scatter plot shows negative correlation (key finding).", font: "Arial", size: 19 })] })] }),
          ]}),
        ]
      }),

      spacer(80),
      h2("Requirements", ACCENT),
      codeBlock([
        "gymnasium>=0.29.0",
        "torch>=2.0.0",
        "numpy>=1.24.0",
        "matplotlib>=3.7.0",
        "pyyaml>=6.0",
        "pandas>=2.0.0",
        "",
        "# Install:",
        "pip install -r requirements.txt",
        "",
        "# GPU acceleration (leverage your CUDA work):",
        "pip install torch --index-url https://download.pytorch.org/whl/cu118",
      ]),

      pageBreak(),

      // ══════════════════════════════════════════
      // SECTION 9: PAPER FIGURES SPEC
      // ══════════════════════════════════════════
      h1("Section 9: Expected Results & Paper Figures"),

      h2("Figure 1 — Convergence Curves", ACCENT),
      body("Four smoothed reward curves on one plot (one per reward type), with standard deviation shading across 5 seeds. Expected ordering: energy and shaped_sparse converge fastest; sparse converges slowest or not at all. Use matplotlib with seaborn-style aesthetics."),

      h2("Figure 2 — Oscillation Box Plot", ACCENT),
      body("Four box plots (one per reward type) showing steady-state angle variance. Expected ordering: shaped_sparse < energy < distance < sparse. Each box should show the 5-seed distribution with individual points overlaid as jittered dots."),

      h2("Figure 3 — Lyapunov Scatter (Key Figure)", ACCENT),
      body("This is the paper's central contribution figure. X-axis: Lyapunov satisfaction rate. Y-axis: steady-state oscillation. 20 points (4 types x 5 seeds), colour-coded. If the hypothesis holds, this plot will show a clear negative correlation — higher Lyapunov alignment leads to lower oscillation. Include a linear regression line with R² in the legend."),

      spacer(80),
      h2("Summary Table Template", ACCENT),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1960, 1600, 1600, 1600, 2600],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders: BORDERS, width: { size: 1960, type: WidthType.DXA }, shading: { fill: LIGHT_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 100, right: 100 }, children: [new Paragraph({ children: [new TextRun({ text: "Reward type", font: "Arial", size: 18, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 1600, type: WidthType.DXA }, shading: { fill: LIGHT_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 100, right: 100 }, children: [new Paragraph({ children: [new TextRun({ text: "Conv. ep.", font: "Arial", size: 18, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 1600, type: WidthType.DXA }, shading: { fill: LIGHT_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 100, right: 100 }, children: [new Paragraph({ children: [new TextRun({ text: "Oscillation", font: "Arial", size: 18, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 1600, type: WidthType.DXA }, shading: { fill: LIGHT_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 100, right: 100 }, children: [new Paragraph({ children: [new TextRun({ text: "Recovery (steps)", font: "Arial", size: 18, bold: true, color: ACCENT })] })] }),
            new TableCell({ borders: BORDERS, width: { size: 2600, type: WidthType.DXA }, shading: { fill: LIGHT_BG, type: ShadingType.CLEAR }, margins: { top: 80, bottom: 80, left: 100, right: 100 }, children: [new Paragraph({ children: [new TextRun({ text: "Lyapunov rate", font: "Arial", size: 18, bold: true, color: ACCENT })] })] }),
          ]}),
          ...["distance", "energy", "sparse", "shaped_sparse"].map(name =>
            new TableRow({ children: [
              new TableCell({ borders: BORDERS, width: { size: 1960, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 100, right: 100 }, children: [new Paragraph({ children: [new TextRun({ text: name, font: "Courier New", size: 18, color: TEAL })] })] }),
              ...[1600, 1600, 1600, 2600].map(w => new TableCell({ borders: BORDERS, width: { size: w, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 100, right: 100 }, children: [new Paragraph({ children: [new TextRun({ text: "TBD", font: "Arial", size: 18, color: GRAY })] })] }))
            ]})
          )
        ]
      }),

      spacer(120),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 200, after: 40 },
        children: [new TextRun({ text: "Kaivalya Singh  |  Reward Shaping for Stability in Nonlinear Dynamical Systems", font: "Arial", size: 18, color: GRAY, italics: true })]
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Build Document v1.0 — All sections self-contained", font: "Arial", size: 16, color: GRAY })]
      }),

    ]
  }]
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync('/mnt/user-data/outputs/Reward_Shaping_Build_Document.docx', buf);
  console.log('Done.');
});
