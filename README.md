# Reward Shaping for Stability in Nonlinear Dynamical Systems

**Kaivalya Singh** — Evergreen Valley High School

Paper: [`Reward_Shaping_Paper.pdf`](Reward_Shaping_Paper.pdf) · Source: [`Reward_Shaping_Paper.docx`](Reward_Shaping_Paper.docx), [`build_doc.js`](build_doc.js)

## Summary

This paper asks whether a shaped reward can close the gap to model-based control on a system
that is hard to model: a degree-5 underactuated triple inverted pendulum with two actuators.
Four reward formulations are trained with PPO and SAC over N = 5 seeds each — 40 runs in total —
and every configuration is scored against an LQR baseline that has access to the full dynamics.
The core contribution is the Lyapunov Satisfaction Rate (LSR), a stability metric that measures
how often the learned policy actually satisfies a Lyapunov decrease condition instead of merely
collecting return. A second result is methodological: the integrator is a first-class
experimental variable. Euler integration inflates reward variance by 845× against RK4, which is
a sim-to-real gap baked into the training loop.

## Headline numbers

| Result | Value |
|---|---|
| Highest LSR (energy-based reward) | **0.515 ± 0.016** |
| Gap to LQR-optimal closed | **97%** |
| Euler vs RK4 reward-variance inflation | **845×** |
| Design | 4 reward formulations × PPO and SAC × 5 seeds = 40 runs |
| System | degree-5 underactuated triple inverted pendulum, 6D state / 1D action |

## Reproduce

```bash
cd reward_shaping_paper
pip install -r requirements.txt

# one configuration
python train.py --reward_type energy --seed 0 --integrator rk4

# the full grid (4 rewards × 5 seeds), plus the Euler comparison and push tests
python run_all_experiments.py --integrator rk4

# LQR and SAC baselines
python -m baselines.lqr --seed 0
python -m baselines.sac --reward_type energy --seed 0

# every paper figure and summary table
python analyze.py
```

## What is in here

- `reward_shaping_paper/` — training code: `envs/`, `rewards/`, `agent/`, `metrics/`, `baselines/`,
  plus `train.py`, `run_all_experiments.py`, `analyze.py` and configs
- `final_experiment_results/` — recorded run outputs
- `preprints_org_submission/` — the submission bundle
- `Reward_Shaping_Paper.pdf` — the paper

## Licence

MIT — see [`LICENSE`](LICENSE).
