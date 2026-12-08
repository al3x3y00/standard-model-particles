# Standard Model Elementary Particles (`v0.1`)

Curated relational dataset (`.xlsx`) and schema/physics validation script for Standard Model elementary particles. `v0.1` covers the three charged leptons (`electron`, `muon`, `tau`) as an initial vertical slice.

## Structure

```text
.
├── README.md
├── requirements.txt
├── data/
│   └── standard_model_particles.xlsx
└── src/
    └── validate_schema.py
```

## Dataset Schema

`data/standard_model_particles.xlsx` uses three sheets linked by `Particle_ID`:

* `Particles`: `Particle_ID`, `Name`, `Symbol`, `Category`, `Spin_Statistics`, `Generation`, `Has_Antiparticle`
* `Physical_Properties`: `Particle_ID`, `Mass_MeV`, `Mass_Uncertainty_MeV`, `Electric_Charge_e`, `Spin`, `Stability_Status`, `Mean_Lifetime_s`, `Lifetime_Value_Type`
* `Interactions_And_Sources`: `Interaction_Record_ID`, `Particle_ID`, `Interaction_Type`, `Coupling_Charge`, `Source_Reference`

### `v0.1` Records

| `Particle_ID` | Symbol | Gen | Mass (`MeV`) | Unc. (`MeV`) | Charge (`e`) | Stability | Lifetime (`s`) | Lifetime Type |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| `electron` | `e-` | `1` | `0.51099895069` | `0.00000000016` | `-1` | `Stable` | `2.1e36` | `Lower_Bound` |
| `muon` | `µ-` | `2` | `105.6583755` | `0.0000023` | `-1` | `Unstable` | `2.1969811e-6` | `Measured` |
| `tau` | `τ-` | `3` | `1776.93` | `0.09` | `-1` | `Unstable` | `2.903e-13` | `Measured` |

## Validation

`src/validate_schema.py` checks required sheets and columns, key uniqueness and foreign keys, locale decimal strings (`it-IT` / `en-US`), controlled vocabularies, and basic physical consistency (`Mass_MeV >= 0`, `Mean_Lifetime_s > 0`, half-integer spin for fermions).

```bash
pip install -r requirements.txt
python src/validate_schema.py data/standard_model_particles.xlsx
```

Exits with `0` on valid datasets and `1` on validation errors.

## Sources & Scope

Values follow PDG and CODATA references. Additional Standard Model particles (neutrinos, quarks, bosons) are left for potential future versions (`v0.2+`).