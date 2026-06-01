from __future__ import annotations

import re
import shutil
from io import StringIO
from pathlib import Path

import matplotlib
matplotlib.use("Agg")

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

# Input and output settings
LOAD_FILE = "strømforbruk_Tromsøya_2024.xlsx"
TIMEZONE = "Europe/Oslo"
PV_COLUMN = "E_Grid"
PVSYST_TIMESTAMP_SHIFT_HOURS = 0
DATA_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = DATA_DIR / "thesis_results"
OVERWRITE_OUTPUT = True

CSV_DIR = "csv_files"
PLOTS_DIR = "plots"

# Building groups and representative roof areas
BUILDINGS = {
    "residential": {"short": "Res", "count": 10211, "area": 59},
    "commercial": {"short": "Com", "count": 555, "area": 395},
    "civic": {"short": "Civ", "count": 199, "area": 691},
    "education": {"short": "Edu", "count": 211, "area": 530},
    "warehouses": {"short": "Wah", "count": 227, "area": 543},
    "industrial": {"short": "Ind", "count": 238, "area": 356},
}

# Roof variants
ROOF_VARIANTS = {
    "V1": {"S": 100, "E": 0, "W": 0},
    "V2": {"S": 50, "E": 25, "W": 25},
    "V3": {"S": 34, "E": 33, "W": 33},
    "V4": {"S": 20, "E": 40, "W": 40},
    "V5": {"S": 60, "E": 30, "W": 10},
    "V6": {"S": 60, "E": 10, "W": 30},
}
ORIENTATION_NAME = {"S": "South", "E": "East", "W": "West"}

# Parking PV area and parking profile assumptions
PARKING_AREA_M2 = 125_444.0
PARKING_USABLE_SHARE = 0.75
PARKING_PROFILES = {
    "DOMES_EASTWEST": "Domes_EastWest.CSV",
    "DOMES_SOUTHNORTH": "Domes_SouthNorth.CSV",
    "LOWTILT_EAST": "LowTilt_East.CSV",
    "LOWTILT_SOUTH": "LowTilt_South.CSV",
    "LOWTILT_WEST": "LowTilt_West.CSV",
}
# Parking variants. The names P1-P4 are kept short and stable.
PARKING_VARIANTS = {
    "P1": {"LOWTILT_SOUTH": 100},
    "P2": {"LOWTILT_EAST": 25, "LOWTILT_SOUTH": 50, "LOWTILT_WEST": 25},
    "P3": {"DOMES_EASTWEST": 100, "DOMES_SOUTHNORTH": 0},
    "P4": {"DOMES_EASTWEST": 0, "DOMES_SOUTHNORTH": 100},
}

# Facade PV profiles and facade variants
FACADE_PROFILES = {
    "VERTICAL_EAST": "Vertical_East.CSV",
    "VERTICAL_SOUTH": "Vertical_South.CSV",
    "VERTICAL_WEST": "Vertical_West.CSV",
}
# Facade variants. The names F1-F6 are kept short and stable.
FACADE_VARIANTS = {
    "F1": {"VERTICAL_SOUTH": 100},
    "F2": {"VERTICAL_SOUTH": 50, "VERTICAL_EAST": 25, "VERTICAL_WEST": 25},
    "F3": {"VERTICAL_SOUTH": 34, "VERTICAL_EAST": 33, "VERTICAL_WEST": 33},
    "F4": {"VERTICAL_SOUTH": 20, "VERTICAL_EAST": 40, "VERTICAL_WEST": 40},
    "F5": {"VERTICAL_SOUTH": 60, "VERTICAL_EAST": 30, "VERTICAL_WEST": 10},
    "F6": {"VERTICAL_SOUTH": 60, "VERTICAL_EAST": 10, "VERTICAL_WEST": 30},
}
FACADE_SCALES = {"SMALL_FACADE": 0.60, "BIG_FACADE": 0.80}

# Stationary battery scenarios
BATTERIES = {
    "SMALL_BATTERY": {
        "capacity_mwh": 250.0,
        "max_charge_mw": 50.0,
        "max_discharge_mw": 50.0,
        "charge_efficiency": 0.95,
        "discharge_efficiency": 0.95,
        "min_soc_fraction": 0.10,
        "max_soc_fraction": 0.90,
        "initial_soc_fraction": 0.10,
    },
    "MEDIUM_BATTERY": {
        "capacity_mwh": 500.0,
        "max_charge_mw": 100.0,
        "max_discharge_mw": 100.0,
        "charge_efficiency": 0.95,
        "discharge_efficiency": 0.95,
        "min_soc_fraction": 0.10,
        "max_soc_fraction": 0.90,
        "initial_soc_fraction": 0.10,
    },
    "BIG_BATTERY": {
        "capacity_mwh": 1000.0,
        "max_charge_mw": 200.0,
        "max_discharge_mw": 200.0,
        "charge_efficiency": 0.95,
        "discharge_efficiency": 0.95,
        "min_soc_fraction": 0.10,
        "max_soc_fraction": 0.90,
        "initial_soc_fraction": 0.10,
    },
}

# V2G scenarios and hourly availability
V2G_CONNECTED_HOURS = set(range(24))
V2G_DISCHARGE_HOURS = set(range(24))
V2G_AVAILABILITY = {
    0: 0.95, 1: 0.95, 2: 0.95, 3: 0.95, 4: 0.95, 5: 0.95,
    6: 0.95, 7: 0.60, 8: 0.60,
    9: 0.80, 10: 0.80, 11: 0.80, 12: 0.80, 13: 0.80, 14: 0.80,
    15: 0.60, 16: 0.60, 17: 0.80, 18: 0.80,
    19: 0.80, 20: 0.80, 21: 0.95, 22: 0.95, 23: 0.95,
}
V2G_INITIAL_SOC = 0.65
V2G_MIN_SOC = 0.30
V2G_CHARGE_EFFICIENCY = 0.95
V2G_DISCHARGE_EFFICIENCY = 0.95
V2G_VARIANTS = {
    "SMALL_V2G": {"cars": 20000, "capacity_kwh": 80.0, "power_kw": 7.2},
    "MEDIUM_V2G": {"cars": 22500, "capacity_kwh": 80.0, "power_kw": 7.2},
    "BIG_V2G": {"cars": 25000, "capacity_kwh": 80.0, "power_kw": 7.2},
}

# Columns used to describe scenarios and hourly energy flows
SCENARIO_COLS = ["scenario_stage", "scenario_name", "roof_variant", "parking_variant", "facade_variant", "facade_scale", "battery_size", "v2g_size"]
ENERGY_COLS = [
    "load_mwh", "pv_mwh", "self_consumed_mwh", "local_supply_mwh", "surplus_mwh", "import_mwh",
    "battery_charge_mwh", "battery_discharge_mwh", "v2g_charge_mwh", "v2g_discharge_mwh",
    "v2g_discharge_pv_mwh", "v2g_discharge_external_mwh",
]
# Main scenario steps used in the result comparison.
STAGES = [
    "Roof only",
    "Roof + parking",
    "Roof + parking + facade",
    "Roof + parking + facade + battery",
    "Roof + parking + facade + V2G",
    "Roof + parking + facade + battery + V2G",
]
STAGE_LABELS = {
    "Roof only": "Rooftop PV",
    "Roof + parking": "Rooftop + parking PV",
    "Roof + parking + facade": "Rooftop + parking + facade PV",
    "Roof + parking + facade + battery": "PV + battery",
    "Roof + parking + facade + V2G": "PV + V2G",
    "Roof + parking + facade + battery + V2G": "PV + battery + V2G",
}

plt.rcParams.update({"axes.grid": True})


# Function to create safe file names from scenario names
def safe_name(text):
    return re.sub(r"[^a-z0-9]+", "_", str(text).lower()).strip("_")


# Function to save plots as PNG files
def save_plot(path: Path):
    path.parent.mkdir(parents=True, exist_ok=True)
    plt.tight_layout()
    plt.savefig(path.with_suffix(".png"), dpi=300, bbox_inches="tight")
    plt.close()


# Function to calculate ratios
def ratio(num, den):
    num = np.asarray(num, dtype=float)
    den = np.asarray(den, dtype=float)
    out = np.full_like(num, np.nan, dtype=float)
    np.divide(num, den, out=out, where=den > 0)
    return out


# Function to calculate total area for one building group
def building_area(name):
    b = BUILDINGS[name]
    return b["count"] * b["area"]


# Function to calculate total building area
def total_building_area():
    return sum(building_area(name) for name in BUILDINGS)


# Main simulation class
class ThesisSimulation:
    def __init__(self, data_dir: Path, output_dir: Path):
        self.data_dir = data_dir
        self.output_dir = output_dir
        self.roof_cache = {}
        self.parking_cache = {}
        self.facade_cache = {}

    # Function to check that an input file exists
    def path(self, file_name):
        path = self.data_dir / file_name
        if not path.exists():
            raise FileNotFoundError(f"Missing file: {path}")
        return path

    # Function to read and clean hourly load data
    def read_load(self):
        path = self.path(LOAD_FILE)
        preview = pd.read_excel(path, header=None, nrows=30)
        header_row = None
        for i in range(len(preview)):
            values = preview.iloc[i].astype(str).tolist()
            if "Readingtime (UTC)" in values and "Forbruk [MW]" in values:
                header_row = i
                break
        if header_row is None:
            raise ValueError("Could not find load-file header row.")

        df = pd.read_excel(path, header=header_row).rename(columns={"Readingtime (UTC)": "datetime_utc", "Forbruk [MW]": "load_mw"})
        df["datetime_utc"] = pd.to_datetime(df["datetime_utc"], errors="coerce", utc=True)
        df["load_mw"] = pd.to_numeric(df["load_mw"], errors="coerce")
        df = df.dropna(subset=["datetime_utc", "load_mw"]).sort_values("datetime_utc")
        if df["datetime_utc"].duplicated().any():
            raise ValueError("Load file has duplicated timestamps.")
        if (df["load_mw"] < 0).any():
            raise ValueError("Load file has negative values.")
        gaps = df["datetime_utc"].diff().dropna()
        if (gaps != pd.Timedelta(hours=1)).any():
            raise ValueError("Load timestamps are not strictly hourly.")

        df = df.reset_index(drop=True)
        df["datetime_local"] = df["datetime_utc"].dt.tz_convert(TIMEZONE)
        df["hour_local"] = df["datetime_local"].dt.hour
        df["month"] = df["datetime_local"].dt.strftime("%Y-%m")
        df["load_mwh"] = df["load_mw"]
        return df[["datetime_utc", "datetime_local", "hour_local", "month", "load_mw", "load_mwh"]]

    # Function to read one PVsyst output file
    def read_pvsyst(self, path: Path):
        with open(path, "r", encoding="latin1", errors="replace") as f:
            lines = f.readlines()
        header_idx = next((i for i, line in enumerate(lines) if line.lower().startswith("date;")), None)
        if header_idx is None:
            raise ValueError(f"Could not find PVsyst header row in {path.name}")

        cols = [c.strip() for c in lines[header_idx].strip().split(";")]
        df = pd.read_csv(StringIO("".join(lines[header_idx + 1:])), sep=";", names=cols, skip_blank_lines=True)
        if PV_COLUMN not in df.columns:
            raise ValueError(f"Column {PV_COLUMN} not found in {path.name}")

        raw = df[cols[0]].astype(str).str.strip().str.replace(r"\s+", " ", regex=True)
        has_24h = raw.str.contains(r"(?:^|\s)24:00(?::00)?$", regex=True, na=False)
        fixed = raw.str.replace(r"24:00(?::00)?$", "00:00", regex=True)
        dt = pd.to_datetime(fixed, errors="coerce", format="%d/%m/%y %H:%M")
        if dt.notna().sum() == 0:
            dt = pd.to_datetime(fixed, errors="coerce", dayfirst=True)
        dt.loc[has_24h & dt.notna()] = dt.loc[has_24h & dt.notna()] + pd.Timedelta(days=1)
        if PVSYST_TIMESTAMP_SHIFT_HOURS:
            dt = dt + pd.Timedelta(hours=PVSYST_TIMESTAMP_SHIFT_HOURS)

        out = pd.DataFrame({"pvsyst_datetime": dt, "pv_100m2_kw": pd.to_numeric(df[PV_COLUMN], errors="coerce")})
        out = out.dropna(subset=["pvsyst_datetime", "pv_100m2_kw"]).reset_index(drop=True)
        if out.empty or (out["pv_100m2_kw"] < 0).any():
            raise ValueError(f"Invalid PVsyst data in {path.name}")
        out["month_no"] = out["pvsyst_datetime"].dt.month
        out["day"] = out["pvsyst_datetime"].dt.day
        out["hour"] = out["pvsyst_datetime"].dt.hour
        return out

    # Function to align PVsyst data with the load year
    def align_pv(self, load, pvsyst, label):
        keys = ["month_no", "day", "hour"]
        pv = pvsyst[keys + ["pv_100m2_kw"]].copy()
        if pv.duplicated(keys).any():
            raise ValueError(f"{label}: duplicate month-day-hour PV rows.")
        lk = pd.DataFrame({
            "month_no": load["datetime_local"].dt.month,
            "day": load["datetime_local"].dt.day,
            "hour": load["datetime_local"].dt.hour,
        })
        merged = lk.merge(pv, how="left", on=keys, sort=False)
        missing = merged["pv_100m2_kw"].isna()
        if missing.any():
            missing_keys = lk.loc[missing, keys].drop_duplicates()
            feb29_only = len(missing_keys) <= 24 and (missing_keys["month_no"] == 2).all() and (missing_keys["day"] == 29).all()
            if feb29_only:
                lookup = pv.set_index(keys)["pv_100m2_kw"]
                for idx in merged.index[missing]:
                    h = int(merged.at[idx, "hour"])
                    merged.at[idx, "pv_100m2_kw"] = 0.5 * (float(lookup.loc[(2, 28, h)]) + float(lookup.loc[(3, 1, h)]))
            if merged["pv_100m2_kw"].isna().any():
                raise ValueError(f"{label}: PVsyst profile could not be aligned to load timestamps.")
        return merged["pv_100m2_kw"].to_numpy(float)

    # Function to read rooftop PV profile
    def roof_profile(self, load, building, orientation):
        key = (building, orientation)
        if key not in self.roof_cache:
            short = BUILDINGS[building]["short"]
            side = ORIENTATION_NAME[orientation]
            self.roof_cache[key] = self.align_pv(load, self.read_pvsyst(self.path(f"{short}_{side}.CSV")), f"{short}_{side}")
        return self.roof_cache[key]

    # Function to read parking PV profile
    def parking_profile(self, load, name):
        if name not in self.parking_cache:
            self.parking_cache[name] = self.align_pv(load, self.read_pvsyst(self.path(PARKING_PROFILES[name])), name)
        return self.parking_cache[name]

    # Function to read facade PV profile
    def facade_profile(self, load, name):
        if name not in self.facade_cache:
            self.facade_cache[name] = self.align_pv(load, self.read_pvsyst(self.path(FACADE_PROFILES[name])), name)
        return self.facade_cache[name]

    # Function to create the basic hourly PV-load balance
    def base_frame(self, load, stage, name, roof, parking, facade, scale, battery, v2g, pv_mw):
        df = load.copy()
        df["scenario_stage"] = stage
        df["scenario_name"] = name
        df["roof_variant"] = roof
        df["parking_variant"] = parking
        df["facade_variant"] = facade
        df["facade_scale"] = scale
        df["battery_size"] = battery
        df["v2g_size"] = v2g
        df["pv_mw"] = pv_mw
        df["pv_mwh"] = pv_mw
        direct = np.minimum(df["load_mwh"], df["pv_mwh"])
        df["self_consumed_mwh"] = direct
        df["local_supply_mwh"] = direct
        df["surplus_mwh"] = np.maximum(df["pv_mwh"] - df["load_mwh"], 0.0)
        df["import_mwh"] = np.maximum(df["load_mwh"] - df["pv_mwh"], 0.0)
        for col in [
            "battery_charge_mwh", "battery_discharge_mwh", "battery_soc_mwh", "v2g_charge_mwh",
            "v2g_discharge_mwh", "v2g_discharge_pv_mwh", "v2g_discharge_external_mwh", "v2g_soc_mwh",
            "v2g_pv_soc_mwh", "v2g_external_soc_mwh", "v2g_connected_capacity_mwh",
        ]:
            df[col] = 0.0
        return df

    # Function to build rooftop PV scenario
    def build_roof(self, load, roof):
        pv_kw = np.zeros(len(load))
        for building in BUILDINGS:
            area = building_area(building)
            for orient, share in ROOF_VARIANTS[roof].items():
                pv_kw += self.roof_profile(load, building, orient) * (area * share / 100.0) / 100.0
        return self.base_frame(load, "Roof only", roof, roof, "NONE", "NONE", "NONE", "NONE", "NONE", pv_kw / 1000.0)

    # Function to add parking PV to a rooftop scenario
    def add_parking(self, load, roof_df, variant):
        pv_mw = roof_df["pv_mw"].to_numpy().copy()
        total_area = PARKING_AREA_M2 * PARKING_USABLE_SHARE
        for profile, share in PARKING_VARIANTS[variant].items():
            pv_mw += self.parking_profile(load, profile) * (total_area * share / 100.0) / 100.0 / 1000.0
        name = f"{roof_df['scenario_name'].iloc[0]}_PARKING_{variant}"
        return self.base_frame(load, "Roof + parking", name, roof_df["roof_variant"].iloc[0], variant, "NONE", "NONE", "NONE", "NONE", pv_mw)

    # Function to add facade PV
    def add_facade(self, load, parking_df, variant, scale):
        pv_mw = parking_df["pv_mw"].to_numpy().copy()
        total_area = total_building_area() * FACADE_SCALES[scale]
        for profile, share in FACADE_VARIANTS[variant].items():
            pv_mw += self.facade_profile(load, profile) * (total_area * share / 100.0) / 100.0 / 1000.0
        name = f"{parking_df['scenario_name'].iloc[0]}_FACADE_{variant}_{scale}"
        return self.base_frame(load, "Roof + parking + facade", name, parking_df["roof_variant"].iloc[0], parking_df["parking_variant"].iloc[0], variant, scale, "NONE", "NONE", pv_mw)

    # Function to add stationary battery storage
    def add_battery(self, df, battery):
        b = BATTERIES[battery]
        out = df.copy()
        load = out["load_mwh"].to_numpy()
        pv = out["pv_mwh"].to_numpy()
        min_energy = b["capacity_mwh"] * b["min_soc_fraction"]
        max_energy = b["capacity_mwh"] * b["max_soc_fraction"]
        state = b["capacity_mwh"] * b["initial_soc_fraction"]
        state = min(max(state, min_energy), max_energy)
        charge = np.zeros(len(out)); discharge = np.zeros(len(out)); soc = np.zeros(len(out))
        self_consumed = np.zeros(len(out)); surplus_out = np.zeros(len(out)); import_out = np.zeros(len(out))
        for i in range(len(out)):
            direct = min(load[i], pv[i])
            surplus = max(pv[i] - load[i], 0.0)
            deficit = max(load[i] - pv[i], 0.0)
            c = min(surplus, b["max_charge_mw"], (max_energy - state) / b["charge_efficiency"])
            c = max(c, 0.0)
            state += c * b["charge_efficiency"]
            d = min(deficit, b["max_discharge_mw"], (state - min_energy) * b["discharge_efficiency"])
            d = max(d, 0.0)
            state -= d / b["discharge_efficiency"]
            state = min(max(state, min_energy), max_energy)
            charge[i], discharge[i], soc[i] = c, d, state
            self_consumed[i] = direct + d
            surplus_out[i] = max(surplus - c, 0.0)
            import_out[i] = max(deficit - d, 0.0)
        out["scenario_stage"] = "Roof + parking + facade + battery"
        out["scenario_name"] = f"{df['scenario_name'].iloc[0]}_{battery}"
        out["battery_size"] = battery
        out["self_consumed_mwh"] = self_consumed
        out["local_supply_mwh"] = self_consumed
        out["surplus_mwh"] = surplus_out
        out["import_mwh"] = import_out
        out["battery_charge_mwh"] = charge
        out["battery_discharge_mwh"] = discharge
        out["battery_soc_mwh"] = soc
        return out

    # Function to calculate total V2G capacity and power
    def v2g_nominal(self, v2g):
        cfg = V2G_VARIANTS[v2g]
        return cfg["cars"] * cfg["capacity_kwh"] / 1000.0, cfg["cars"] * cfg["power_kw"] / 1000.0

    # Function to get hourly V2G availability
    def v2g_availability(self, hour, scale=1.0):
        return min(max(V2G_AVAILABILITY.get(int(hour), 0.0) * scale, 0.0), 1.0)

    # Function to update V2G SOC when available capacity changes
    def reconcile_v2g(self, state, pv_state, old_cap, new_cap):
        if new_cap <= 0:
            return 0.0, 0.0
        if old_cap <= 0:
            state, pv_state = new_cap * V2G_INITIAL_SOC, 0.0
        elif new_cap > old_cap:
            state += (new_cap - old_cap) * V2G_INITIAL_SOC
        else:
            factor = new_cap / old_cap
            state *= factor
            pv_state *= factor
        state = min(max(state, new_cap * V2G_MIN_SOC), new_cap)
        return state, min(max(pv_state, 0.0), state)

    # Function to split V2G discharge into PV-derived and external energy
    def split_v2g_discharge(self, delivered, state, pv_state):
        if delivered <= 0 or state <= 0:
            return 0.0, 0.0, state, pv_state
        removed = min(delivered / V2G_DISCHARGE_EFFICIENCY, state)
        pv_removed = min(pv_state, removed * min(max(pv_state / state, 0.0), 1.0))
        ext_removed = max(removed - pv_removed, 0.0)
        state = max(state - removed, 0.0)
        pv_state = min(max(pv_state - pv_removed, 0.0), state)
        return pv_removed * V2G_DISCHARGE_EFFICIENCY, ext_removed * V2G_DISCHARGE_EFFICIENCY, state, pv_state

    # Function to add V2G storage
    def add_v2g(self, df, v2g, availability_scale=1.0):
        out = df.copy()
        nominal_cap, nominal_power = self.v2g_nominal(v2g)
        arrays = {name: np.zeros(len(out)) for name in ["charge", "discharge", "pv_d", "ext_d", "soc", "pv_soc", "cap", "self", "local", "surplus", "import"]}
        state = pv_state = old_cap = 0.0
        load = out["load_mwh"].to_numpy(); pv = out["pv_mwh"].to_numpy(); hours = out["hour_local"].to_numpy()
        for i in range(len(out)):
            h = int(hours[i])
            cap = nominal_cap * self.v2g_availability(h, availability_scale)
            power = nominal_power * self.v2g_availability(h, availability_scale)
            state, pv_state = self.reconcile_v2g(state, pv_state, old_cap, cap)
            old_cap = cap
            direct = min(load[i], pv[i])
            surplus = max(pv[i] - load[i], 0.0)
            deficit = max(load[i] - pv[i], 0.0)
            c = 0.0
            if h in V2G_CONNECTED_HOURS and cap > 0:
                c = max(min(surplus, power, (cap - state) / V2G_CHARGE_EFFICIENCY), 0.0)
            state += c * V2G_CHARGE_EFFICIENCY
            pv_state = min(pv_state + c * V2G_CHARGE_EFFICIENCY, state)
            d = pv_d = ext_d = 0.0
            if h in V2G_CONNECTED_HOURS and h in V2G_DISCHARGE_HOURS and cap > 0:
                available = max(state - cap * V2G_MIN_SOC, 0.0)
                d = max(min(deficit, power, available * V2G_DISCHARGE_EFFICIENCY), 0.0)
                pv_d, ext_d, state, pv_state = self.split_v2g_discharge(d, state, pv_state)
            state = min(max(state, cap * V2G_MIN_SOC), cap) if cap > 0 else 0.0
            pv_state = min(max(pv_state, 0.0), state)
            arrays["charge"][i], arrays["discharge"][i], arrays["pv_d"][i], arrays["ext_d"][i] = c, d, pv_d, ext_d
            arrays["soc"][i], arrays["pv_soc"][i], arrays["cap"][i] = state, pv_state, cap
            arrays["self"][i] = direct + pv_d
            arrays["local"][i] = direct + d
            arrays["surplus"][i] = max(surplus - c, 0.0)
            arrays["import"][i] = max(deficit - d, 0.0)
        out["scenario_stage"] = "Roof + parking + facade + V2G"
        out["scenario_name"] = f"{df['scenario_name'].iloc[0]}_{v2g}"
        out["v2g_size"] = v2g
        self.apply_v2g_arrays(out, arrays)
        return out

    # Function to add both stationary battery and V2G
    def add_battery_v2g(self, df, battery, v2g, availability_scale=1.0):
        out = df.copy()
        b = BATTERIES[battery]
        nominal_cap, nominal_power = self.v2g_nominal(v2g)
        n = len(out)
        bc = np.zeros(n); bd = np.zeros(n); bsoc = np.zeros(n)
        va = {name: np.zeros(n) for name in ["charge", "discharge", "pv_d", "ext_d", "soc", "pv_soc", "cap", "self", "local", "surplus", "import"]}
        min_energy = b["capacity_mwh"] * b["min_soc_fraction"]
        max_energy = b["capacity_mwh"] * b["max_soc_fraction"]
        bstate = b["capacity_mwh"] * b["initial_soc_fraction"]
        bstate = min(max(bstate, min_energy), max_energy)
        vstate = pv_vstate = old_cap = 0.0
        load = out["load_mwh"].to_numpy(); pv = out["pv_mwh"].to_numpy(); hours = out["hour_local"].to_numpy()
        for i in range(n):
            h = int(hours[i])
            direct = min(load[i], pv[i])
            surplus = max(pv[i] - load[i], 0.0)
            deficit = max(load[i] - pv[i], 0.0)
            c = max(min(surplus, b["max_charge_mw"], (max_energy - bstate) / b["charge_efficiency"]), 0.0)
            bstate += c * b["charge_efficiency"]
            surplus = max(surplus - c, 0.0)
            d = max(min(deficit, b["max_discharge_mw"], (bstate - min_energy) * b["discharge_efficiency"]), 0.0)
            bstate -= d / b["discharge_efficiency"]
            bstate = min(max(bstate, min_energy), max_energy)
            deficit = max(deficit - d, 0.0)
            bc[i], bd[i], bsoc[i] = c, d, bstate

            avail = self.v2g_availability(h, availability_scale)
            cap, power = nominal_cap * avail, nominal_power * avail
            vstate, pv_vstate = self.reconcile_v2g(vstate, pv_vstate, old_cap, cap)
            old_cap = cap
            vc = 0.0
            if h in V2G_CONNECTED_HOURS and cap > 0:
                vc = max(min(surplus, power, (cap - vstate) / V2G_CHARGE_EFFICIENCY), 0.0)
            vstate += vc * V2G_CHARGE_EFFICIENCY
            pv_vstate = min(pv_vstate + vc * V2G_CHARGE_EFFICIENCY, vstate)
            surplus = max(surplus - vc, 0.0)
            vd = pv_d = ext_d = 0.0
            if h in V2G_CONNECTED_HOURS and h in V2G_DISCHARGE_HOURS and cap > 0:
                available = max(vstate - cap * V2G_MIN_SOC, 0.0)
                vd = max(min(deficit, power, available * V2G_DISCHARGE_EFFICIENCY), 0.0)
                pv_d, ext_d, vstate, pv_vstate = self.split_v2g_discharge(vd, vstate, pv_vstate)
            deficit = max(deficit - vd, 0.0)
            vstate = min(max(vstate, cap * V2G_MIN_SOC), cap) if cap > 0 else 0.0
            pv_vstate = min(max(pv_vstate, 0.0), vstate)
            va["charge"][i], va["discharge"][i], va["pv_d"][i], va["ext_d"][i] = vc, vd, pv_d, ext_d
            va["soc"][i], va["pv_soc"][i], va["cap"][i] = vstate, pv_vstate, cap
            va["self"][i] = direct + d + pv_d
            va["local"][i] = direct + d + vd
            va["surplus"][i], va["import"][i] = surplus, deficit
        out["scenario_stage"] = "Roof + parking + facade + battery + V2G"
        out["scenario_name"] = f"{df['scenario_name'].iloc[0]}_{battery}_{v2g}"
        out["battery_size"], out["v2g_size"] = battery, v2g
        out["battery_charge_mwh"], out["battery_discharge_mwh"], out["battery_soc_mwh"] = bc, bd, bsoc
        self.apply_v2g_arrays(out, va)
        return out

    # Function to write V2G results into the dataframe
    def apply_v2g_arrays(self, out, a):
        out["self_consumed_mwh"] = a["self"]
        out["local_supply_mwh"] = a["local"]
        out["surplus_mwh"] = a["surplus"]
        out["import_mwh"] = a["import"]
        out["v2g_charge_mwh"] = a["charge"]
        out["v2g_discharge_mwh"] = a["discharge"]
        out["v2g_discharge_pv_mwh"] = a["pv_d"]
        out["v2g_discharge_external_mwh"] = a["ext_d"]
        out["v2g_soc_mwh"] = a["soc"]
        out["v2g_pv_soc_mwh"] = a["pv_soc"]
        out["v2g_external_soc_mwh"] = out["v2g_soc_mwh"] - out["v2g_pv_soc_mwh"]
        out["v2g_connected_capacity_mwh"] = a["cap"]

    # Function to calculate annual scenario indicators
    def annual_summary(self, df):
        row = {col: df[col].iloc[0] for col in SCENARIO_COLS}
        for col in ENERGY_COLS:
            row[f"annual_{col}"] = float(df[col].sum())
        out = pd.DataFrame([row])
        out["annual_scr_percent"] = 100 * ratio(out["annual_self_consumed_mwh"], out["annual_pv_mwh"])
        out["annual_ssr_percent"] = 100 * ratio(out["annual_self_consumed_mwh"], out["annual_load_mwh"])
        out["annual_local_supply_percent"] = 100 * ratio(out["annual_local_supply_mwh"], out["annual_load_mwh"])
        for col in list(out.columns):
            if col.startswith("annual_") and col.endswith("_mwh"):
                out[col.replace("_mwh", "_gwh")] = out[col] / 1000.0
        return out

    # Function to calculate monthly scenario indicators
    def monthly_summary(self, df):
        out = df.groupby("month", as_index=False)[ENERGY_COLS].sum().rename(columns={c: f"monthly_{c}" for c in ENERGY_COLS})
        for col in reversed(SCENARIO_COLS):
            out.insert(0, col, df[col].iloc[0])
        out["monthly_scr_percent"] = 100 * ratio(out["monthly_self_consumed_mwh"], out["monthly_pv_mwh"])
        out["monthly_ssr_percent"] = 100 * ratio(out["monthly_self_consumed_mwh"], out["monthly_load_mwh"])
        out["monthly_local_supply_percent"] = 100 * ratio(out["monthly_local_supply_mwh"], out["monthly_load_mwh"])
        for col in list(out.columns):
            if col.startswith("monthly_") and col.endswith("_mwh"):
                out[col.replace("_mwh", "_gwh")] = out[col] / 1000.0
        return out

    # Function to add annual and monthly results to result lists
    def add_summary(self, annual, monthly, df):
        annual.append(self.annual_summary(df))
        monthly.append(self.monthly_summary(df))

    # Function to run all scenarios for one roof variant
    # Main function to run the whole simulation workflow
    def run_scenarios_for_roof(self, load, roof):
        annual, monthly = [], []
        roof_df = self.build_roof(load, roof)
        self.add_summary(annual, monthly, roof_df)
        for parking in PARKING_VARIANTS:
            parking_df = self.add_parking(load, roof_df, parking)
            self.add_summary(annual, monthly, parking_df)
            for facade in FACADE_VARIANTS:
                for scale in FACADE_SCALES:
                    facade_df = self.add_facade(load, parking_df, facade, scale)
                    self.add_summary(annual, monthly, facade_df)
                    for battery in BATTERIES:
                        self.add_summary(annual, monthly, self.add_battery(facade_df, battery))
                    for v2g in V2G_VARIANTS:
                        self.add_summary(annual, monthly, self.add_v2g(facade_df, v2g))
                    for battery in BATTERIES:
                        for v2g in V2G_VARIANTS:
                            self.add_summary(annual, monthly, self.add_battery_v2g(facade_df, battery, v2g))
        return pd.concat(annual, ignore_index=True), pd.concat(monthly, ignore_index=True)

    # Function to return the short roof name
    def roof_short(self, roof):
        return str(roof)

    # Function to order scenario stages
    def stage_order(self, stage):
        return STAGES.index(stage) + 1

    # Function to choose the best scenario at each stage by annual SSR
    def best_by_roof_and_stage(self, annual, monthly):
        rows = []
        monthly_rows = []

        def select_row(stage, filters):
            data = annual[annual["scenario_stage"] == stage].copy()
            for col, value in filters.items():
                data = data[data[col] == value]
            if data.empty:
                raise ValueError(f"No scenario found for {stage} with filters {filters}")
            return data.sort_values("annual_ssr_percent", ascending=False).iloc[0].copy()

        for roof in ROOF_VARIANTS:
            selected_rows = []

            roof_row = select_row("Roof only", {"roof_variant": roof})
            selected_rows.append(roof_row)

            parking_row = select_row("Roof + parking", {"roof_variant": roof})
            selected_rows.append(parking_row)

            facade_row = select_row(
                "Roof + parking + facade",
                {"roof_variant": roof, "parking_variant": parking_row["parking_variant"]},
            )
            selected_rows.append(facade_row)

            base_filters = {
                "roof_variant": roof,
                "parking_variant": facade_row["parking_variant"],
                "facade_variant": facade_row["facade_variant"],
                "facade_scale": facade_row["facade_scale"],
            }

            battery_row = select_row("Roof + parking + facade + battery", base_filters)
            selected_rows.append(battery_row)

            v2g_row = select_row("Roof + parking + facade + V2G", base_filters)
            selected_rows.append(v2g_row)

            combined_row = select_row("Roof + parking + facade + battery + V2G", base_filters)
            selected_rows.append(combined_row)

            for row in selected_rows:
                row["stage_order"] = self.stage_order(row["scenario_stage"])
                rows.append(row)
                m = monthly[monthly["scenario_name"] == row["scenario_name"]].copy()
                m["stage_order"] = self.stage_order(row["scenario_stage"])
                m["comparison_label"] = row["scenario_stage"]
                monthly_rows.append(m)

        selected = pd.DataFrame(rows).sort_values(["roof_variant", "stage_order"]).reset_index(drop=True)
        selected_monthly = pd.concat(monthly_rows, ignore_index=True)
        return selected, selected_monthly

    # Function to calculate improvement from one stage to the next
    def roof_stage_improvements(self, selected):
        out = selected.sort_values(["roof_variant", "stage_order"]).copy()
        for col in ["annual_ssr_percent", "annual_scr_percent", "annual_import_gwh", "annual_surplus_gwh", "annual_pv_gwh"]:
            out[f"previous_{col}"] = out.groupby("roof_variant")[col].shift(1)
        out["change_ssr_percentage_points"] = out["annual_ssr_percent"] - out["previous_annual_ssr_percent"]
        out["change_scr_percentage_points"] = out["annual_scr_percent"] - out["previous_annual_scr_percent"]
        out["import_reduction_gwh"] = out["previous_annual_import_gwh"] - out["annual_import_gwh"]
        out["surplus_reduction_gwh"] = out["previous_annual_surplus_gwh"] - out["annual_surplus_gwh"]
        out["pv_generation_change_gwh"] = out["annual_pv_gwh"] - out["previous_annual_pv_gwh"]
        return out

    # Function to find the highest-load day in each season
    def seasonal_peak_days(self, load):
        load = load.copy()
        load["datetime_local"] = pd.to_datetime(load["datetime_local"])
        load["date"] = load["datetime_local"].dt.date
        load["month_no"] = load["datetime_local"].dt.month
        seasons = {
            "winter": [12, 1, 2],
            "spring": [3, 4, 5],
            "summer": [6, 7, 8],
            "autumn": [9, 10, 11],
        }
        rows = []
        for season, months in seasons.items():
            part = load[load["month_no"].isin(months)].copy()
            if part.empty:
                continue
            daily_peak = part.groupby("date", as_index=False)["load_mw"].max().rename(columns={"load_mw": "daily_peak_load_mw"})
            selected_date = daily_peak.sort_values("daily_peak_load_mw", ascending=False).iloc[0]["date"]
            day = part[part["date"] == selected_date].copy().sort_values("hour_local")
            peak_row = day.sort_values("load_mw", ascending=False).iloc[0]
            rows.append({
                "season": season,
                "selected_date": str(selected_date),
                "peak_hour_local": int(peak_row["hour_local"]),
                "peak_load_mw": float(peak_row["load_mw"]),
            })
        return pd.DataFrame(rows)

    # Main function to run the whole simulation workflow
    def run(self):
        load = self.read_load()

        all_dir = self.output_dir / CSV_DIR / "all_scenarios"
        roof_dir = self.output_dir / CSV_DIR / "by_roof_variant"
        selected_dir = self.output_dir / CSV_DIR / "selected_results"

        annual_parts, monthly_parts = [], []
        for roof in ROOF_VARIANTS:
            print(f"Running roof variant: {roof}")
            annual_roof, monthly_roof = self.run_scenarios_for_roof(load, roof)
            annual_parts.append(annual_roof)
            monthly_parts.append(monthly_roof)
            prefix = self.roof_short(roof)
            annual_roof.to_csv(roof_dir / f"{prefix}_annual_scenarios.csv", index=False)
            monthly_roof.to_csv(roof_dir / f"{prefix}_monthly_scenarios.csv", index=False)

        annual = pd.concat(annual_parts, ignore_index=True)
        monthly = pd.concat(monthly_parts, ignore_index=True)
        annual.to_csv(all_dir / "annual_all_scenarios.csv", index=False)
        monthly.to_csv(all_dir / "monthly_all_scenarios.csv", index=False)

        selected, selected_monthly = self.best_by_roof_and_stage(annual, monthly)
        improvements = self.roof_stage_improvements(selected)
        final_per_roof = selected[selected["scenario_stage"] == "Roof + parking + facade + battery + V2G"].copy()

        selected.to_csv(selected_dir / "best_by_roof_and_stage.csv", index=False)
        selected_monthly.to_csv(selected_dir / "monthly_best_by_roof_and_stage.csv", index=False)
        improvements.to_csv(selected_dir / "roof_stage_improvements.csv", index=False)
        final_per_roof.to_csv(selected_dir / "final_best_per_roof.csv", index=False)

        # Peak-day plots are based on the original load data.
        peak_days = self.seasonal_peak_days(load)

        self.make_plots(load, selected, selected_monthly, peak_days)
        self.write_report(annual, improvements)
        return annual, monthly

    # Function to create all thesis plots
    def make_plots(self, load, selected, selected_monthly, peak_days):
        self.plot_monthly_load(load)
        self.plot_v2g_hourly_availability()
        self.plot_monthly_load_vs_pv_by_stage(load, selected_monthly)

        self.plot_annual_stage_v1_v6(selected, "annual_ssr_percent")
        self.plot_annual_stage_v1_v6(selected, "annual_scr_percent")

        self.plot_monthly_stage_v1_v6(selected_monthly, "monthly_ssr_percent")
        self.plot_monthly_stage_v1_v6(selected_monthly, "monthly_scr_percent")
        self.plot_monthly_stage_v1_v6(selected_monthly, "monthly_import_gwh")
        self.plot_monthly_stage_v1_v6(selected_monthly, "monthly_surplus_gwh")

        self.plot_seasonal_peak_days(load, peak_days)

    # Function to plot hourly V2G availability
    def plot_v2g_hourly_availability(self):
        hours = list(V2G_AVAILABILITY.keys())
        availability_percent = [100 * V2G_AVAILABILITY[h] for h in hours]

        plt.figure(figsize=(11, 5))
        plt.bar(hours, availability_percent)
        plt.title("Hourly V2G availability profile")
        plt.xlabel("Hour of day")
        plt.ylabel("Availability (%)")
        plt.xticks(range(24))
        save_plot(self.output_dir / PLOTS_DIR / "v2g_hourly_availability")

    # Function to plot monthly load
    def plot_monthly_load(self, load):
        monthly = load.groupby("month", as_index=False).agg(monthly_load_gwh=("load_mwh", lambda x: x.sum() / 1000.0))
        monthly.to_csv(self.output_dir / CSV_DIR / "monthly_load.csv", index=False)
        plt.figure(figsize=(11, 5))
        plt.bar(monthly["month"], monthly["monthly_load_gwh"])
        plt.title("Monthly electricity load")
        plt.xlabel("Month")
        plt.ylabel("Load (GWh)")
        plt.xticks(rotation=45)
        save_plot(self.output_dir / PLOTS_DIR / "monthly_load")


    # Function to plot monthly load and PV production for each stage
    def plot_monthly_load_vs_pv_by_stage(self, load, selected_monthly):
        monthly_load = load.groupby("month", as_index=False).agg(
            monthly_load_gwh=("load_mwh", lambda x: x.sum() / 1000.0)
        )

        for stage in STAGES:
            data = selected_monthly[selected_monthly["scenario_stage"] == stage].copy()
            if data.empty:
                continue

            plt.figure(figsize=(12, 6))
            plt.plot(
                monthly_load["month"],
                monthly_load["monthly_load_gwh"],
                marker="o",
                linewidth=2.8,
                label="Load",
            )

            for roof in ROOF_VARIANTS:
                d = data[data["roof_variant"] == roof].sort_values("month")
                if not d.empty:
                    plt.plot(
                        d["month"],
                        d["monthly_pv_gwh"],
                        marker="o",
                        linewidth=2,
                        label=self.roof_short(roof),
                    )

            plt.title(f"Monthly load and PV production: {stage}")
            plt.xlabel("Month")
            plt.ylabel("Energy (GWh/month)")
            plt.xticks(rotation=45)
            plt.legend(title="Load / roof variant", ncol=3)
            save_plot(
                self.output_dir
                / PLOTS_DIR
                / "monthly_load_vs_pv_by_stage"
                / f"monthly_load_vs_pv_{safe_name(stage)}_v1_to_v6"
            )

    # Function to plot annual SSR or SCR comparison
    def plot_annual_stage_v1_v6(self, selected, metric):
        settings = {
            "annual_ssr_percent": ("annual_ssr_by_stage", "Annual SSR (%)", "Annual SSR comparison"),
            "annual_scr_percent": ("annual_scr_by_stage", "Annual SCR (%)", "Annual SCR comparison"),
        }
        folder, ylabel, title = settings[metric]
        stage_names = {stage: safe_name(stage) for stage in STAGES}

        for stage in STAGES:
            d = selected[selected["scenario_stage"] == stage].copy().sort_values("roof_variant")
            if d.empty:
                continue

            labels = [self.roof_short(v) for v in d["roof_variant"]]
            plt.figure(figsize=(9, 5))
            plt.bar(labels, d[metric])
            plt.title(f"{title}: {stage}")
            plt.xlabel("Roof variant")
            plt.ylabel(ylabel)
            save_plot(self.output_dir / PLOTS_DIR / folder / f"{folder}_{stage_names[stage]}_v1_to_v6")

    # Function to plot monthly SSR, SCR, import or surplus
    def plot_monthly_stage_v1_v6(self, selected_monthly, metric):
        settings = {
            "monthly_ssr_percent": ("monthly_ssr_by_stage", "SSR (%)", "Monthly SSR comparison"),
            "monthly_scr_percent": ("monthly_scr_by_stage", "SCR (%)", "Monthly SCR comparison"),
            "monthly_import_gwh": ("monthly_import_by_stage", "Import (GWh/month)", "Monthly import comparison"),
            "monthly_surplus_gwh": ("monthly_surplus_by_stage", "Surplus (GWh/month)", "Monthly surplus comparison"),
        }
        folder, ylabel, title = settings[metric]
        stage_names = {stage: safe_name(stage) for stage in STAGES}
        for stage in STAGES:
            data = selected_monthly[selected_monthly["scenario_stage"] == stage].copy()
            if data.empty:
                continue
            plt.figure(figsize=(12, 6))
            for roof in ROOF_VARIANTS:
                d = data[data["roof_variant"] == roof].sort_values("month")
                if not d.empty:
                    plt.plot(d["month"], d[metric], marker="o", linewidth=2, label=self.roof_short(roof))
            plt.title(f"{title}: {stage}")
            plt.xlabel("Month")
            plt.ylabel(ylabel)
            plt.xticks(rotation=45)
            plt.legend(title="Roof variant", ncol=3)
            save_plot(self.output_dir / PLOTS_DIR / folder / f"{folder}_{stage_names[stage]}_v1_to_v6")

    # Function to plot seasonal peak-load days
    def plot_seasonal_peak_days(self, load, peak_days):
        load = load.copy()
        load["datetime_local"] = pd.to_datetime(load["datetime_local"])
        load["date_str"] = load["datetime_local"].dt.strftime("%Y-%m-%d")
        load["plot_hour"] = load["datetime_local"].dt.hour + 1

        for _, row in peak_days.iterrows():
            season = row["season"]
            day = row["selected_date"]
            d = load[load["date_str"] == day].copy().sort_values("plot_hour")
            if d.empty:
                continue
            plt.figure(figsize=(12, 5))
            plt.bar(d["plot_hour"], d["load_mw"])
            plt.title(f"Load per hour on seasonal peak day – {season.capitalize()} ({day})")
            plt.xlabel("Hour (1–24)")
            plt.ylabel("Load (MW)")
            plt.xticks(range(1, 25))
            save_plot(self.output_dir / PLOTS_DIR / "seasonal_peak_days" / f"peak_day_{season}")


    # Function to write selected scenario details in the report
    def stage_details_for_report(self, row):
        stage = row["scenario_stage"]
        parts = []
        if stage in ["Roof + parking", "Roof + parking + facade", "Roof + parking + facade + battery", "Roof + parking + facade + V2G", "Roof + parking + facade + battery + V2G"]:
            parts.append(f"parking={row['parking_variant']}")
        if stage in ["Roof + parking + facade", "Roof + parking + facade + battery", "Roof + parking + facade + V2G", "Roof + parking + facade + battery + V2G"]:
            parts.append(f"facade={row['facade_variant']}")
            parts.append(f"facade_scale={row['facade_scale']}")
        if stage in ["Roof + parking + facade + battery", "Roof + parking + facade + battery + V2G"]:
            parts.append(f"battery={row['battery_size']}")
        if stage in ["Roof + parking + facade + V2G", "Roof + parking + facade + battery + V2G"]:
            parts.append(f"V2G={row['v2g_size']}")
        if not parts:
            return "roof only"
        return ", ".join(parts)

    # Function to write the text report
    def write_report(self, annual, improvements):
        lines = [
            "Simulation Results",
            "==================",
            "",
            f"Total annual scenarios calculated: {len(annual)}",
            "Best scenario at each stage is selected by highest annual SSR.",
            "",
            "Step-by-step improvement by roof variant",
            "----------------------------------------",
        ]

        for roof in ROOF_VARIANTS:
            data = improvements[improvements["roof_variant"] == roof].sort_values("stage_order")
            if data.empty:
                continue

            first = data.iloc[0]
            final = data.iloc[-1]
            lines += [
                "",
                f"{roof}",
                "-" * len(str(roof)),
                f"Total SSR improvement from roof-only to final combined case: {final['annual_ssr_percent'] - first['annual_ssr_percent']:+.2f} percent",
                f"Final SSR: {final['annual_ssr_percent']:.2f}%",
                f"Final SCR: {final['annual_scr_percent']:.2f}%",
                f"Final import: {final['annual_import_gwh']:.2f} GWh/year",
                f"Final surplus: {final['annual_surplus_gwh']:.2f} GWh/year",
                "",
                "Selected stages:",
            ]

            for _, row in data.iterrows():
                if pd.isna(row.get("previous_annual_ssr_percent", np.nan)):
                    change = "base case"
                else:
                    change = (
                        f"SSR change {row['change_ssr_percentage_points']:+.2f} percent, "
                        f"SCR change {row['change_scr_percentage_points']:+.2f} percent, "
                        f"import reduction {row['import_reduction_gwh']:+.2f} GWh/year, "
                        f"surplus reduction {row['surplus_reduction_gwh']:+.2f} GWh/year"
                    )

                lines += [
                    f"  {row['scenario_stage']}",
                    f"    selected: {self.stage_details_for_report(row)}",
                    f"    PV generation: {row['annual_pv_gwh']:.2f} GWh/year",
                    f"    SSR: {row['annual_ssr_percent']:.2f}%, SCR: {row['annual_scr_percent']:.2f}%",
                    f"    import: {row['annual_import_gwh']:.2f} GWh/year, surplus: {row['annual_surplus_gwh']:.2f} GWh/year",
                    f"    {change}",
                ]

        (self.output_dir / "report.txt").write_text("\n".join(lines), encoding="utf-8")


# Function to create output folders
def create_output_dirs():
    if OUTPUT_DIR.exists() and OVERWRITE_OUTPUT:
        shutil.rmtree(OUTPUT_DIR)
    folders = [
        f"{CSV_DIR}/all_scenarios",
        f"{CSV_DIR}/by_roof_variant",
        f"{CSV_DIR}/selected_results",
        PLOTS_DIR,
        f"{PLOTS_DIR}/monthly_load_vs_pv_by_stage",
        f"{PLOTS_DIR}/annual_ssr_by_stage",
        f"{PLOTS_DIR}/annual_scr_by_stage",
        f"{PLOTS_DIR}/monthly_ssr_by_stage",
        f"{PLOTS_DIR}/monthly_scr_by_stage",
        f"{PLOTS_DIR}/monthly_import_by_stage",
        f"{PLOTS_DIR}/monthly_surplus_by_stage",
        f"{PLOTS_DIR}/seasonal_peak_days",
    ]
    for folder in folders:
        (OUTPUT_DIR / folder).mkdir(parents=True, exist_ok=True)


# Function called when the script is run
def main():
    create_output_dirs()
    sim = ThesisSimulation(DATA_DIR, OUTPUT_DIR)
    print(f"Data folder: {DATA_DIR}")
    print(f"Output folder: {OUTPUT_DIR}")
    annual, _ = sim.run()
    print(f"Done. Scenarios calculated: {len(annual)}")
    print(f"Report: {OUTPUT_DIR / 'report.txt'}")


if __name__ == "__main__":
    main()
