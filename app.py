from fastapi import FastAPI, HTTPException
from pydantic import BaseModel, Field
from typing import Any, Dict, Literal, List, Optional
import re

app = FastAPI(title="Plastic Waste to Footwears - Bubble + Excel Logic API")
Mode = Literal["annual", "project"]


# ---------------------------
# Helpers
# ---------------------------
def num(x: Any, default: float = 0.0) -> float:
    """Coerce Bubble inputs to float safely (Excel blank -> 0)."""
    if x is None:
        return float(default)
    if isinstance(x, (int, float)):
        return float(x)
    try:
        s = str(x).strip()
        if s == "":
            return float(default)
        return float(s)
    except Exception:
        return float(default)


def stext(x: Any) -> str:
    return "" if x is None else str(x).strip()


def norm(s: Any) -> str:
    s = stext(s).lower()
    s = re.sub(r"\s+", " ", s).strip()
    return s


def pick(inputs: Dict[str, Any], *keys: str) -> Any:
    """Pick the first existing, non-empty key value (top-level)."""
    for k in keys:
        if k in inputs and inputs[k] is not None and str(inputs[k]).strip() != "":
            return inputs[k]
    return None


def deep_get(d: Any, path: List[str]) -> Any:
    """Safe nested get: deep_get(inputs, ['energy','diesel_litres'])."""
    cur = d
    for p in path:
        if not isinstance(cur, dict) or p not in cur:
            return None
        cur = cur[p]
    return cur


# ---------------------------
# Constants (Excel-parity)
# ---------------------------
VEHICLES = {
    "Heavy-duty truck": {"ef_kg_per_vehicle_km": 0.8799315247244213, "capacity_tonnes": 16.0},
    "Medium-duty truck": {"ef_kg_per_vehicle_km": 0.6, "capacity_tonnes": 7.5},
    "Light-duty Truck": {"ef_kg_per_vehicle_km": 0.29397703406365344, "capacity_tonnes": 3.5},
    "Tractor ": {"ef_kg_per_vehicle_km": 0.6, "capacity_tonnes": 4.5},
    "Van (motorised)": {"ef_kg_per_vehicle_km": 0.277, "capacity_tonnes": 1.7},
    "Non-motorised vehicle": {"ef_kg_per_vehicle_km": 0.0, "capacity_tonnes": 0.6},
}

# Bubble dropdown text tolerance
_VEHICLE_KEY_BY_NORM: Dict[str, str] = {norm(k): k for k in VEHICLES.keys()}
_VEHICLE_ALIASES = {
    "light-duty truck": "Light-duty Truck",
    "light duty truck": "Light-duty Truck",
    "medium-duty truck": "Medium-duty truck",
    "medium duty truck": "Medium-duty truck",
    "heavy-duty truck": "Heavy-duty truck",
    "heavy duty truck": "Heavy-duty truck",
    "tractor": "Tractor ",
    "motorised vehicle (van)": "Van (motorised)",
    "motorized vehicle (van)": "Van (motorised)",
    "van": "Van (motorised)",
    "non-motorised vehicle": "Non-motorised vehicle",
    "non-motorized vehicle": "Non-motorised vehicle",
}
for a, canon in _VEHICLE_ALIASES.items():
    _VEHICLE_KEY_BY_NORM[norm(a)] = canon


def vlookup_vehicle(vehicle_type: str, table: Dict[str, Dict[str, float]]) -> Dict[str, float]:
    raw = stext(vehicle_type)
    if raw == "":
        raise HTTPException(status_code=400, detail="vehicle_type is required")
    k_norm = norm(raw)
    canon = _VEHICLE_KEY_BY_NORM.get(k_norm)
    if canon is None or canon not in table:
        raise HTTPException(
            status_code=400,
            detail=f"Unknown vehicle_type '{raw}'. Allowed: {sorted(table.keys())}",
        )
    return table[canon]


A_D29_ELECTRICITY_FACTOR = 0.991 * 0.001
A_D32_DIESEL_FACTOR = 0.272643533 * 0.001
A_D33_KEROSENE_FACTOR = 0.257459992 * 0.001
A_D34_NATGAS_FACTOR = 0.181235882 * 0.001
A_D35_SOLAR_FACTOR = 0.0 * 0.001
A_D36_STEAM_FACTOR = 0.19 * 0.001
A_D37_WOOD_FACTOR = 0.324334801 * 0.001

A_D10_VIRGIN1 = 1.52 / 0.907185
A_D11_VIRGIN2 = 1.8 / 0.907185
A_D14_VIRGIN_OTHER = 2.92

WATER_EMISSIONS_FACTOR = 0.00000177

P_D28_ELECTRICITY_FACTOR = A_D29_ELECTRICITY_FACTOR
P_D31_DIESEL_FACTOR = A_D32_DIESEL_FACTOR
P_D32_KEROSENE_FACTOR = A_D33_KEROSENE_FACTOR
P_D33_NATGAS_FACTOR = A_D34_NATGAS_FACTOR
P_D34_SOLAR_FACTOR = A_D35_SOLAR_FACTOR
P_D35_STEAM_FACTOR = A_D36_STEAM_FACTOR
P_D36_WOOD_FACTOR = A_D37_WOOD_FACTOR

P_D10_VIRGIN1 = A_D10_VIRGIN1
P_D11_VIRGIN2 = A_D11_VIRGIN2
P_D14_VIRGIN3 = 0.407
P_D15_VIRGIN4 = 2.92

# Default product weights (grams/pair) because UI does not collect weights
DEFAULT_CLOG_G = 151.0
DEFAULT_FLIPFLOP_G = 184.0
DEFAULT_SANDAL_G = 200.0


# ---------------------------
# Input normalization (supports NEW structured + OLD flat)
# ---------------------------
def bubble_total_waste_tonnes(inputs: Dict[str, Any]) -> float:
    """
    NEW: inputs['waste'] = [{category, quantity_tonnes}, ...]
    OLD: waste_1_tonnes..waste_7_tonnes
    Excel uses the SUM; categories don't affect the sum.
    """
    total = 0.0
    waste_arr = inputs.get("waste")
    if isinstance(waste_arr, list):
        for item in waste_arr:
            if isinstance(item, dict):
                total += num(item.get("quantity_tonnes"))
        return total

    for i in range(1, 8):
        total += num(pick(inputs, f"waste_{i}_tonnes", f"waste{i}_tonnes", f"waste_{i}"))
    return total


def bubble_products_to_streams(inputs: Dict[str, Any]) -> Dict[str, float]:
    """
    NEW: inputs['products'] = [{category, quantity_units}, ...]
    OLD: Product_1..5 + Product_1_qty..5_qty
    UI dropdown: Clog, Flip-flops, Slippers, Shoes, Sandals
    Workbook parity currently uses: clog->crocs, flip-flops->hawaii, sandals->sandals.
    Slippers/Shoes accepted but ignored unless you later add weights + formulas.
    """
    crocs_pairs = num(inputs.get("crocs_pairs"))
    hawaii_pairs = num(inputs.get("hawaii_pairs"))
    sandals_pairs = num(inputs.get("sandals_pairs"))
    explicit_any = (crocs_pairs or hawaii_pairs or sandals_pairs)

    def add_product(pname: Any, qty: Any):
        nonlocal crocs_pairs, hawaii_pairs, sandals_pairs
        p = norm(pname)
        q = num(qty)
        if q == 0 or p == "" or p == "select option":
            return
        if "clog" in p:
            crocs_pairs += q
        elif "flip" in p or "flop" in p:
            hawaii_pairs += q
        elif "sandal" in p:
            sandals_pairs += q

    if not explicit_any:
        prod_arr = inputs.get("products")
        if isinstance(prod_arr, list):
            for item in prod_arr:
                if isinstance(item, dict):
                    add_product(item.get("category"), item.get("quantity_units"))
        else:
            for i in range(1, 6):
                pname = pick(inputs, f"Product_{i}", f"product_{i}", f"product{i}")
                qty = pick(
                    inputs,
                    f"Product_{i}_qty",
                    f"product_{i}_qty",
                    f"product{i}_qty",
                    f"Product_{i}_quantity",
                    f"product_{i}_quantity",
                    f"product{i}_quantity",
                )
                add_product(pname, qty)

    return {
        "crocs_pairs": crocs_pairs,
        "hawaii_pairs": hawaii_pairs,
        "sandals_pairs": sandals_pairs,
    }


def other_energy_enabled(inputs: Dict[str, Any]) -> bool:
    """
    NEW: energy.other_energy_used
    OLD: other_energy_sources
    """
    v = pick(inputs, "other_energy_sources", "other_energy", "other_energy_yes_no", "Other_energy_sources")
    if v is None:
        v = deep_get(inputs, ["energy", "other_energy_used"])
    s = norm(v)
    if s in ("yes", "y", "true", "1"):
        return True
    if s in ("no", "n", "false", "0", "", "select option"):
        return False
    raise HTTPException(status_code=400, detail="other_energy_sources must be Yes/No")


def energy_value(inputs: Dict[str, Any], key: str, *aliases: str) -> Any:
    v = pick(inputs, key, *aliases)
    if v is not None:
        return v
    return deep_get(inputs, ["energy", key])


def transport_value(inputs: Dict[str, Any], section: str, key: str, *flat_aliases: str) -> Any:
    v = pick(inputs, *flat_aliases)
    if v is not None:
        return v
    return deep_get(inputs, ["transportation", section, key])


# ---------------------------
# Annual / Project calculations (Excel-parity core)
# ---------------------------
def calculate_annual(inputs: Dict[str, Any]) -> Dict[str, float]:
    F19_total_waste = bubble_total_waste_tonnes(inputs)

    streams = bubble_products_to_streams(inputs)
    F22_pairs = streams["crocs_pairs"]
    F23_pairs = streams["hawaii_pairs"]
    F26_pairs = streams["sandals_pairs"]

    H22_g = num(pick(inputs, "crocs_weight_g_per_pair"), DEFAULT_CLOG_G)
    H23_g = num(pick(inputs, "hawaii_weight_g_per_pair"), DEFAULT_FLIPFLOP_G)
    H26_g = num(pick(inputs, "sandals_weight_g_per_pair"), DEFAULT_SANDAL_G)

    # Optional (kept for backwards compat)
    F24_pairs = num(inputs.get("slippers_pairs"))
    H24_g = num(inputs.get("slippers_weight_g_per_pair"))
    F25_pairs = num(inputs.get("shoes_pairs"))
    H25_g = num(inputs.get("shoes_weight_g_per_pair"))

    J22 = (F22_pairs * H22_g) / 1_000_000.0
    J23 = (F23_pairs * H23_g) / 1_000_000.0
    J26 = (F26_pairs * H26_g) / 1_000_000.0

    F27_total_products = (
        (F22_pairs * H22_g)
        + (F23_pairs * H23_g)
        + (F26_pairs * H26_g)
        + (F24_pairs * H24_g)
        + (F25_pairs * H25_g)
    ) / 1_000_000.0

    F32_startup_water_l = num(pick(inputs, "startup_water_litres", "water_used_litres", "water_litres"))
    if F32_startup_water_l == 0.0:
        F32_startup_water_l = num(inputs.get("water_usage_litres"))

    E44_electricity_kwh = num(pick(inputs, "electricity_kwh", "electricity"))
    if E44_electricity_kwh == 0.0:
        E44_electricity_kwh = num(energy_value(inputs, "electricity_kwh"))

    use_other = other_energy_enabled(inputs)
    G48_diesel_l = num(energy_value(inputs, "diesel_litres", "diesel"), 0.0) if use_other else 0.0
    G49_kerosene_l = num(energy_value(inputs, "kerosene_litres", "kerosene"), 0.0) if use_other else 0.0
    G50_natgas_scm = num(energy_value(inputs, "natural_gas_scm", "natural_gas"), 0.0) if use_other else 0.0
    G51_solar_kwh = num(energy_value(inputs, "solar_kwh", "solar"), 0.0) if use_other else 0.0
    G52_steam_kg = num(energy_value(inputs, "steam_kg", "steam"), 0.0) if use_other else 0.0
    G53_wood_kg = num(energy_value(inputs, "wood_kg", "wood"), 0.0) if use_other else 0.0

    H48 = G48_diesel_l * 3.0
    H49 = G49_kerosene_l * 6.0
    H50 = G50_natgas_scm * 6.0
    H52 = G52_steam_kg * 0.33
    H53 = G53_wood_kg * 5.0

    E59_landfill_km = num(transport_value(inputs, "landfill", "distance_km", "distance_to_landfill_km"))
    E60_landfill_vehicle = stext(
        transport_value(inputs, "landfill", "vehicle_type", "vehicle_to_landfill_type")
        or "Light-duty Truck"
    )

    E63_collect_to_facility_km = num(
        transport_value(inputs, "collection_to_facility", "distance_km", "distance_collection_to_facility_km")
    )
    E64_collect_vehicle = stext(
        transport_value(inputs, "collection_to_facility", "vehicle_type", "vehicle_collection_to_facility_type")
        or "Light-duty Truck"
    )

    E67_facility_to_clients_km = num(
        transport_value(inputs, "facility_to_clients", "distance_km", "distance_facility_to_clients_km")
    )
    E68_clients_vehicle = stext(
        transport_value(inputs, "facility_to_clients", "vehicle_type", "vehicle_facility_to_clients_type")
        or "Medium-duty truck"
    )

    v_landfill = vlookup_vehicle(E60_landfill_vehicle, VEHICLES)
    v_collect = vlookup_vehicle(E64_collect_vehicle, VEHICLES)
    v_clients = vlookup_vehicle(E68_clients_vehicle, VEHICLES)

    E62_trips_landfill = (F19_total_waste / v_landfill["capacity_tonnes"]) if v_landfill["capacity_tonnes"] else 0.0
    E66_trips_collect = (F19_total_waste / v_collect["capacity_tonnes"]) if v_collect["capacity_tonnes"] else 0.0
    E70_trips_clients = (F27_total_products / v_clients["capacity_tonnes"]) if v_clients["capacity_tonnes"] else 0.0

    G98 = (v_landfill["ef_kg_per_vehicle_km"] * E62_trips_landfill * E59_landfill_km) / 1000.0

    G101 = (0.5 * J22 * A_D10_VIRGIN1) + (0.5 * J22 * A_D11_VIRGIN2)
    G102 = J23 * A_D14_VIRGIN_OTHER
    G103 = (0.5 * J26 * A_D10_VIRGIN1) + (0.5 * J26 * A_D11_VIRGIN2)
    G100 = G101 + G102 + G103

    F35 = J22 * 235_377.78
    F36 = J23 * 46_432_989.13
    F37 = J26 * 235_377.78
    G38_baseline_water_l = (F35 * J22) + (F36 * J23) + (F37 * J26)

    G105 = WATER_EMISSIONS_FACTOR * (G38_baseline_water_l - F32_startup_water_l)
    G134 = G98 + G100 + G105

    G109 = E44_electricity_kwh * A_D29_ELECTRICITY_FACTOR
    G112 = H48 * A_D32_DIESEL_FACTOR
    G113 = H49 * A_D33_KEROSENE_FACTOR
    G114 = H50 * A_D34_NATGAS_FACTOR
    G115 = G51_solar_kwh * A_D35_SOLAR_FACTOR
    G116 = H52 * A_D36_STEAM_FACTOR
    G117 = H53 * A_D37_WOOD_FACTOR
    G108 = G109 + (G112 + G113 + G114 + G115 + G116 + G117)

    G119 = (v_collect["ef_kg_per_vehicle_km"] * E66_trips_collect * E63_collect_to_facility_km) / 1000.0
    G120 = (v_clients["ef_kg_per_vehicle_km"] * E70_trips_clients * E67_facility_to_clients_km) / 1000.0
    G121 = WATER_EMISSIONS_FACTOR * F32_startup_water_l

    G135 = G108 + G119 + G120 + G121
    G136 = (G134 - G135)

    G127 = F35 * ((F22_pairs * H22_g) / 1_000_000.0)
    G128 = F36 * ((F23_pairs * H23_g) / 1_000_000.0)
    G129 = F37 * ((F26_pairs * H26_g) / 1_000_000.0)
    G126 = G127 + G128 + G129
    G138 = G126 - F32_startup_water_l

    return {
        "net_ghg_reduction_tco2e": abs(G136),
        "total_waste_managed_tonnes": F19_total_waste,
        "water_savings_million_litres": G138 / 1_000_000.0,
    }


def calculate_project(inputs: Dict[str, Any]) -> Dict[str, float]:
    F18_total_waste = bubble_total_waste_tonnes(inputs)

    streams = bubble_products_to_streams(inputs)
    F21_pairs = streams["crocs_pairs"]
    F22_pairs = streams["hawaii_pairs"]
    F23_pairs = streams["sandals_pairs"]

    H21_g = num(pick(inputs, "crocs_weight_g_per_pair"), DEFAULT_CLOG_G)
    H22_g = num(pick(inputs, "hawaii_weight_g_per_pair"), DEFAULT_FLIPFLOP_G)
    H23_g = num(pick(inputs, "sandals_weight_g_per_pair"), DEFAULT_SANDAL_G)

    J21 = (F21_pairs * H21_g) / 1_000_000.0
    J22 = (F22_pairs * H22_g) / 1_000_000.0
    J23 = (F23_pairs * H23_g) / 1_000_000.0

    F29_water_l = num(pick(inputs, "water_used_litres", "startup_water_litres", "water_litres"))
    if F29_water_l == 0.0:
        F29_water_l = num(inputs.get("water_usage_litres"))

    E41_kwh = num(pick(inputs, "electricity_kwh", "electricity"))
    if E41_kwh == 0.0:
        E41_kwh = num(energy_value(inputs, "electricity_kwh"))

    use_other = other_energy_enabled(inputs)
    G45 = num(energy_value(inputs, "diesel_litres", "diesel"), 0.0) if use_other else 0.0
    G46 = num(energy_value(inputs, "kerosene_litres", "kerosene"), 0.0) if use_other else 0.0
    G47 = num(energy_value(inputs, "natural_gas_scm", "natural_gas"), 0.0) if use_other else 0.0
    G48 = num(energy_value(inputs, "solar_kwh", "solar"), 0.0) if use_other else 0.0
    G49 = num(energy_value(inputs, "steam_kg", "steam"), 0.0) if use_other else 0.0
    G50 = num(energy_value(inputs, "wood_kg", "wood"), 0.0) if use_other else 0.0

    H45 = G45 * 3.0
    H46 = G46 * 6.0
    H47 = G47 * 6.0
    H48 = G48
    H49 = G49 * 0.33
    H50 = G50

    E56_landfill_km = num(transport_value(inputs, "landfill", "distance_km", "distance_to_landfill_km"))
    E57_landfill_vehicle = stext(
        transport_value(inputs, "landfill", "vehicle_type", "vehicle_to_landfill_type")
        or "Light-duty Truck"
    )

    E60_collect_km = num(transport_value(inputs, "collection_to_facility", "distance_km", "distance_collection_to_facility_km"))
    E61_collect_vehicle = stext(
        transport_value(inputs, "collection_to_facility", "vehicle_type", "vehicle_collection_to_facility_type")
        or "Light-duty Truck"
    )

    E64_clients_km = num(transport_value(inputs, "facility_to_clients", "distance_km", "distance_facility_to_clients_km"))
    E65_clients_vehicle = stext(
        transport_value(inputs, "facility_to_clients", "vehicle_type", "vehicle_facility_to_clients_type")
        or "Light-duty Truck"
    )

    F32 = num(pick(inputs, "baseline_water_factor_crocs"), 235_377.78)
    F33 = num(pick(inputs, "baseline_water_factor_hawaii"), 17_087_340.0)
    F34 = num(pick(inputs, "baseline_water_factor_sandals"), 235_377.78)

    v_landfill = vlookup_vehicle(E57_landfill_vehicle, VEHICLES)
    v_collect = vlookup_vehicle(E61_collect_vehicle, VEHICLES)
    v_clients = vlookup_vehicle(E65_clients_vehicle, VEHICLES)

    E59_trips_landfill = (F18_total_waste / v_landfill["capacity_tonnes"]) if v_landfill["capacity_tonnes"] else 0.0
    E63_trips_collect = (F18_total_waste / v_collect["capacity_tonnes"]) if v_collect["capacity_tonnes"] else 0.0
    E67_trips_clients = (E64_clients_km / v_clients["capacity_tonnes"]) if v_clients["capacity_tonnes"] else 0.0

    G94 = (v_landfill["ef_kg_per_vehicle_km"] * E59_trips_landfill * E56_landfill_km) / 1000.0
    G129 = G94

    G98 = (0.5 * J21 * P_D10_VIRGIN1) + (0.5 * J21 * P_D11_VIRGIN2)
    G99 = (0.5 * J22 * P_D14_VIRGIN3) + (0.5 * J22 * P_D15_VIRGIN4)
    G100 = (0.5 * J23 * P_D10_VIRGIN1) + (0.5 * J23 * P_D11_VIRGIN2)
    G97 = G98 + G99 + G100

    G102 = WATER_EMISSIONS_FACTOR * F29_water_l
    G131 = G97 + G102

    G106 = E41_kwh * P_D28_ELECTRICITY_FACTOR
    G109 = H45 * P_D31_DIESEL_FACTOR
    G110 = H46 * P_D32_KEROSENE_FACTOR
    G111 = H47 * P_D33_NATGAS_FACTOR
    G112 = H48 * P_D34_SOLAR_FACTOR
    G113 = H49 * P_D35_STEAM_FACTOR
    G114 = H50 * P_D36_WOOD_FACTOR
    G105 = G106 + (G109 + G110 + G111 + G112 + G113 + G114)

    G116 = (v_collect["ef_kg_per_vehicle_km"] * E63_trips_collect * E60_collect_km) / 1000.0
    G117 = (v_clients["ef_kg_per_vehicle_km"] * E67_trips_clients * E64_clients_km) / 1000.0
    G130 = G105 + G116 + G117

    G132 = (G129 - G130) + G131

    G121 = (F32 * J21) + (F33 * J22) + (F34 * J23)
    G134 = G121 - F29_water_l

    return {
        "net_ghg_reduction_tco2e": abs(G132),
        "total_waste_managed_tonnes": F18_total_waste,
        "water_savings_million_litres": G134 / 1_000_000.0,
    }


# ---------------------------
# API schema
# ---------------------------
class CalcRequest(BaseModel):
    mode: Mode = Field(description="annual or project")
    inputs: Dict[str, Any] = Field(description="All inputs coming from Bubble (flat OR structured)")


@app.post("/calculate")
def calculate(req: CalcRequest):
    if req.mode == "annual":
        return calculate_annual(req.inputs)
    if req.mode == "project":
        return calculate_project(req.inputs)
    raise HTTPException(status_code=400, detail="mode must be 'annual' or 'project'")


if __name__ == "__main__":
    import os
    import uvicorn

    port = int(os.environ.get("PORT", 8000))
    uvicorn.run("app:app", host="0.0.0.0", port=port)
