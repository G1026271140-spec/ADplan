#!/usr/bin/env python3
from planned_analysis_addon_core import addon_configs, run


if __name__ == "__main__":
    raise SystemExit(run(addon_configs()["competitor_brand_product_analysis"]))
