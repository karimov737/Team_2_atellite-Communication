# Team 2, P2: Satellite backhaul for rural mobile coverage in Karakalpakstan

Compares a GEO HTS Ka-band link and a LEO Ku-band link for a rural 4G site in Muynak.

Team: Behruz Boboqulov, Bobirjon Karimov, Sobirjon Ortikov

## Run

    pip install -r requirements.txt
    python p2_link_budget.py
    python p2_make_slides.py

`p2_link_budget.py` calculates geometry, delay, link budgets, capacity and cost, and writes tables and figures to `p2_outputs/`. `p2_make_slides.py` builds the presentation from those files.

Interference and gateway-link noise are not modelled. Satellite EIRP, satellite G/T and GEO prices are assumptions.
