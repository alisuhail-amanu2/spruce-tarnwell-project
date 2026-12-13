# Tarnwell catalogue run - 2026-12-12

Output: `Tarnwell_heat_pump_data.xlsx`

**12 entries written, 3 held back, 2 source conflict(s), 5 warning(s).**

## Written

- Tarnwell Fell 4kW - TWM-04-R290 - MCS HP9031/01 - capacity incl. defrost
- Tarnwell Fell 6kW - TWM-06-R290 - MCS HP9031/02 - capacity incl. defrost
- Tarnwell Fell 8kW - TWM-08-R290 - MCS HP9031/03 - capacity incl. defrost
- Tarnwell Fell 10kW - TWM-10-R290 - MCS HP9031/04 - capacity incl. defrost
- Tarnwell Fell 12kW - TWM-12-R290 - MCS HP9031/05 - capacity incl. defrost
- Tarnwell Fell Classic 5kW - TWC-05-R32 - MCS HP9031/11 - capacity excl. defrost
- Tarnwell Fell Classic 7kW - TWC-07-R32 - MCS HP9031/12 - capacity excl. defrost
- Tarnwell Fell Classic 9kW - TWC-09-R32 - MCS HP9031/13 - capacity excl. defrost
- Tarnwell Fell Split 6kW + TWS-I-CY - TWS-O06-R32 + TWS-I-CY - MCS HP9031/16 - capacity incl. defrost
- Tarnwell Fell Split 6kW + TWS-I-WM - TWS-O06-R32 + TWS-I-WM - MCS HP9031/15 - capacity incl. defrost
- Tarnwell Fell Split 8kW + TWS-I-CY - TWS-O08-R32 + TWS-I-CY - MCS HP9031/18 - capacity incl. defrost
- Tarnwell Fell Split 8kW + TWS-I-WM - TWS-O08-R32 + TWS-I-WM - MCS HP9031/17 - capacity incl. defrost

## Held back (not in the template)

- **Fell Classic 11 (TWC-11-R32)**: No MCS certificate in the export (rule 2)
- **Fell 12 T (TWM-12T-R290)**: No capacity table in the pack (rule 3)
- **Fell 14 (TWM-14-R290)**: MCS SCOPs missing or not valid (HP9031/06: 55°C='34'). Not corrected: MCS must fix the certificate (rules 1, 2, 6)

## Conflicts between sources

- Fell 12 T (TWM-12T-R290) / weight_kg: 120 (tarnwell_product_specs.csv line 7) vs 122 (tarnwell_product_specs.csv line 14) -> used neither - duplicate specs rows disagree
- Fell 10 (TWM-10-R290) / sound_power_db: specs CSV: 60 (tarnwell_product_specs.csv line 5) vs PDF: 62 (TW-DS-FELL-0810-UK_0325.pdf p1) -> used pdf: 62

## Warnings - need a person

- tarnwell_product_specs.csv line 14: TWM-12T-R290 appears again in the specs CSV (first at tarnwell_product_specs.csv line 7)
- 8 extraction file(s) not yet signed off by a person (checked_by empty): FellClassic_TD_0924.pdf, TW-DS-FELL-0406-UK_0325.pdf, TW-DS-FELL-0810-UK_0325.pdf, TW-DS-FELL-1214-UK_0325.pdf, TW-IM-FELL-UK_issue4.pdf, TW-PI-SPLIT-CY-02.pdf, TW-PI-SPLIT-OUT-02.pdf, TW-PI-SPLIT-WM-02.pdf
- MCS line 859 (HP9031/11): model number 'Fell Classic 5' and product name 'TWC05R32' look swapped in the export; matched on the product name column
- MCS line 1814 (HP9031/12): model number 'Fell Classic 7' and product name 'TWC07R32' look swapped in the export; matched on the product name column
- MCS certificate HP9031/07 ('Fell 16', 'TWM16R290', line 205) matches no product in the specs CSV or PDFs, so it can't be entered

## Notes

- tarnwell_product_specs.csv line 3: model number 'twm-06-r290' tidied to 'TWM-06-R290'
- tarnwell_product_specs.csv line 4: model number 'TWM-08 R290' tidied to 'TWM-08-R290'
- tarnwell_product_specs.csv line 13: model number 'tws-o06-r32' tidied to 'TWS-O06-R32'
- TW-DS-FELL-0810-UK_0523.pdf (rev 2) ignored: superseded by TW-DS-FELL-0810-UK_0325.pdf (rev 3)
- MCS export: 15 row(s) with manufacturer containing 'tarnwell'
- 'Tarnwell Fell Split 6kW' fits 2 entries; made unique as ['Tarnwell Fell Split 6kW + TWS-I-CY', 'Tarnwell Fell Split 6kW + TWS-I-WM']
- 'Tarnwell Fell Split 8kW' fits 2 entries; made unique as ['Tarnwell Fell Split 8kW + TWS-I-CY', 'Tarnwell Fell Split 8kW + TWS-I-WM']
- Output re-opened and checked: 12 entries; names identical on all tabs; 20 capacity rows each; every SCOP equals the MCS export
