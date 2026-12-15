import os

TEXT = """One-cell reconciliation (Sheets/Excel 365)
Paste in G2 (G1:J1: ID|Bank|Ledger|Diff)
=IFERROR(LET(ids,SORT(UNIQUE(VSTACK(A2:A5,D2:D5))),b,MAP(ids,LAMBDA(id,SUMIF(A2:A5,id,B2:B5))),l,MAP(ids,LAMBDA(id,SUMIF(D2:D5,id,E2:E5))),FILTER(HSTACK(ids,b,l,b-l),b<>l)),"All match")
Bank A:B | Ledger D:E -> result G:J
P1 100 | P1 100 | P2 50 45 5
P2 50  | P2 45  | P4 20 0 20
P3 75  | P3 75  | P5 0 30 -30
P4 20  | P5 30  |
Matches vanish; missing = 0; duplicates summed.

When to use: month-end bank-vs-ledger/orders-vs-payments — stretch all 4 ranges (A2:A5000) and only exceptions spill; no XLOOKUP drag-down, filtering, or hunting missing IDs both ways.
Error checklist:
• Equal-length A/B, D/E; no headers; blank-ID amounts = a row.
• "001" text ≠ 1, trailing spaces break IDs (TRIM); "$50" text ignored by SUMIF → 0 — use numeric amounts.
• Clear below/right of G2 or #SPILL!/#REF!; old Excel lacks VSTACK/MAP. Round to cents vs ghost diffs; ;-locales swap commas for ; outside quotes."""


def main():
    os.makedirs("/output", exist_ok=True)
    with open("/output/entry.txt", "w", encoding="utf-8") as f:
        f.write(TEXT)


if __name__ == "__main__":
    main()
