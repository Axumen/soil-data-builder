#!/usr/bin/env python3
"""Quick sanity checks for soil_investigation.db (Excel-only build)."""
import os
import sqlite3

try:
    import build_database as bd
    DB = os.path.join(bd.default_out_dir(), bd.OUT_DB)
except Exception:
    DB = "soil_investigation.db"
if not os.path.exists(DB):
    DB = "soil_investigation.db"
if not os.path.exists(DB):
    raise SystemExit("No soil_investigation.db found - the .db files are only written "
                     "with 'Also write .db files' ticked (or --cli --db).")

c = sqlite3.connect(DB)
print("database:", DB)


def fmt(v):
    if v is None:
        return "-"
    if isinstance(v, (int, float)):
        return "%.2f" % v
    return str(v)


print("=== counts ===")
for t in ("boreholes", "samples", "index_properties"):
    print("  %-16s %d" % (t, c.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]))

print("\n=== samples (depth order) ===")
for row in c.execute(
    """SELECT borehole_id, sample_code, sample_type, sample_number,
              depth_from_m, depth_to_m
       FROM samples ORDER BY depth_from_m, depth_to_m, sample_number"""
):
    print("  %-6s %-6s %-3s #%-3d %6.2f-%6.2f" % row)

print("\n=== index properties (depth order) ===")
for row in c.execute(
    """SELECT s.sample_code, ip.nmc_pct, ip.ll, ip.pl, ip.pi,
              ip.gravel_pct, ip.sand_pct, ip.fines_pct, ip.d10_mm, ip.d50_mm,
              ip.main_classification
       FROM index_properties ip JOIN samples s ON s.sample_id = ip.sample_id
       ORDER BY s.depth_from_m, s.depth_to_m, s.sample_number"""
):
    (code, nmc, ll, pl, pi, gr, sd, fn, d10, d50, mc) = row
    print("  %-6s nmc=%s ll=%s pl=%s pi=%s | gr=%s sd=%s fn=%s d10=%s d50=%s | %s"
          % (code, fmt(nmc), fmt(ll), fmt(pl), fmt(pi),
             fmt(gr), fmt(sd), fmt(fn), fmt(d10), fmt(d50), mc or "-"))

print("\n=== PI check (LL - PL) ===")
for row in c.execute(
    """SELECT sample_code, ll, pl, pi
       FROM index_properties JOIN samples USING (sample_id)
       WHERE typeof(ll) IN ('integer','real') AND typeof(pl) IN ('integer','real')"""
):
    code, ll, pl, pi = row
    flag = "OK" if abs((ll - pl) - pi) < 0.011 else "MISMATCH"
    print("  %-6s ll-pl=%.2f pi=%.2f  %s" % (code, ll - pl, pi, flag))

c.close()
