#!/usr/bin/env python3
"""
CA Surgical Providers - Query CLI

Quick ways to pull surgeons from the SQLite DB.

Usage:
    python3 query_surgeons.py --city "Los Angeles"
    python3 query_surgeons.py --city "San Diego" --specialty "General Surgery"
    python3 query_surgeons.py --name "Horgan"
    python3 query_surgeons.py --tier "Tier 1 - Priority"
    python3 query_surgeons.py --has-email --bari-min 5
    python3 query_surgeons.py --zip 90210
    python3 query_surgeons.py --export results.xlsx --tier "Tier 1 - Priority"
    python3 query_surgeons.py --stats
"""
import sqlite3, argparse, json, csv, sys, os
from pathlib import Path

DB = str(Path(__file__).parent / "surgeons.db")

def connect():
    if not os.path.exists(DB):
        print(f"DB not found at {DB}", file=sys.stderr); sys.exit(1)
    c = sqlite3.connect(DB)
    c.row_factory = sqlite3.Row
    return c

def build_query(args):
    where, params = [], []
    if args.state:
        where.append("UPPER(p.state) = ?")
        params.append(args.state.upper())
    if args.city:
        where.append("LOWER(p.city) LIKE ?")
        params.append(f"%{args.city.lower()}%")
    if args.zip:
        where.append("p.zip = ?")
        params.append(args.zip)
    if args.name:
        where.append("(LOWER(p.last_name) LIKE ? OR LOWER(p.first_name) LIKE ?)")
        params.extend([f"%{args.name.lower()}%", f"%{args.name.lower()}%"])
    if args.specialty:
        where.append("LOWER(p.primary_taxonomy_label) LIKE ?")
        params.append(f"%{args.specialty.lower()}%")
    if args.tier:
        where.append("s.tier = ?")
        params.append(args.tier)
    if args.has_email:
        where.append("EXISTS (SELECT 1 FROM emails WHERE emails.npi = p.npi)")
    if args.has_own_email:
        where.append("EXISTS (SELECT 1 FROM emails WHERE emails.npi = p.npi AND emails.source = 'own')")
    if args.bari_min is not None:
        where.append("pub.bari_foregut_count >= ?")
        params.append(args.bari_min)
    if args.pubs_min is not None:
        where.append("pub.pubmed_total >= ?")
        params.append(args.pubs_min)
    if args.pay_min is not None:
        where.append("pay.op_total_usd >= ?")
        params.append(args.pay_min)
    if args.credential:
        where.append("LOWER(p.credential) LIKE ?")
        params.append(f"%{args.credential.lower()}%")
    where_clause = "WHERE " + " AND ".join(where) if where else ""
    order = args.order_by or "s.kol_score DESC NULLS LAST"
    limit = f"LIMIT {args.limit}" if args.limit else ""
    sql = f"""
SELECT p.npi, p.last_name, p.first_name, p.credential, p.sex,
       p.city, p.zip, p.phone, p.address_line1,
       p.primary_taxonomy_label AS specialty,
       COALESCE(pub.pubmed_total, 0) AS pub_total,
       COALESCE(pub.bari_foregut_count, 0) AS bari,
       pub.top_titles,
       COALESCE(pay.op_total_usd, 0) AS payments_usd,
       COALESCE(pay.op_record_count, 0) AS payment_records,
       pay.op_top_mfrs, pay.op_top_products, pay.op_top_natures,
       COALESCE(s.tier, 'Tier 4 - No PubMed') AS tier,
       COALESCE(s.kol_score, 0) AS kol_score,
       (SELECT GROUP_CONCAT(email, ' | ') FROM emails WHERE npi=p.npi AND source='own') AS own_email,
       (SELECT GROUP_CONCAT(email, ' | ') FROM emails WHERE npi=p.npi AND source='coauthor') AS coauthor_email
FROM providers p
LEFT JOIN publications pub ON pub.npi = p.npi
LEFT JOIN payments pay ON pay.npi = p.npi
LEFT JOIN scores s ON s.npi = p.npi
{where_clause}
ORDER BY {order}
{limit}
"""
    return sql, params

def fmt_row(r):
    own = r['own_email'] or ''
    co = (r['coauthor_email'] or '')[:80]
    return (f"  [{r['tier']:18s}] {r['first_name']} {r['last_name']:18s} "
            f"({r['city']}, {r['specialty'][:20]}) "
            f"pubs={r['pub_total']:3d} bari={r['bari']:3d} "
            f"pay=${r['payments_usd']:>9,.0f}  "
            f"{(own[:60] or co)}")

def export_excel(rows, path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    wb = Workbook(); ws = wb.active; ws.title = "Surgeons"
    cols = ['Tier','KOL Score','NPI','Last','First','Credential','Sex','Specialty',
            'City','Zip','Phone','Address',
            'PubMed Total','Bariatric/Foregut Papers','Top Titles',
            'Payments ($)','Payment Records','Top Manufacturers','Top Products','Top Natures',
            'Own Email','Co-Author Email']
    for ci,c in enumerate(cols, 1):
        cell = ws.cell(row=1, column=ci, value=c)
        cell.font = Font(name='Arial', bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', start_color='1F4E78')
    ws.freeze_panes = 'A2'
    for ri, r in enumerate(rows, 2):
        titles = ' | '.join(json.loads(r['top_titles'] or '[]')[:3])[:500]
        mfrs = ' | '.join(json.loads(r['op_top_mfrs'] or '[]')[:3])
        prods = ' | '.join(json.loads(r['op_top_products'] or '[]')[:3])
        natures = ' | '.join(json.loads(r['op_top_natures'] or '[]')[:3])
        vals = [r['tier'], r['kol_score'], r['npi'], r['last_name'], r['first_name'],
                r['credential'], r['sex'], r['specialty'], r['city'], r['zip'], r['phone'], r['address_line1'],
                r['pub_total'], r['bari'], titles,
                r['payments_usd'], r['payment_records'], mfrs, prods, natures,
                r['own_email'] or '', r['coauthor_email'] or '']
        for ci, v in enumerate(vals, 1):
            cell = ws.cell(row=ri, column=ci, value=v)
            cell.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
            if ci == 16: cell.number_format = '"$"#,##0'
    widths = [18,10,12,16,14,10,5,22,16,8,14,30,10,12,50,12,8,28,28,20,30,30]
    for ci, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64+ci) if ci <= 26 else 'A'+chr(64+ci-26)].width = w
    wb.save(path)

def stats_mode(c):
    print("=== Surgical Providers DB ===")
    print(f"providers:            {c.execute('SELECT COUNT(*) FROM providers').fetchone()[0]:>6,}")
    print(f"with publications:    {c.execute('SELECT COUNT(*) FROM publications WHERE pubmed_total > 0').fetchone()[0]:>6,}")
    print(f"with industry pay:    {c.execute('SELECT COUNT(*) FROM payments WHERE op_total_usd > 0').fetchone()[0]:>6,}")
    print(f"with at least 1 email:{c.execute('SELECT COUNT(DISTINCT npi) FROM emails').fetchone()[0]:>6,}")
    own_n = c.execute("SELECT COUNT(DISTINCT npi) FROM emails WHERE source='own'").fetchone()[0]
    print(f"with surgeon-own email:{own_n:>5,}")
    print()
    print("=== By state ===")
    for r in c.execute("""SELECT p.state, COUNT(*) AS total,
                          (SELECT COUNT(DISTINCT npi) FROM emails e JOIN providers p2 ON p2.npi=e.npi WHERE p2.state=p.state) AS with_email
                          FROM providers p GROUP BY p.state ORDER BY total DESC"""):
        print(f"  {r[0]:4s}: {r[1]:>6,} providers   {r[2]:>5,} with email")
    print()
    print("=== By tier ===")
    for r in c.execute("SELECT tier, COUNT(*) FROM scores GROUP BY tier ORDER BY tier"):
        print(f"  {r[0]:25s}: {r[1]:>6,}")
    print()
    print("=== Top 15 KOLs ===")
    for r in c.execute("""SELECT p.first_name, p.last_name, p.city, p.primary_taxonomy_label,
                          s.kol_score, pub.bari_foregut_count, pub.pubmed_total, pay.op_total_usd
                          FROM providers p JOIN scores s ON s.npi=p.npi
                          LEFT JOIN publications pub ON pub.npi=p.npi
                          LEFT JOIN payments pay ON pay.npi=p.npi
                          WHERE s.tier='Tier 1 - Priority'
                          ORDER BY s.kol_score DESC LIMIT 15"""):
        print(f"  {r[0]} {r[1]:18s} ({r[2]:18s}, {r[3][:20]}) score={r[4]:5} bari={r[5] or 0:3} pubs={r[6] or 0:3} pay=${r[7] or 0:>10,.0f}")

def main():
    ap = argparse.ArgumentParser(description="Query surgical providers DB (multi-state)")
    ap.add_argument('--state', help='2-letter state code, e.g. CA, AZ')
    ap.add_argument('--city')
    ap.add_argument('--zip')
    ap.add_argument('--name', help='match in last OR first name')
    ap.add_argument('--specialty', help='partial match on primary specialty')
    ap.add_argument('--credential', help='MD, DO, etc.')
    ap.add_argument('--tier', help='e.g. "Tier 1 - Priority"')
    ap.add_argument('--has-email', action='store_true')
    ap.add_argument('--has-own-email', action='store_true', help='surgeon-own email confirmed')
    ap.add_argument('--bari-min', type=int)
    ap.add_argument('--pubs-min', type=int)
    ap.add_argument('--pay-min', type=float)
    ap.add_argument('--order-by', default=None, help='SQL ORDER BY clause')
    ap.add_argument('--limit', type=int, default=50)
    ap.add_argument('--export', help='write results to xlsx file')
    ap.add_argument('--csv', help='write results to csv file')
    ap.add_argument('--stats', action='store_true')
    args = ap.parse_args()

    c = connect()
    if args.stats:
        stats_mode(c); return

    sql, params = build_query(args)
    rows = c.execute(sql, params).fetchall()
    print(f"=== {len(rows)} match(es) ===")
    for r in rows:
        print(fmt_row(r))

    if args.export:
        export_excel(rows, args.export)
        print(f"\nWrote: {args.export}")
    if args.csv:
        with open(args.csv, 'w', newline='') as f:
            w = csv.writer(f)
            w.writerow(rows[0].keys() if rows else [])
            for r in rows: w.writerow([r[k] for k in r.keys()])
        print(f"\nWrote: {args.csv}")

if __name__ == "__main__":
    main()
