#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Eksport atrybutów (cech produktu) ze sklepu Shoper do XLSX.
Podejście: czytamy same /webapi/rest/products (paginacja) i wyciągamy pole "attributes"
z każdego produktu.
"""
import argparse
import sys
import time
import math
from typing import Dict, Any, List, Tuple, Iterable
import requests
from requests.adapters import HTTPAdapter, Retry
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

def build_session(token: str, timeout: int, retries: int) -> requests.Session:
    s = requests.Session()
    s.headers.update({"Authorization": f"Bearer {token}"})
    retry = Retry(
        total=retries,
        backoff_factor=0.5,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET", "POST"]
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=10, pool_maxsize=10)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    s.request_timeout = timeout
    return s

def api_get(session: requests.Session, base_url: str, resource: str, params: Dict[str, Any]) -> Dict[str, Any]:
    if not resource.startswith("/"):
        resource = "/" + resource
    url = base_url.rstrip("/") + "/webapi/rest" + resource
    r = session.get(url, params=params, timeout=session.request_timeout)
    r.raise_for_status()
    return r.json()

def iter_pages(session: requests.Session, base_url: str, resource: str, params: Dict[str, Any]) -> Iterable[Dict[str, Any]]:
    """Yields page dicts w kształcie Shoper: {count, pages, page, list}"""
    page = 1
    while True:
        merged = dict(params or {})
        merged.setdefault("limit", 100)
        merged["page"] = page
        data = api_get(session, base_url, resource, merged)
        yield data
        pages = int(data.get("pages") or 1)
        if page >= pages:
            break
        page += 1

def list_all(session: requests.Session, base_url: str, resource: str, params: Dict[str, Any]) -> List[Dict[str, Any]]:
    items: List[Dict[str, Any]] = []
    for pg in iter_pages(session, base_url, resource, params):
        lst = pg.get("list") or []
        items.extend(lst)
    return items

def fetch_attribute_definitions(session: requests.Session, base_url: str, verbose: bool=False) -> Tuple[Dict[str, str], Dict[str, Dict[str, Any]]]:
    # grupy
    if verbose: print("➜ Pobieram grupy atrybutów…", flush=True)
    groups = list_all(session, base_url, "/attribute-groups", {})
    group_name_by_id: Dict[str, str] = {}
    for g in groups:
        gid = str(g.get("attribute_group_id"))
        name = g.get("name") or ""
        group_name_by_id[gid] = name
    # atrybuty
    if verbose: print("➜ Pobieram listę atrybutów…", flush=True)
    attrs = list_all(session, base_url, "/attributes", {})
    attr_by_id: Dict[str, Dict[str, Any]] = {}
    for a in attrs:
        aid = str(a.get("attribute_id"))
        attr_by_id[aid] = {
            "name": a.get("name") or "",
            "group_id": str(a.get("attribute_group_id") or ""),
            "order": int(a.get("order") or 0)
        }
    if verbose: print(f"   • grup: {len(group_name_by_id)}, atrybutów: {len(attr_by_id)}", flush=True)
    return group_name_by_id, attr_by_id

def fetch_all_products_with_attributes(session: requests.Session, base_url: str, verbose: bool=False) -> List[Dict[str, Any]]:
    prods: List[Dict[str, Any]] = []
    if verbose: print("➜ Pobieram produkty (z atrybutami)…", flush=True)
    for pg in iter_pages(session, base_url, "/products", {}):
        lst = pg.get("list") or []
        prods.extend(lst)
        if verbose:
            print(f"[GET] /products?page={pg.get('page')} -> {len(lst)}", flush=True)
    if verbose: print(f"   • razem produktów: {len(prods)}", flush=True)
    return prods

def extract_basic_info(p: Dict[str, Any]) -> Tuple[str, str, str]:
    pid = str(p.get("product_id"))
    sku = p.get("code") or ""
    name = p.get("name") or ""
    if not name:
        tr = (p.get("translations") or {}).get("pl_PL") or {}
        name = tr.get("name") or ""
    return pid, sku, name

def build_columns(group_name_by_id: Dict[str, str], attr_by_id: Dict[str, Dict[str, Any]]) -> List[Tuple[str, str, str]]:
    """
    Zwraca listę (group_name, attr_name, attribute_id) posortowaną wg grupy, order, nazwy.
    """
    grouped: Dict[str, List[Tuple[int, str, str]]] = {}
    for aid, meta in attr_by_id.items():
        gid = meta.get("group_id") or ""
        order = int(meta.get("order") or 0)
        name = meta.get("name") or ""
        grouped.setdefault(gid, []).append((order, name, aid))
    cols: List[Tuple[str, str, str]] = []
    for gid, items in grouped.items():
        items.sort(key=lambda x: (x[0], x[1].lower()))
        gname = group_name_by_id.get(gid, "")
        for order, aname, aid in items:
            cols.append((gname, aname, aid))
    return cols

def write_xlsx(products: List[Dict[str, Any]], columns: List[Tuple[str, str, str]], out_path: str, verbose: bool=False) -> None:
    wb = Workbook(write_only=False)
    ws = wb.active
    ws.title = "Atrybuty"
    # nagłówki
    head1 = ["ID", "SKU", "Nazwa"] + [g for g, a, aid in columns]
    head2 = ["", "", ""] + [a for g, a, aid in columns]
    ws.append(head1)
    ws.append(head2)
    # szerokości
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 60
    # wiersze
    for p in products:
        pid, sku, name = extract_basic_info(p)
        row = [pid, sku, name]
        # attributes: {group_id: {attribute_id: "value"}}
        attrs = p.get("attributes") or {}
        flat: Dict[str, str] = {}
        for gid, amap in attrs.items():
            if not isinstance(amap, dict):
                # czasem bywa lista słowników – spróbujmy znormalizować
                try:
                    for entry in (amap or []):
                        aid = str(entry.get("attribute_id"))
                        val = entry.get("value") or ""
                        flat[aid] = val
                except Exception:
                    pass
            else:
                for aid, val in amap.items():
                    flat[str(aid)] = "" if val is None else str(val)
        for gname, aname, aid in columns:
            row.append(flat.get(aid, ""))
        ws.append(row)
        if verbose and (ws.max_row % 200 == 0):
            print(f"   • zapisano {ws.max_row-2} / {len(products)} wierszy…", flush=True)
    wb.save(out_path)

def main():
    ap = argparse.ArgumentParser(description="Eksport atrybutów (cech) Shoper do XLSX (bez limitu paginacji).")
    ap.add_argument("--base-url", required=True, help="https://twoj-sklep.shoparena.pl")
    ap.add_argument("--token", required=True, help="Bearer access_token")
    ap.add_argument("--out", default="attributes.xlsx", help="Ścieżka pliku XLSX wyjściowego")
    ap.add_argument("--timeout", type=int, default=30)
    ap.add_argument("--retries", type=int, default=3)
    ap.add_argument("--verbose", action="store_true")
    args = ap.parse_args()

    s = build_session(args.token, timeout=args.timeout, retries=args.retries)

    if args.verbose: print("➜ Pobieram definicje…", flush=True)
    groups, attrs = fetch_attribute_definitions(s, args.base_url, verbose=args.verbose)
    columns = build_columns(groups, attrs)
    if args.verbose: print(f"➜ Kolumn w XLSX: {len(columns)} (z definicji atrybutów)", flush=True)

    prods = fetch_all_products_with_attributes(s, args.base_url, verbose=args.verbose)

    if args.verbose: print(f"➜ Zapisuję XLSX → {args.out}", flush=True)
    write_xlsx(prods, columns, args.out, verbose=args.verbose)
    print("✔ Gotowe.")

if __name__ == "__main__":
    main()
