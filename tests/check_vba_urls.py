"""Fetch the esearch URLs built by the VBA code (EsearchUrl, captured by
lo_vba_harness.py) and check PubMed returns the same counts as the Python client.

The Python side is fetched live into a fresh cache next to the JSON file (never from results/pubmed_cache.sqlite):
queries without a date limit change as PubMed grows, so a cached count would drift from the live VBA answer."""
import json
import os
import sys
import time

import requests

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from alma.pubmed import PubMed  # noqa: E402


def main(path, cache=None):
    cache = cache or os.path.join(os.path.dirname(os.path.abspath(path)), "urlcheck_cache.sqlite")
    ok = True
    for case in json.load(open(path)):
        r = requests.get(case["url"], timeout=60)
        time.sleep(0.4)
        vba = int(r.json()["esearchresult"]["count"])
        pm = PubMed(cache, max_date=case["maxdate"] or None, date_type=case["datetype"] or "edat", verbose=False)
        py = pm.count(case["term"])
        good = vba == py
        ok &= good
        print("%-4s VBA %7d  Python %7d  %s" % ("OK" if good else "DIFF", vba, py, case["term"]))
    print("URLS OK" if ok else "URL MISMATCH")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None))
