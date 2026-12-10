#!/usr/bin/env python3
"""Validate result.json against the exact case.json output_contract."""
import argparse,json,sys
def main():
 ap=argparse.ArgumentParser(); ap.add_argument("--case",required=True); ap.add_argument("--result",required=True); a=ap.parse_args()
 case=json.load(open(a.case,encoding="utf-8")); result=json.load(open(a.result,encoding="utf-8"))
 contract=case.get("output_contract")
 if not isinstance(contract,dict): raise SystemExit("case.json output_contract must be an object")
 missing=[k for k in contract if k not in result]
 if "case_id" not in result: missing.append("case_id")
 if result.get("case_id") != case.get("case_id"): missing.append("case_id_mismatch")
 status=result.get("status")
 if status not in {"in_progress","partial","failed","complete"}: missing.append("invalid_status")
 errors=[]
 if status in {"partial","failed"} and not (result.get("limitations") or result.get("errors") or result.get("uncertainty")):
  errors.append("partial/failed status must explain limitations, errors or uncertainty")
 report={"ok":not missing and not errors,"missing_or_invalid":missing,"errors":errors,"contract_fields":list(contract)}
 print(json.dumps(report,ensure_ascii=False))
 raise SystemExit(0 if report["ok"] else 1)
if __name__=="__main__":
 try: main()
 except SystemExit: raise
 except Exception as e: print(json.dumps({"ok":False,"error":str(e)})); raise SystemExit(3)
