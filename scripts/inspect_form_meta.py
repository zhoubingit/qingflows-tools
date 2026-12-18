"""Inspect Qingflow form metadata, formula fields (queDefaultType=3), and preflight conflicts."""
from __future__ import annotations

import argparse
import json
import sys

from qingflow_mcp.cli.context import build_cli_context


def main() -> int:
    parser = argparse.ArgumentParser(description="Inspect Qingflow form metadata and formulas.")
    parser.add_argument("--app-key", required=True, help="Qingflow app_key")
    parser.add_argument("--profile", default="default", help="Auth profile name (default: default)")
    parser.add_argument("--all", action="store_true", help="Include non-required, non-formula fields")
    args = parser.parse_args()

    ctx = build_cli_context()
    try:
        schema = ctx.record.record_insert_schema_get_public(
            profile=args.profile,
            app_key=args.app_key,
            output_profile="normal",
        )
        writable_ids = {
            f.get("field_id")
            for f in (schema.get("required_fields", []) + schema.get("optional_fields", []))
            if f.get("field_id") is not None
        }

        def runner(sp, context):
            idx = ctx.record._get_field_index(args.profile, context, args.app_key, force_refresh=True)
            fields_out = []
            conflicts = []
            for q in idx.by_id.values():
                dt = q.raw.get("queDefaultType")
                dv = q.raw.get("queDefaultValue")
                is_formula = dt == 3
                in_insert_schema = q.que_id in writable_ids
                if q.required and not in_insert_schema:
                    conflicts.append({
                        "queId": q.que_id,
                        "queTitle": q.que_title,
                        "queType": q.que_type,
                        "queDefaultType": dt,
                        "queDefaultValue": dv,
                        "options": q.options or None,
                    })
                if args.all or is_formula or q.required or dv:
                    fields_out.append({
                        "queId": q.que_id,
                        "queTitle": q.que_title,
                        "queType": q.que_type,
                        "required": q.required,
                        "readonly": q.readonly,
                        "system": q.system,
                        "in_insert_schema": in_insert_schema,
                        "queDefaultType": dt,
                        "queDefaultValue": dv,
                        "options": q.options or None,
                    })
            return {
                "app_key": args.app_key,
                "formula_count": sum(1 for f in fields_out if f["queDefaultType"] == 3),
                "readonly_required_conflicts": conflicts,
                "fields": fields_out,
            }

        result = ctx.record._run(args.profile, runner, tool_name="inspect_form_meta")
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0
    finally:
        ctx.close()


if __name__ == "__main__":
    sys.exit(main())
