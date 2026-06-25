#!/usr/bin/env python3
"""
generate_fields.py
Read a field-definition spreadsheet and emit one Salesforce <CustomField>
*.field-meta.xml file per row, ready for `sf project deploy start`.

Usage:
    python generate_fields.py --input fields.xlsx --object Expression_Of_Interest__c
    python generate_fields.py --input fields.xlsx --object Account --sheet "Fields" \
        --outdir force-app/main/default/objects/Account/fields

Expected columns (header row, case-insensitive, extra columns ignored):
    api_name*       e.g. Annual_Revenue__c  (trailing __c added if missing)
    label*          e.g. Annual Revenue
    type*           Text | TextArea | LongTextArea | Html | Number | Currency |
                    Percent | Checkbox | Date | DateTime | Time | Email | Phone |
                    Url | Picklist | MultiselectPicklist | Lookup | MasterDetail
    length          Text(1-255), LongTextArea/Html(256-131072)
    precision       Number/Currency/Percent  (total digits)
    scale           Number/Currency/Percent  (decimal places)
    visible_lines   LongTextArea / Html / MultiselectPicklist
    default_value   Checkbox (true/false)
    picklist_values Picklist/MultiselectPicklist, separated by ; or | or newline
    reference_to    Lookup/MasterDetail target object api name
    relationship_name   Lookup/MasterDetail (no spaces, no __r)
    relationship_label  Lookup/MasterDetail (defaults to label)
    required        true/false
    unique          true/false
    external_id     true/false
    description     field description
    help_text       inline help text
    formula         formula expression -> creates a formula field of `type`

* required
"""
import argparse
import re
import sys
from pathlib import Path
from xml.sax.saxutils import escape

import pandas as pd

NS = "http://soap.sforce.com/2006/04/metadata"

# Recognised field-definition columns. Any OTHER column in the sheet is treated
# as a record-type column for the FlexiPage (a truthy cell = field in that RT).
KNOWN_COLS = {
    "api_name", "label", "type", "length", "precision", "scale", "visible_lines",
    "default_value", "picklist_values", "reference_to", "relationship_name",
    "relationship_label", "required", "unique", "external_id", "description",
    "help_text", "formula", "fls", "section", "global_value_set",
}

# Types that take a <length>
LEN_TYPES = {"Text", "LongTextArea", "Html"}
# Types that take <precision>/<scale>
NUM_TYPES = {"Number", "Currency", "Percent"}
# Valid formula return types
FORMULA_RETURN = {"Checkbox", "Currency", "Date", "DateTime", "Number", "Percent", "Text", "Time"}

TRUTHY = {"true", "1", "yes", "y", "x", "✓", "checked", "true ", "t"}


def b(val):
    """Coerce a cell to a Salesforce true/false string, or None if blank."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    return "true" if str(val).strip().lower() in TRUTHY else "false"


def s(val):
    """Clean string or None if blank."""
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    out = str(val).strip()
    return out or None


def num(val):
    """Integer-ish string or None."""
    v = s(val)
    if v is None:
        return None
    try:
        f = float(v)
        return str(int(f)) if f.is_integer() else str(f)
    except ValueError:
        return v


def split_values(val):
    raw = s(val)
    if raw is None:
        return []
    for sep in ("\n", ";", "|"):
        raw = raw.replace(sep, "\x00")
    return [p.strip() for p in raw.split("\x00") if p.strip()]


def el(tag, value, indent=1):
    pad = "    " * indent
    return f"{pad}<{tag}>{escape(str(value))}</{tag}>"


def build_field_xml(row, lookups):
    g = lambda k: row.get(k)  # noqa: E731

    api = s(g("api_name"))
    label = s(g("label"))
    ftype = s(g("type"))
    if not api or not label or not ftype:
        raise ValueError(f"Missing api_name/label/type in row: {dict(row)}")
    if not api.endswith("__c"):
        api = api + "__c"

    formula = s(g("formula"))
    lines = [el("fullName", api)]

    if s(g("external_id")) is not None and b(g("external_id")) == "true":
        lines.append(el("externalId", "true"))
    if s(g("help_text")):
        lines.append(el("inlineHelpText", s(g("help_text"))))
    if s(g("description")):
        lines.append(el("description", s(g("description"))))
    lines.append(el("label", label))

    # ---- Formula field ----
    if formula:
        if ftype not in FORMULA_RETURN:
            raise ValueError(f"{api}: formula return type '{ftype}' invalid")
        lines.append(el("formula", formula))
        lines.append(el("formulaTreatBlanksAs", "BlankAsZero"))
        if ftype in NUM_TYPES:
            lines.append(el("precision", num(g("precision")) or "18"))
            lines.append(el("scale", num(g("scale")) or "0"))
        lines.append(el("type", ftype))
        return wrap(lines), api

    # required / unique apply to storable fields
    if b(g("required")) == "true":
        lines.append(el("required", "true"))

    # ---- Type-specific ----
    if ftype in LEN_TYPES:
        default_len = "255" if ftype == "Text" else "32768"
        lines.append(el("length", num(g("length")) or default_len))
        if ftype in {"LongTextArea", "Html"}:
            lines.append(el("type", ftype))
            lines.append(el("visibleLines", num(g("visible_lines")) or "3"))
            return wrap(lines), api
        # plain Text supports unique / externalId
        if b(g("unique")) == "true":
            lines.append(el("type", ftype))
            lines.insert(1, el("unique", "true"))  # keep near top is fine; SF tolerant
        else:
            lines.append(el("type", ftype))
        return wrap(lines), api

    if ftype in NUM_TYPES:
        lines.append(el("precision", num(g("precision")) or "18"))
        lines.append(el("scale", num(g("scale")) or "0"))
        lines.append(el("type", ftype))
        if b(g("unique")) == "true":
            lines.insert(1, el("unique", "true"))
        return wrap(lines), api

    if ftype == "Checkbox":
        lines.append(el("defaultValue", b(g("default_value")) or "false"))
        lines.append(el("type", "Checkbox"))
        return wrap(lines), api

    if ftype in {"Picklist", "MultiselectPicklist"}:
        lines.append(el("type", ftype))
        if ftype == "MultiselectPicklist":
            lines.append(el("visibleLines", num(g("visible_lines")) or "4"))
        gvs = s(g("global_value_set"))
        if gvs:
            # Reference a shared global value set instead of inline values
            lines += ["    <valueSet>",
                      "        <restricted>true</restricted>",
                      f"        <valueSetName>{escape(gvs)}</valueSetName>",
                      "    </valueSet>"]
            return wrap(lines), api
        vals = split_values(g("picklist_values"))
        if not vals:
            raise ValueError(f"{api}: picklist requires picklist_values or global_value_set")
        vs = ["    <valueSet>", "        <valueSetDefinition>",
              "            <sorted>false</sorted>"]
        for i, v in enumerate(vals):
            vs += ["            <value>",
                   f"                <fullName>{escape(v)}</fullName>",
                   f"                <default>{'true' if i == 0 else 'false'}</default>",
                   f"                <label>{escape(v)}</label>",
                   "            </value>"]
        vs += ["        </valueSetDefinition>", "    </valueSet>"]
        lines += vs
        return wrap(lines), api

    if ftype in {"Lookup", "MasterDetail"}:
        ref = s(g("reference_to"))
        if not ref:
            raise ValueError(f"{api}: {ftype} requires reference_to")
        rel_name = s(g("relationship_name")) or api[:-3]
        rel_label = s(g("relationship_label")) or label
        lines.append(el("referenceTo", ref))
        lines.append(el("relationshipLabel", rel_label))
        lines.append(el("relationshipName", rel_name))
        if ftype == "Lookup":
            lines.append(el("deleteConstraint", "SetNull"))
        lines.append(el("type", ftype))
        lookups.append(api)
        return wrap(lines), api

    # ---- Plain types with no extra attributes ----
    if ftype in {"TextArea", "Date", "DateTime", "Time", "Email", "Phone", "Url"}:
        if ftype in {"Email", "Phone", "Url", "TextArea"} and b(g("unique")) == "true" and ftype == "Email":
            lines.insert(1, el("unique", "true"))
        lines.append(el("type", ftype))
        return wrap(lines), api

    raise ValueError(f"{api}: unsupported type '{ftype}'")


def wrap(lines):
    body = "\n".join(lines)
    return (f'<?xml version="1.0" encoding="UTF-8"?>\n'
            f'<CustomField xmlns="{NS}">\n{body}\n</CustomField>\n')


# --------------------------------------------------------------------------- #
#  FlexiPage (Lightning record page) generation                               #
# --------------------------------------------------------------------------- #
def _api(row):
    a = s(row.get("api_name"))
    if a and not a.endswith("__c"):
        a += "__c"
    return a


def dev_name(text):
    d = re.sub(r"\W+", "_", str(text)).strip("_")
    return d or "Section"


def build_flexipage(section_specs, page_label, sobject, columns=1, with_visibility=True,
                    rt_field="Record.RecordType.DeveloperName"):
    """Build a Dynamic Forms record page from precomputed section specs.

    section_specs: list of (label, [(api, uiBehavior, rt_devs), ...], section_rt_devs)
      * a field's rt_devs (3rd tuple element) -> per-field visibility
      * section_rt_devs (list or str or None) -> section-level visibility
    columns: 1 or 2 (fields split evenly across columns within each section).
    Structure: fieldSection -> columns facet -> column(s) -> body facet(s) -> fields.
    """
    regions, sections, uid = [], [], [0]

    def vis_lines(rt_devs, pad):
        if not rt_devs:
            return []
        out = [f"{pad}<visibilityRule>"]
        if len(rt_devs) > 1:
            out.append(f"{pad}    <booleanFilter>{' OR '.join(str(i + 1) for i in range(len(rt_devs)))}</booleanFilter>")
        for rt in rt_devs:
            out += [f"{pad}    <criteria>",
                    f"{pad}        <leftValue>{{!{rt_field}}}</leftValue>",
                    f"{pad}        <operator>EQUAL</operator>",
                    f"{pad}        <rightValue>{escape(rt)}</rightValue>",
                    f"{pad}    </criteria>"]
        out.append(f"{pad}</visibilityRule>")
        return out

    def field_instances(fields, facet_name):
        blk = []
        for spec in fields:
            api, beh = spec[0], spec[1]
            rt_devs = spec[2] if len(spec) > 2 else []
            uid[0] += 1
            ident = f"Record{api}Field_{uid[0]}"
            blk += [
                "        <itemInstances>",
                "            <fieldInstance>",
                "                <fieldInstanceProperties>",
                "                    <name>uiBehavior</name>",
                f"                    <value>{beh}</value>",
                "                </fieldInstanceProperties>",
                f"                <fieldItem>Record.{api}</fieldItem>",
                f"                <identifier>{ident}</identifier>",
                *vis_lines(rt_devs, "                "),
                "            </fieldInstance>",
                "        </itemInstances>",
            ]
        return ["    <flexiPageRegions>", *blk,
                f"        <name>{facet_name}</name>", "        <type>Facet</type>",
                "    </flexiPageRegions>"]

    def columns_facet(body_facets, facet_name, base_id):
        items = []
        for j, bf in enumerate(body_facets, 1):
            items += ["        <itemInstances>", "            <componentInstance>",
                      "                <componentInstanceProperties>",
                      "                    <name>body</name>",
                      f"                    <value>{bf}</value>",
                      "                </componentInstanceProperties>",
                      "                <componentName>flexipage:column</componentName>",
                      f"                <identifier>{base_id}_{j}</identifier>",
                      "            </componentInstance>", "        </itemInstances>"]
        return ["    <flexiPageRegions>", *items,
                f"        <name>{facet_name}</name>", "        <type>Facet</type>",
                "    </flexiPageRegions>"]

    def section_item(cols_facet, label, sec_id, rt_devs):
        rule = vis_lines(rt_devs, "                ") if (with_visibility and rt_devs) else []
        return ["        <itemInstances>", "            <componentInstance>",
                "                <componentInstanceProperties>",
                "                    <name>columns</name>",
                f"                    <value>{cols_facet}</value>",
                "                </componentInstanceProperties>",
                "                <componentInstanceProperties>",
                "                    <name>horizontalAlignment</name>",
                "                    <value>false</value>",
                "                </componentInstanceProperties>",
                "                <componentInstanceProperties>",
                "                    <name>label</name>",
                f"                    <value>{escape(label)}</value>",
                "                </componentInstanceProperties>",
                "                <componentName>flexipage:fieldSection</componentName>",
                f"                <identifier>{sec_id}</identifier>", *rule,
                "            </componentInstance>", "        </itemInstances>"]

    # Build each section from the precomputed spec
    for idx, (disp, fields, sec_rt) in enumerate(section_specs, 1):
        if not fields:
            continue
        if columns >= 2 and len(fields) > 1:
            mid = (len(fields) + 1) // 2          # left gets the extra on odd counts
            groups = [fields[:mid], fields[mid:]]
        else:
            groups = [fields]
        body_facets = []
        for k, grp in enumerate(groups, 1):
            bf = f"Facet-body-{idx}-{k}"
            regions += field_instances(grp, bf)
            body_facets.append(bf)
        cols_f = f"Facet-cols-{idx}"
        regions += columns_facet(body_facets, cols_f, f"flexipage_column_{idx}")
        rtl = sec_rt if isinstance(sec_rt, list) else ([sec_rt] if sec_rt else [])
        sections += section_item(cols_f, str(disp), f"flexipage_fieldSection_{idx}", rtl)

    # header region (highlights panel)
    header = ["    <flexiPageRegions>", "        <itemInstances>",
              "            <componentInstance>",
              "                <componentName>force:highlightsPanel</componentName>",
              "                <identifier>force_highlightsPanel</identifier>",
              "            </componentInstance>", "        </itemInstances>",
              "        <mode>Replace</mode>", "        <name>header</name>",
              "        <type>Region</type>", "    </flexiPageRegions>"]

    # related-lists tab content
    related = ["    <flexiPageRegions>", "        <itemInstances>",
               "            <componentInstance>",
               "                <componentName>force:relatedListContainer</componentName>",
               "                <identifier>force_relatedListContainer</identifier>",
               "            </componentInstance>", "        </itemInstances>",
               "        <mode>Replace</mode>", "        <name>relatedTabContent</name>",
               "        <type>Facet</type>", "    </flexiPageRegions>"]

    # detail tab content = all the field sections
    detail = ["    <flexiPageRegions>", *sections,
              "        <mode>Replace</mode>", "        <name>detailTabContent</name>",
              "        <type>Facet</type>", "    </flexiPageRegions>"]

    # maintabs facet (Details + Related)
    maintabs = ["    <flexiPageRegions>",
                "        <itemInstances>", "            <componentInstance>",
                "                <componentInstanceProperties>",
                "                    <name>active</name>", "                    <value>true</value>",
                "                </componentInstanceProperties>",
                "                <componentInstanceProperties>",
                "                    <name>body</name>", "                    <value>detailTabContent</value>",
                "                </componentInstanceProperties>",
                "                <componentInstanceProperties>",
                "                    <name>title</name>", "                    <value>Standard.Tab.detail</value>",
                "                </componentInstanceProperties>",
                "                <componentName>flexipage:tab</componentName>",
                "                <identifier>detailTab</identifier>",
                "            </componentInstance>", "        </itemInstances>",
                "        <itemInstances>", "            <componentInstance>",
                "                <componentInstanceProperties>",
                "                    <name>body</name>", "                    <value>relatedTabContent</value>",
                "                </componentInstanceProperties>",
                "                <componentInstanceProperties>",
                "                    <name>title</name>", "                    <value>Standard.Tab.relatedLists</value>",
                "                </componentInstanceProperties>",
                "                <componentName>flexipage:tab</componentName>",
                "                <identifier>relatedListsTab</identifier>",
                "            </componentInstance>", "        </itemInstances>",
                "        <mode>Replace</mode>", "        <name>maintabs</name>",
                "        <type>Facet</type>", "    </flexiPageRegions>"]

    # main region = tabset
    main_region = ["    <flexiPageRegions>", "        <itemInstances>",
                   "            <componentInstance>",
                   "                <componentInstanceProperties>",
                   "                    <name>tabs</name>", "                    <value>maintabs</value>",
                   "                </componentInstanceProperties>",
                   "                <componentName>flexipage:tabset</componentName>",
                   "                <identifier>flexipage_tabset</identifier>",
                   "            </componentInstance>", "        </itemInstances>",
                   "        <mode>Replace</mode>", "        <name>main</name>",
                   "        <type>Region</type>", "    </flexiPageRegions>"]

    footer = [f"    <masterLabel>{escape(page_label)}</masterLabel>",
              "    <parentFlexiPage>flexipage__default_rec_L</parentFlexiPage>",
              f"    <sobjectType>{sobject}</sobjectType>",
              "    <template>", "        <name>flexipage:recordHomeTemplateDesktop</name>",
              "    </template>", "    <type>RecordPage</type>"]

    body = "\n".join(header + regions + related + detail + maintabs + main_region + footer)
    n_sections = sum(1 for line in sections if "flexipage:fieldSection" in line)
    xml = (f'<?xml version="1.0" encoding="UTF-8"?>\n'
           f'<FlexiPage xmlns="{NS}">\n{body}\n</FlexiPage>\n')
    return xml, n_sections


def section_specs_from_column(rows, section_col, rt_cols=None, field_vis=False, section_vis=False):
    """Group fields by the value of one column (e.g. 'section').
    Each field appears once; section order = first appearance.
    field_vis  -> per-field record-type visibility (from rt_cols)
    section_vis -> per-section visibility = union of its fields' record types
    """
    rt_cols = rt_cols or []
    order, buckets, secdevs = [], {}, {}
    for row in rows:
        api = _api(row)
        if not api:
            continue
        sec = s(row.get(section_col)) or "General"
        if sec not in buckets:
            buckets[sec] = []
            order.append(sec)
            secdevs[sec] = set()
        beh = "required" if b(row.get("required")) == "true" else "none"
        devs = [dev_name(rt) for rt in rt_cols if b(row.get(rt)) == "true"]
        secdevs[sec].update(devs)
        buckets[sec].append((api, beh, devs if field_vis else []))
    specs = []
    for sec in order:
        sec_rt = sorted(secdevs[sec]) if (section_vis and secdevs[sec]) else None
        specs.append((sec, buckets[sec], sec_rt))
    return specs


def section_specs_from_rt_cols(rows, rt_cols, label_map):
    """One section per record-type column; field included where cell is truthy.
    Each section gets a record-type visibility rule (dev name from the label).
    """
    specs = []
    for rt in rt_cols:
        fields = []
        for row in rows:
            if b(row.get(rt)) == "true":
                api = _api(row)
                if api:
                    beh = "required" if b(row.get("required")) == "true" else "none"
                    fields.append((api, beh, []))
        disp = label_map.get(rt, str(rt))
        specs.append((disp, fields, [dev_name(disp)]))
    return specs


# --------------------------------------------------------------------------- #
#  Global value set generation                                                #
# --------------------------------------------------------------------------- #
def gvs_api(name):
    return re.sub(r"\W+", "_", str(name)).strip("_")


def build_globalvalueset(label, values):
    vals = split_values(values)
    lines = [f"    <masterLabel>{escape(str(label))}</masterLabel>",
             "    <sorted>false</sorted>"]
    for v in vals:
        lines += ["    <customValue>",
                  f"        <fullName>{escape(v)}</fullName>",
                  "        <default>false</default>",
                  f"        <label>{escape(v)}</label>",
                  "    </customValue>"]
    xml = (f'<?xml version="1.0" encoding="UTF-8"?>\n'
           f'<GlobalValueSet xmlns="{NS}">\n' + "\n".join(lines) + "\n</GlobalValueSet>\n")
    return xml, len(vals)


# --------------------------------------------------------------------------- #
#  Validation rule generation                                                 #
# --------------------------------------------------------------------------- #
def build_validationrule(name, formula, message, active="true",
                         display_field=None, description=None):
    lines = [f"    <fullName>{escape(str(name))}</fullName>",
             f"    <active>{'true' if str(active).strip().lower() in TRUTHY or str(active).strip().lower() == 'true' else 'false'}</active>"]
    if description:
        lines.append(f"    <description>{escape(str(description))}</description>")
    lines.append(f"    <errorConditionFormula>{escape(str(formula))}</errorConditionFormula>")
    if display_field:
        lines.append(f"    <errorDisplayField>{escape(str(display_field))}</errorDisplayField>")
    lines.append(f"    <errorMessage>{escape(str(message))}</errorMessage>")
    xml = (f'<?xml version="1.0" encoding="UTF-8"?>\n'
           f'<ValidationRule xmlns="{NS}">\n' + "\n".join(lines) + "\n</ValidationRule>\n")
    return xml


# --------------------------------------------------------------------------- #
#  Permission set (field-level security) generation                           #
# --------------------------------------------------------------------------- #
def build_permset(rows, object_api, label, default_access="edit"):
    """Emit a PermissionSet with one <fieldPermissions> per eligible field.

    Per-row access comes from an optional `fls` column:
        edit  -> readable + editable
        read  -> readable only
        none/no/skip/blank-with-no-default -> omitted
    If a row has no fls value, `default_access` (edit|read) is used.

    Always omitted (Salesforce rejects FLS on these):
        * required fields  (universally visible/required)
        * master-detail fields (controlled by the parent)
    Formula fields are forced read-only (editable on a formula errors).
    """
    perms, skipped, seen = [], [], set()
    for row in rows:
        api = _api(row)
        if not api or api in seen:
            continue
        seen.add(api)
        ftype = s(row.get("type"))
        is_formula = bool(s(row.get("formula")))

        if b(row.get("required")) == "true":
            skipped.append((api, "required field")); continue
        if ftype == "MasterDetail":
            skipped.append((api, "master-detail")); continue

        fls = s(row.get("fls"))
        access = (fls.lower() if fls else default_access)
        if access in ("none", "no", "skip", "false", "-"):
            skipped.append((api, "fls=none")); continue
        if access not in ("edit", "read"):
            access = default_access

        editable = (access == "edit") and not is_formula
        perms.append((f"{object_api}.{api}", editable))

    perms.sort()
    lines = [f"    <label>{escape(label)}</label>"]
    for field, editable in perms:
        lines += [
            "    <fieldPermissions>",
            f"        <editable>{'true' if editable else 'false'}</editable>",
            f"        <field>{escape(field)}</field>",
            "        <readable>true</readable>",
            "    </fieldPermissions>",
        ]
    lines.append("    <hasActivationRequired>false</hasActivationRequired>")
    xml = (f'<?xml version="1.0" encoding="UTF-8"?>\n'
           f'<PermissionSet xmlns="{NS}">\n' + "\n".join(lines) + "\n</PermissionSet>\n")
    return xml, len(perms), skipped


def main():
    ap = argparse.ArgumentParser(description="Generate Salesforce field-meta.xml files from a spreadsheet.")
    ap.add_argument("--input", required=True, help="Path to .xlsx/.csv with field definitions")
    ap.add_argument("--object", required=True, help="Object API name (e.g. Account or My_Object__c)")
    ap.add_argument("--sheet", default=0, help="Sheet name or index (xlsx only)")
    ap.add_argument("--outdir", default=None, help="Output dir (default: force-app/main/default/objects/<Object>/fields)")
    ap.add_argument("--dry-run", action="store_true", help="Validate only; do not write files")
    ap.add_argument("--skip-fields", action="store_true",
                    help="Do not generate field files (use when fields already deployed; "
                         "run only --permset / --flexipage / --valuesets)")
    ap.add_argument("--flexipage", metavar="LABEL", default=None,
                    help="Also build a Lightning record page with one field section per record-type column")
    ap.add_argument("--record-type-cols", default=None,
                    help="Comma-separated record-type column names (default: auto-detect non-field columns)")
    ap.add_argument("--no-section-visibility", action="store_true",
                    help="Do not add record-type visibility rules to each section")
    ap.add_argument("--flexipage-section-col", default=None, metavar="COL",
                    help="Group record-page sections by this column's value (e.g. 'section'); "
                         "each field appears once, no visibility rules")
    ap.add_argument("--field-visibility-rt", action="store_true",
                    help="With --flexipage-section-col: add per-field component visibility "
                         "based on the record-type columns (OR-combined)")
    ap.add_argument("--section-visibility-rt", action="store_true",
                    help="With --flexipage-section-col: add per-section visibility = union of "
                         "the record types used by that section's fields")
    ap.add_argument("--flexipage-columns", type=int, choices=[1, 2], default=1,
                    help="Fields per section laid out in 1 or 2 columns (default 1)")
    ap.add_argument("--valuesets", default=None, metavar="PATH",
                    help="xlsx/csv of global value sets (cols: name, values[, label]) -> "
                         "writes globalValueSets/*.globalValueSet-meta.xml")
    ap.add_argument("--valuesets-sheet", default=0,
                    help="Sheet name/index for --valuesets when it's an xlsx (default: first sheet)")
    ap.add_argument("--validations", default=None, metavar="PATH",
                    help="xlsx/csv of validation rules (cols: name, formula, error_message"
                         "[, active, error_display_field, description]) -> objects/<Obj>/validationRules/")
    ap.add_argument("--validations-sheet", default=0,
                    help="Sheet name/index for --validations when it's an xlsx (default: first sheet)")
    ap.add_argument("--permset", metavar="LABEL", default=None,
                    help="Also build a permission set granting FLS on the created fields")
    ap.add_argument("--permset-access", choices=["edit", "read"], default="edit",
                    help="Default field access when there is no 'fls' column (default: edit)")
    args = ap.parse_args()

    src = Path(args.input)
    if not src.exists():
        sys.exit(f"Input not found: {src}")

    if src.suffix.lower() in {".xlsx", ".xlsm"}:
        df = pd.read_excel(src, sheet_name=args.sheet, dtype=str)
    else:
        df = pd.read_csv(src, dtype=str)
    orig_cols = list(df.columns)
    df.columns = [c.strip().lower().replace(" ", "_") for c in df.columns]
    norm2orig = {n: o for n, o in zip(df.columns, orig_cols)}
    df = df.dropna(how="all")

    outdir = Path(args.outdir or f"force-app/main/default/objects/{args.object}/fields")

    rows = df.to_dict("records")
    written, errors, lookups, seen = [], [], [], set()
    if not args.skip_fields:
        for i, row in enumerate(rows, start=2):  # header is row 1
            try:
                xml, api = build_field_xml(row, lookups)
                if api in seen:
                    errors.append(f"row {i}: duplicate api_name {api}")
                    continue
                seen.add(api)
                if not args.dry_run:
                    outdir.mkdir(parents=True, exist_ok=True)
                    (outdir / f"{api}.field-meta.xml").write_text(xml, encoding="utf-8")
                written.append(api)
            except Exception as e:  # noqa: BLE001
                errors.append(f"row {i}: {e}")

        print(f"Object : {args.object}")
        print(f"Output : {outdir}")
        print(f"Fields : {len(written)} {'validated' if args.dry_run else 'written'}")
        if lookups:
            print(f"Note   : {len(lookups)} relationship field(s) "
                  f"-> deploy the referenced object(s) first: {', '.join(lookups)}")
        if errors:
            print(f"\nERRORS ({len(errors)}):")
            for e in errors:
                print("  -", e)
            sys.exit(1)
    else:
        print(f"Object : {args.object} (field generation skipped)")

    # ---- Optional: global value sets ----
    if args.valuesets:
        vpath = Path(args.valuesets)
        if not vpath.exists():
            sys.exit(f"--valuesets file not found: {vpath}")
        if vpath.suffix.lower() in {".xlsx", ".xlsm"}:
            vdf = pd.read_excel(vpath, sheet_name=args.valuesets_sheet, dtype=str)
        else:
            vdf = pd.read_csv(vpath, dtype=str)
        vdf.columns = [c.strip().lower() for c in vdf.columns]
        gvs_dir = Path("force-app/main/default/globalValueSets")
        n_sets = 0
        for _, vr in vdf.iterrows():
            name = (vr.get("name") or vr.get("label"))
            values = vr.get("values")
            if not isinstance(name, str) or not name.strip() or not isinstance(values, str):
                continue
            api_name = gvs_api(name)
            gxml, nv = build_globalvalueset(vr.get("label") or name, values)
            if not args.dry_run:
                gvs_dir.mkdir(parents=True, exist_ok=True)
                (gvs_dir / f"{api_name}.globalValueSet-meta.xml").write_text(gxml, encoding="utf-8")
            n_sets += 1
        print(f"\nValue sets : {n_sets} global value set(s) "
              f"({'validated' if args.dry_run else 'written'})")
        print("Note       : deploy these together with the fields "
              "(referencing picklists need them to resolve).")

    # ---- Optional: validation rules ----
    if args.validations:
        vrpath = Path(args.validations)
        if not vrpath.exists():
            sys.exit(f"--validations file not found: {vrpath}")
        if vrpath.suffix.lower() in {".xlsx", ".xlsm"}:
            rdf = pd.read_excel(vrpath, sheet_name=args.validations_sheet, dtype=str)
        else:
            rdf = pd.read_csv(vrpath, dtype=str)
        rdf.columns = [c.strip().lower().replace(" ", "_") for c in rdf.columns]
        vr_dir = Path(f"force-app/main/default/objects/{args.object}/validationRules")
        n_vr, vr_err = 0, []
        for i, vr in rdf.iterrows():
            name = s(vr.get("name"))
            formula = s(vr.get("formula")) or s(vr.get("error_condition_formula"))
            message = s(vr.get("error_message")) or s(vr.get("message"))
            if not name:
                continue
            if not formula or not message:
                vr_err.append(f"{name}: missing formula or error_message")
                continue
            rxml = build_validationrule(name, formula, message,
                                        active=vr.get("active") or "true",
                                        display_field=s(vr.get("error_display_field")),
                                        description=s(vr.get("description")))
            if not args.dry_run:
                vr_dir.mkdir(parents=True, exist_ok=True)
                (vr_dir / f"{name}.validationRule-meta.xml").write_text(rxml, encoding="utf-8")
            n_vr += 1
        print(f"\nValidation rules : {n_vr} "
              f"({'validated' if args.dry_run else 'written'}) -> {vr_dir}")
        if vr_err:
            print(f"Skipped          : {len(vr_err)}")
            for e in vr_err:
                print("  -", e)

    # ---- Optional: permission set (field-level security) ----
    if args.permset:
        ps_xml, ps_n, ps_skipped = build_permset(rows, args.object, args.permset,
                                                 default_access=args.permset_access)
        ps_api = re.sub(r"\W+", "_", args.permset).strip("_")
        ps_dir = Path("force-app/main/default/permissionsets")
        if not args.dry_run:
            ps_dir.mkdir(parents=True, exist_ok=True)
            (ps_dir / f"{ps_api}.permissionset-meta.xml").write_text(ps_xml, encoding="utf-8")
        print(f"\nPermission set : {ps_api}.permissionset-meta.xml "
              f"({'validated' if args.dry_run else 'written'})")
        print(f"Field perms    : {ps_n} (access default: {args.permset_access})")
        if ps_skipped:
            reasons = {}
            for _, r in ps_skipped:
                reasons[r] = reasons.get(r, 0) + 1
            summary = ", ".join(f"{v} {k}" for k, v in reasons.items())
            print(f"Omitted        : {len(ps_skipped)} ({summary}) "
                  f"-> these need no FLS grant")

    # ---- Optional: Lightning record page ----
    if args.flexipage:
        if args.flexipage_section_col:
            col = args.flexipage_section_col.strip().lower().replace(" ", "_")
            if col not in df.columns:
                sys.exit(f"--flexipage-section-col '{col}' not found in sheet")
            vis_rt_cols = None
            if args.field_visibility_rt or args.section_visibility_rt:
                if args.record_type_cols:
                    vis_rt_cols = [c.strip().lower().replace(" ", "_")
                                   for c in args.record_type_cols.split(",")]
                else:
                    vis_rt_cols = [c for c in df.columns if c not in KNOWN_COLS]
            specs = section_specs_from_column(rows, col, rt_cols=vis_rt_cols,
                                              field_vis=args.field_visibility_rt,
                                              section_vis=args.section_visibility_rt)
            mode_desc = f"grouped by '{col}', {args.flexipage_columns}-column"
            vis_parts = []
            if args.field_visibility_rt:
                vis_parts.append("field")
            if args.section_visibility_rt:
                vis_parts.append("section")
            if vis_parts:
                mode_desc += f" + {'/'.join(vis_parts)} RT visibility ({len(vis_rt_cols)} RTs)"
        else:
            if args.record_type_cols:
                raw = [c.strip() for c in args.record_type_cols.split(",")]
                rt_cols = [c.lower().replace(" ", "_") for c in raw]
                label_map = dict(zip(rt_cols, raw))
            else:
                rt_cols = [c for c in df.columns if c not in KNOWN_COLS]
                label_map = {c: norm2orig.get(c, c) for c in rt_cols}
            if not rt_cols:
                specs = []
            else:
                specs = section_specs_from_rt_cols(rows, rt_cols, label_map)
            mode_desc = f"one section per record-type column ({len(rt_cols)})"

        if args.no_section_visibility:
            specs = [(lbl, flds, None) for (lbl, flds, _) in specs]

        if not specs or all(not f for _, f, _ in specs):
            print("\nFlexiPage: no sections to build (no matching columns/values). Skipped.")
        else:
            page_api = re.sub(r"\W+", "_", args.flexipage).strip("_")
            xml, n = build_flexipage(specs, args.flexipage, args.object,
                                     columns=args.flexipage_columns)
            fp_dir = Path("force-app/main/default/flexipages")
            if not args.dry_run:
                fp_dir.mkdir(parents=True, exist_ok=True)
                (fp_dir / f"{page_api}.flexipage-meta.xml").write_text(xml, encoding="utf-8")
            print(f"\nFlexiPage : {page_api}.flexipage-meta.xml "
                  f"({'validated' if args.dry_run else 'written'})")
            print(f"Sections  : {n} ({mode_desc})")
            print("Caveat    : run a check-only deploy to confirm.")

    if not args.dry_run:
        extra = args.permset or args.flexipage
        target = "force-app" if extra else str(outdir.parent)
        note = "  (deploys fields + permission set/page together)" if extra else ""
        print(f"\nNext:{note}")
        print(f"  sf project deploy start -d {target} -o <target-org> --dry-run")
        print(f"  sf project deploy start -d {target} -o <target-org>")


if __name__ == "__main__":
    main()
