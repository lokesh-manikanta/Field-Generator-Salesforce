# Salesforce Field Factory

Generate Salesforce metadata from one spreadsheet: custom fields, global value sets,
validation rules, a permission set, and a Dynamic Forms record page. Each artifact is an
independent flag, so you generate and deploy them one at a time.

## Files
- `generate_fields.py` — the generator
- `field_factory_template.xlsx` — fill this in. Tabs: **Instructions**, **Fields**,
  **ValueSets**, **Validations**

## Requirements
- Python 3 with `pandas` and `openpyxl`
  ```bash
  pip install pandas openpyxl
  ```
- Salesforce CLI (`sf`). Check with `sf --version`; install/update from
  https://developer.salesforce.com/tools/salesforcecli
- Run from the root of an SFDX project. If you don't have one:
  ```bash
  sf project generate --name my-project
  cd my-project
  ```
  The script writes into `force-app/main/default/...` under the current directory.

## 1. Authenticate to your org
You log in once per org; the CLI stores the auth under an **alias** you choose and reuse.

**Sandbox** (the instance URL is what differs — sandboxes live on test.salesforce.com):
```bash
sf org login web --alias devSbx --instance-url https://test.salesforce.com
```
**Production / Developer Edition:**
```bash
sf org login web --alias prod --instance-url https://login.salesforce.com
```
A browser opens; log in and approve. After that, use the alias (`devSbx`, `prod`) wherever
a command needs `-o`.

Helpful auth commands:
```bash
sf org list                       # see authenticated orgs and aliases
sf config set target-org devSbx   # make devSbx the default (then -o is optional)
sf org display -o devSbx          # confirm which org/user an alias points to
sf org open -o devSbx             # open that org in a browser
sf org logout -o devSbx           # remove the stored auth
```
If a deploy ever fails with an auth/session error, re-run the `sf org login web` line for
that alias to refresh the token.

## 2. Prerequisites in the org (do these BEFORE deploying)
- The **object** must exist (Setup → Object Manager → Create → Custom Object).
- Any **record types** referenced by page visibility must exist. A record page cannot
  reference a record type that isn't there, and visibility values must match each record
  type's **DeveloperName** (API name), not its label.
- For Lookup/Master-Detail fields, the **referenced object** must exist.

## 3. Generate (run order, one at a time)
Replace `<Obj>` with the object API name. `--skip-fields` makes a run produce only the
chosen artifact; add `--dry-run` to validate without writing files.

```bash
# a) Global value sets — deploy first; picklists reference them
python generate_fields.py --input field_factory_template.xlsx --sheet Fields --object <Obj> \
  --skip-fields --valuesets field_factory_template.xlsx --valuesets-sheet ValueSets

# b) Fields
python generate_fields.py --input field_factory_template.xlsx --sheet Fields --object <Obj>

# c) Validation rules
python generate_fields.py --input field_factory_template.xlsx --sheet Fields --object <Obj> \
  --skip-fields --validations field_factory_template.xlsx --validations-sheet Validations

# d) Permission set (field-level security) — per-field access via the 'fls' column
python generate_fields.py --input field_factory_template.xlsx --sheet Fields --object <Obj> \
  --skip-fields --permset "My_Field_Access"

# e) Record page — 2 columns, functional sections, SECTION-level record-type visibility
python generate_fields.py --input field_factory_template.xlsx --sheet Fields --object <Obj> \
  --skip-fields --flexipage "My Record Page" --flexipage-section-col section \
  --flexipage-columns 2 --section-visibility-rt
```

## 4. Deploy
Always validate first (`--dry-run`), then deploy for real. Each artifact lives in its own
folder, so you can deploy them individually or point at `force-app` to do everything.

```bash
# one artifact (e.g. just the page)
sf project deploy start -d force-app/main/default/flexipages -o devSbx --dry-run
sf project deploy start -d force-app/main/default/flexipages -o devSbx

# everything together (value sets resolve before the picklists that use them)
sf project deploy start -d force-app -o devSbx --dry-run
sf project deploy start -d force-app -o devSbx
```
Folders: `objects/<Obj>/fields`, `objects/<Obj>/validationRules`, `globalValueSets`,
`permissionsets`, `flexipages`.

After deploy: assign the permission set so fields become visible
(`sf org assign permset --name My_Field_Access -o devSbx`), and set the record page as the
org/app default in the Lightning App Builder (deploying it does not auto-assign it).

## Record-page visibility — which option to use
- **`--section-visibility-rt` (recommended default):** one rule per section — the whole
  section shows/hides by record type. Low maintenance; change it in one place per section.
- **`--field-visibility-rt`:** a rule on every field. Use only when fields *within the same
  section* must differ by record type — otherwise it's a lot of rules to maintain.
- You can combine both (hide the section, then refine which fields show), or omit
  `--flexipage-section-col` entirely to get one section per record type instead.
- **`--flexipage-columns 1|2`** lays each section out in 1 or 2 columns (split evenly).

## Notes & limits
- Picklists with a `global_value_set` value reference that set; otherwise they use inline
  `picklist_values`. You **cannot** convert an already-deployed inline picklist to a global
  one in place — that requires delete-and-recreate of the field.
- Required and master-detail fields are auto-excluded from the permission set (FLS doesn't
  apply to them); formula fields are forced read-only.
- Validation rules: `formula` is the error-condition formula — the error fires when it
  evaluates to TRUE. You author the formula; there's no way to infer it from a free-text note.
- FlexiPage metadata is the most deploy-sensitive type here. Always `--dry-run` the page
  before the real deploy.

## Tip: version control
Keep the whole `force-app` tree in git. Every generated artifact is plain XML, so changes
are diffable and you get a clean history as you iterate and promote Dev → Sandbox → Prod.
