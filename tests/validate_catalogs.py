#!/usr/bin/env python3
"""
Automated static catalog, schema, XML/INI, SQL, i18n, tooltip, encoding,
and secret-hygiene validator for SharePoint Unified Installer.
"""
import glob
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
from collections import Counter

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
os.chdir(REPO_ROOT)

errors = []


def fail(msg: str) -> None:
    errors.append(msg)


def check_json_files() -> None:
    json_paths = sorted(
        p for p in glob.glob("config/**/*.json", recursive=True)
        if not p.startswith("config/state/")
    )
    if os.path.isfile("lab.local.example.json"):
        json_paths.append("lab.local.example.json")

    for p in json_paths:
        raw = open(p, "rb").read()
        if raw.startswith(b"\xef\xbb\xbf"):
            fail(f"[JSON-BOM] UTF-8 BOM found in {p}")
        if b"\r\n" in raw:
            fail(f"[JSON-CRLF] CRLF found in {p}")
        try:
            json.loads(raw.decode("utf-8"))
        except Exception as exc:
            fail(f"[JSON-SYNTAX] Invalid JSON in {p}: {exc}")
    print(f"[OK] Checked {len(json_paths)} JSON files for UTF-8 no-BOM, LF, and syntax.")


def check_links_catalogs() -> None:
    ids = Counter()
    opt_fields = ("sha256", "kb", "downloadUrl", "extractedInternalPath", "articleUrl")
    sha_hex_re = re.compile(r"^[0-9A-Fa-f]{64}$")
    total_items = 0
    hashed_items = 0

    for p in sorted(glob.glob("config/links-*.json")):
        data = json.load(open(p, encoding="utf-8"))

        def walk(obj):
            nonlocal total_items, hashed_items
            if isinstance(obj, dict):
                if "id" in obj and isinstance(obj["id"], str):
                    oid = obj["id"]
                    ids[oid] += 1
                    if "downloadFileName" in obj:
                        total_items += 1
                    for k in opt_fields:
                        if k in obj and obj[k] == "":
                            fail(f"[LINKS-EMPTY] Empty string for '{k}' in {p} ({oid})")
                    sha = obj.get("sha256")
                    if sha is not None:
                        if not isinstance(sha, str) or not sha_hex_re.match(sha):
                            fail(f"[LINKS-SHA] Invalid sha256 '{sha}' in {p} ({oid})")
                        else:
                            hashed_items += 1
                    url = obj.get("downloadUrl")
                    if url is not None:
                        if not isinstance(url, str) or not url.startswith("https://"):
                            fail(f"[LINKS-URL] Non-HTTPS downloadUrl in {p} ({oid}): {url}")
                        elif (
                            "archive.org" in url
                            or "support.microsoft.com" in url
                            or "download/details.aspx" in url
                            or url.lower().endswith((".html", ".htm"))
                        ):
                            fail(f"[LINKS-URL] Untrusted/HTML downloadUrl in {p} ({oid}): {url}")
                for v in obj.values():
                    walk(v)
            elif isinstance(obj, list):
                for it in obj:
                    walk(it)

        walk(data)

    dups = {k: v for k, v in ids.items() if v > 1}
    if dups:
        sample = list(dups.items())[:10]
        fail(f"[LINKS-DUP-ID] {len(dups)} duplicate IDs across links-*.json: {sample}")
    print(f"[OK] Checked links-*.json: {len(ids)} unique IDs, {hashed_items}/{total_items} items with valid SHA-256.")


def check_installation_steps() -> None:
    doc = json.load(open("config/installation-steps.json", encoding="utf-8"))
    steps = doc.get("steps") or []
    valid_statuses = set(doc.get("validStatuses") or [])
    valid_restarts = set(doc.get("validRestartModes") or [])
    step_ids = [s["id"] for s in steps]
    id_set = set(step_ids)
    if len(step_ids) != len(id_set):
        fail("[STEPS-DUP] Duplicate step IDs in config/installation-steps.json")

    adj = {sid: set() for sid in id_set}
    for s in steps:
        sid = s["id"]
        if valid_statuses and s.get("status") not in valid_statuses:
            fail(f"[STEPS-STATUS] Step {sid} has invalid status: {s.get('status')}")
        if valid_restarts and s.get("restart") not in valid_restarts:
            fail(f"[STEPS-RESTART] Step {sid} has invalid restart mode: {s.get('restart')}")
        rc = s.get("requirementChain") or {}
        for field in ("requires", "orderAfter", "orderBefore", "triggersAfter"):
            for ref in rc.get(field) or []:
                if ref not in id_set:
                    fail(f"[STEPS-REF] Step {sid} {field} references unknown step '{ref}'")
                elif field in ("requires", "orderAfter"):
                    adj[sid].add(ref)
        for cf in s.get("configFile") or []:
            cf_path = cf.get("path", "")
            if not cf_path or not os.path.isfile(cf_path):
                fail(f"[STEPS-FILE] Step {sid} configFile missing on disk: {cf_path}")

    # Cycle detection (3-color DFS)
    color = {k: 0 for k in adj}

    def dfs(u):
        color[u] = 1
        for v in adj[u]:
            if color[v] == 1:
                fail(f"[STEPS-CYCLE] Dependency cycle detected involving {u} -> {v}")
            elif color[v] == 0:
                dfs(v)
        color[u] = 2

    for k in adj:
        if color[k] == 0:
            dfs(k)
    print(f"[OK] Checked installation-steps.json: {len(steps)} steps, DAG acyclic, all configFile paths valid.")


def check_xml_and_ini_and_sql() -> None:
    xml_files = sorted(glob.glob("config/**/*.xml", recursive=True))
    for p in xml_files:
        try:
            ET.parse(p)
        except Exception as exc:
            fail(f"[XML-PARSE] Malformed XML in {p}: {exc}")
        txt = open(p, encoding="utf-8-sig").read()
        if 'Id="SETUP_REBOOT"' not in txt:
            fail(f"[XML-REBOOT] Missing SETUP_REBOOT='Never' in {p}")

    ini_files = sorted(glob.glob("config/sql/*.ini"))
    for p in ini_files:
        txt = open(p, encoding="utf-8-sig").read()
        if "ROLE=" in txt and "FEATURES=" in txt:
            fail(f"[INI-CONFLICT] Both ROLE= and FEATURES= set in {p}")

    opt_sqls = sorted(glob.glob("config/sql/opt-*.sql"))
    for p in opt_sqls:
        if p.endswith("opt-sharepoint-template.sql"):
            continue
        txt = open(p, encoding="utf-8-sig").read()
        if "$(" in txt:
            fail(f"[SQL-TPL] Unexpanded placeholder in {p}")
        if "show advanced options', 0" not in txt:
            fail(f"[SQL-ADV] Missing 'show advanced options', 0 reset in {p}")
        if "sys.dm_os_sys_memory" not in txt:
            fail(f"[SQL-MEM] Missing dynamic sys.dm_os_sys_memory sizing in {p}")
        if "singleserverfarm" in p and "IF 1 = 1" in txt:
            fail(f"[SQL-PUB] Farm profile {p} must not enable [public] msdb SQL Agent grants")
        if re.search(r"ALTER\s+DATABASE\s+\[?msdb\]?\s+SET\s+COMPATIBILITY_LEVEL", txt, re.I):
            fail(f"[SQL-MSDB] Profile {p} must not alter [msdb] compatibility level")

    cp_raw = open("scripts/sql/check_permissions.sql", "rb").read()
    if b"\r\n" not in cp_raw:
        fail("[SQL-CRLF] scripts/sql/check_permissions.sql must use CRLF")
    if b"ISNULL(IS_SRVROLEMEMBER" not in cp_raw or b"ServerCollation" not in cp_raw:
        fail("[SQL-PERM] scripts/sql/check_permissions.sql missing ISNULL or ServerCollation")

    print(f"[OK] Checked {len(xml_files)} XMLs, {len(ini_files)} SQL INIs, and {len(opt_sqls)} SQL opt profiles.")


def check_i18n_and_tooltips() -> None:
    en = json.load(open("config/languages/en-US.json", encoding="utf-8"))["strings"]
    pl = json.load(open("config/languages/pl-PL.json", encoding="utf-8"))["strings"]
    if set(en) != set(pl):
        fail(f"[I18N-PARITY] en-US vs pl-PL mismatch: {set(en) ^ set(pl)}")

    loc_files = sorted(glob.glob("config/languages/*.json"))
    placeholder_re = re.compile(r"\{\d+(?::[^}]+)?\}")
    named_ph_re = re.compile(r"\{[A-Za-z0-9_]+(?::[^}]+)?\}")
    en_placeholders = {k: sorted(placeholder_re.findall(v)) for k, v in en.items() if isinstance(v, str)}
    en_cats = en.get("Categories") or {}
    en_steps = en.get("Steps") or {}
    en_tooltips = en.get("Tooltips") or {}
    en_step_descs = en.get("StepDescriptions") or {}
    tips = json.load(open("config/tooltips.json", encoding="utf-8"))
    inst_steps = json.load(open("config/installation-steps.json", encoding="utf-8")).get("steps") or []
    inst_step_ids = {s["id"] for s in inst_steps}
    if set(en_tooltips) != set(tips):
        fail(f"[I18N-TOOLTIPS-REF] en-US Tooltips mismatch vs config/tooltips.json: {set(en_tooltips) ^ set(tips)}")
    if set(en_step_descs) != inst_step_ids:
        fail(f"[I18N-STEPDESC-REF] en-US StepDescriptions mismatch vs installation-steps.json: {set(en_step_descs) ^ inst_step_ids}")
    tt_placeholders = {k: sorted(placeholder_re.findall(v)) for k, v in en_tooltips.items() if isinstance(v, str)}
    sd_placeholders = {k: sorted(named_ph_re.findall(v)) for k, v in en_step_descs.items() if isinstance(v, str)}
    for p in loc_files:
        ds = json.load(open(p, encoding="utf-8")).get("strings") or {}
        miss = set(en) - set(ds)
        if miss:
            fail(f"[I18N-MISSING] {p} missing {len(miss)} keys (e.g. {sorted(miss)[:5]})")
        extra = set(ds) - set(en)
        if extra:
            fail(f"[I18N-EXTRA] {p} has {len(extra)} unexpected keys (e.g. {sorted(extra)[:5]})")
        empt = [k for k, v in ds.items() if isinstance(v, str) and v == ""]
        if empt:
            fail(f"[I18N-EMPTY] {p} has {len(empt)} empty values (e.g. {empt[:5]})")
        for k, exp_ph in en_placeholders.items():
            val = ds.get(k)
            if isinstance(val, str):
                got_ph = sorted(placeholder_re.findall(val))
                if got_ph != exp_ph:
                    fail(f"[I18N-PLACEHOLDER] {p} key '{k}' placeholder mismatch: expected {exp_ph}, got {got_ph}")
        for nested_name, en_nested in (("Categories", en_cats), ("Steps", en_steps), ("Tooltips", en_tooltips), ("StepDescriptions", en_step_descs)):
            loc_nested = ds.get(nested_name)
            if not isinstance(loc_nested, dict):
                fail(f"[I18N-NESTED] {p} missing dict '{nested_name}'")
                continue
            n_miss = set(en_nested) - set(loc_nested)
            if n_miss:
                fail(f"[I18N-NESTED-MISSING] {p} {nested_name} missing {len(n_miss)} keys (e.g. {sorted(n_miss)[:5]})")
            n_extra = set(loc_nested) - set(en_nested)
            if n_extra:
                fail(f"[I18N-NESTED-EXTRA] {p} {nested_name} has {len(n_extra)} unexpected keys (e.g. {sorted(n_extra)[:5]})")
            if nested_name in ("Categories", "Tooltips", "StepDescriptions"):
                n_empt = [k for k, v in loc_nested.items() if not isinstance(v, str) or v == ""]
                if n_empt:
                    fail(f"[I18N-NESTED-EMPTY] {p} {nested_name} has {len(n_empt)} empty values (e.g. {n_empt[:5]})")
                if nested_name == "Tooltips":
                    for tk, exp_ph in tt_placeholders.items():
                        tv = loc_nested.get(tk)
                        if isinstance(tv, str) and sorted(placeholder_re.findall(tv)) != exp_ph:
                            fail(f"[I18N-TOOLTIP-PH] {p} Tooltips['{tk}'] placeholder mismatch: expected {exp_ph}")
                elif nested_name == "StepDescriptions":
                    for sk, exp_ph in sd_placeholders.items():
                        sv = loc_nested.get(sk)
                        if isinstance(sv, str) and sorted(named_ph_re.findall(sv)) != exp_ph:
                            fail(f"[I18N-STEPDESC-PH] {p} StepDescriptions['{sk}'] placeholder mismatch: expected {exp_ph}")
            else:
                bad_steps = [
                    k for k, v in loc_nested.items()
                    if not isinstance(v, dict)
                    or not isinstance(v.get("Name"), str) or not v.get("Name")
                    or not isinstance(v.get("Phase"), str) or not v.get("Phase")
                ]
                if bad_steps:
                    fail(f"[I18N-STEPS-SCHEMA] {p} Steps has {len(bad_steps)} malformed/empty entries (e.g. {bad_steps[:5]})")

    # Verify static localization key references in scripts/
    key_pats = [
        re.compile(r'(?:Get-SPLocalizedString|Get-SPLocString|Get-SPUiText|\$Tr\.Invoke|\&\s*\$Tr|\&\s*\$T)\s*\(?\s*(?:-Key\s+)?["\']([A-Za-z0-9_.-]+)["\']'),
    ]
    for r, ds, fs in os.walk("scripts"):
        for f in fs:
            if not f.endswith(".ps1"):
                continue
            txt = open(os.path.join(r, f), encoding="utf-8-sig", errors="ignore").read()
            for pat in key_pats:
                for m in pat.finditer(txt):
                    k = m.group(1)
                    if len(k) > 2 and k[0].isupper() and k not in en:
                        fail(f"[I18N-REF] Unknown localization key '{k}' referenced in {os.path.join(r, f)}")

    # Check tooltips.json
    for k, v in tips.items():
        if not isinstance(v, dict) or not v.get("pl") or not v.get("en"):
            fail(f"[TOOLTIP] Entry '{k}' missing non-empty pl/en text")

    print(f"[OK] Checked {len(loc_files)} language files ({len(en)} top keys, {len(en_cats)} categories, {len(en_steps)} steps, {len(en_tooltips)} tooltips, {len(en_step_descs)} step descriptions).")


def check_secrets_and_hygiene() -> None:
    # Ensure no personal/lab secrets or obsolete public paths remain in tracked scripts/configs
    forbidden_global = [
        (re.compile(r"192\.168\.122\."), "hardcoded libvirt lab IP"),
        (re.compile(r"(?i)win2k12r2"), "hardcoded personal VM name"),
        (re.compile(r"(?i)C:\\Users\\Public\\sp_original_user\.txt"), "insecure Public sp_original_user.txt path"),
        (re.compile(r"(?i)C:\\Users\\Public\\sp_lab_daemon"), "insecure Public lab daemon path"),
    ]
    forbidden_lab = [
        (re.compile(r"q1!"), "hardcoded password in lab script/example"),
    ]

    scan_paths = []
    for root, ds, fs in os.walk("."):
        ds[:] = [d for d in ds if d not in (".git", "DL", "InstallersUnpacked", "logs", "__pycache__")]
        for f in fs:
            if f == "lab.local.json" or f == "validate_catalogs.py" or f == "SPInstaller.Tests.ps1":
                continue
            if f.endswith((".ps1", ".py", ".cmd", ".json", ".sql", ".xml", ".ini", ".yml")):
                fp = os.path.join(root, f)
                if fp.startswith("./config/state/"):
                    continue
                scan_paths.append(fp)

    for fp in scan_paths:
        txt = open(fp, encoding="utf-8-sig", errors="ignore").read()
        for pat, desc in forbidden_global:
            if pat.search(txt):
                fail(f"[SECRET-HYGIENE] Found {desc} in {fp}")
        if fp.endswith(("lab-bridge.py", "lab-watch.py", "lab.local.example.json")):
            for pat, desc in forbidden_lab:
                if pat.search(txt):
                    fail(f"[LAB-SECRET] Found {desc} in {fp}")

    print(f"[OK] Scanned {len(scan_paths)} files for hardcoded secrets & insecure paths.")


def check_changelog_and_version() -> None:
    ver_path = "config/version.json"
    cl_path = "doc/CHANGELOG.md"
    readme_path = "doc/README.md"
    if not os.path.isfile(ver_path):
        fail(f"[VERSION] Missing {ver_path}")
        return
    ver_doc = json.load(open(ver_path, encoding="utf-8"))
    ver = str(ver_doc.get("version") or "").strip()
    rdate = str(ver_doc.get("releaseDate") or "").strip()
    desc = str(ver_doc.get("description") or "").strip()
    if not re.match(r"^\d+\.\d+\.\d+$", ver):
        fail(f"[VERSION] Invalid SemVer version in {ver_path}: '{ver}'")
    if not re.match(r"^\d{4}-\d{2}-\d{2}$", rdate):
        fail(f"[VERSION] Invalid releaseDate in {ver_path}: '{rdate}'")
    if not desc:
        fail(f"[VERSION] Empty description in {ver_path}")

    root_mds = sorted(glob.glob("*.md"))
    if root_mds:
        fail(f"[DOC-LOCATION] Markdown files must reside in doc/, found in root: {root_mds}")

    if not os.path.isfile(cl_path):
        fail(f"[CHANGELOG] Missing {cl_path}")
        return
    cl_raw = open(cl_path, "rb").read()
    if cl_raw.startswith(b"\xef\xbb\xbf"):
        fail(f"[CHANGELOG-BOM] UTF-8 BOM found in {cl_path}")
    if b"\r\n" in cl_raw:
        fail(f"[CHANGELOG-CRLF] CRLF found in {cl_path}")
    cl_txt = cl_raw.decode("utf-8")
    ver_header_re = re.compile(rf"^##\s+\[{re.escape(ver)}\](?:\s|$)", re.M)
    if ver and not ver_header_re.search(cl_txt):
        fail(f"[CHANGELOG-SYNC] {cl_path} does not contain a '## [{ver}]' section matching {ver_path}")

    if not os.path.isfile(readme_path):
        fail(f"[README] Missing {readme_path}")
    else:
        readme_txt = open(readme_path, encoding="utf-8-sig").read()
        if "CHANGELOG.md" not in readme_txt:
            fail(f"[CHANGELOG-README] {readme_path} does not reference CHANGELOG.md")
        expected_cu_docs = [
            "CU-CHANGELOG-SPF2010.md",
            "CU-CHANGELOG-SPS2010.md",
            "CU-CHANGELOG-SPF2013.md",
            "CU-CHANGELOG-SPS2013.md",
            "CU-CHANGELOG-SPS2016.md",
            "CU-CHANGELOG-SPS2019.md",
            "CU-CHANGELOG-SPSSE.md",
        ]
        for cu_doc in expected_cu_docs:
            if not os.path.isfile(os.path.join("doc", cu_doc)):
                fail(f"[CU-CHANGELOG] Missing doc/{cu_doc}")
            if cu_doc not in readme_txt:
                fail(f"[CU-CHANGELOG-README] {readme_path} does not reference {cu_doc}")

    md_files = sorted(glob.glob("doc/**/*.md", recursive=True))
    local_file_uri_re = re.compile(r"\]\(file:///", re.I)
    fence_re = re.compile(r"```.*?```", re.S)
    inline_code_re = re.compile(r"`[^`\n]+`")
    md_link_re = re.compile(r"!?\[[^\]]*\]\(([^)]+)\)")
    for mp in md_files:
        mraw = open(mp, "rb").read()
        if mraw.startswith(b"\xef\xbb\xbf"):
            fail(f"[DOC-BOM] UTF-8 BOM found in {mp}")
        if b"\r\n" in mraw:
            fail(f"[DOC-CRLF] CRLF found in {mp}")
        mtxt = mraw.decode("utf-8")
        if local_file_uri_re.search(mtxt):
            fail(f"[DOC-LINK] Hardcoded local file:/// link found in {mp}")
        stripped = inline_code_re.sub("", fence_re.sub("", mtxt))
        for m in md_link_re.finditer(stripped):
            target = m.group(1).strip().split()[0]
            if not target or target.startswith(("http://", "https://", "mailto:", "#")):
                continue
            rel_part = target.split("#", 1)[0]
            if not rel_part:
                continue
            resolved = os.path.normpath(os.path.join(os.path.dirname(mp), rel_part))
            if not os.path.exists(resolved):
                fail(f"[DOC-BROKEN-LINK] Broken relative link '{target}' in {mp} -> {resolved}")

    print(f"[OK] Checked {cl_path}, {ver_path} (v{ver}, {rdate}), and {len(md_files)} Markdown docs in doc/ (0 broken links).")


def check_language_pack_lcid_and_proofing_consistency() -> None:
    """Guard against Hive 14-15 vs Hive 16 LCID drift (e.g. Serbian 3098/2074 vs 10266/9242)
    and ProofingCompanionMap key mismatches found in the 7-edition Stage 0 audit."""
    en_base_lcids = {}
    for lp_path in sorted(glob.glob("config/languages/*.json")):
        doc = json.load(open(lp_path, encoding="utf-8"))
        c = str(doc.get("culture") or "").strip().lower()
        if c and doc.get("lcid"):
            en_base_lcids[c] = int(doc["lcid"])
    if "bs-latn-ba" not in en_base_lcids or en_base_lcids["bs-latn-ba"] != 5146:
        fail(f"[LP-LCID] config/languages/bs-Latn-BA.json missing or wrong lcid: {en_base_lcids.get('bs-latn-ba')}")

    edition_catalogs = [
        ("SPF2010", "config/links-sp-fundation-2010.json", True),
        ("SPS2010", "config/links-sp-server-2010.json", True),
        ("SPF2013", "config/links-sp-fundation-2013.json", True),
        ("SPS2013", "config/links-sp-server-2013.json", True),
        ("SPS2016", "config/links-sp-server-2016.json", False),
        ("SPS2019", "config/links-sp-server-2019.json", False),
        ("SPSSE",   "config/links-sp-server-se.json", False),
    ]
    checked_items = 0
    for ed, cf, is_legacy_sr in edition_catalogs:
        if not os.path.isfile(cf):
            continue
        data = json.load(open(cf, encoding="utf-8"))
        items = data if isinstance(data, list) else (data.get("items") or data.get("downloads") or [])
        for it in items:
            cc = [str(x).strip().lower() for x in (it.get("cultureCodes") or [])]
            lcids = it.get("sharepointLcid") or []
            if len(cc) != 1 or not lcids:
                continue
            c = cc[0]
            if c not in en_base_lcids:
                continue
            exp = en_base_lcids[c]
            if is_legacy_sr and c == "sr-cyrl-cs":
                exp = 3098
            elif is_legacy_sr and c == "sr-latn-cs":
                exp = 2074
            elif (not is_legacy_sr) and c == "sr-cyrl-cs":
                exp = 10266
            elif (not is_legacy_sr) and c == "sr-latn-cs":
                exp = 9242
            checked_items += 1
            if lcids != [exp]:
                fail(f"[LP-LCID] {cf} ({it.get('id')}): culture '{c}' has sharepointLcid={lcids}, expected [{exp}] for {ed}")

    gui_txt = open("scripts/Start-SPInstallerGUI.ps1", encoding="utf-8-sig").read()
    m_hex = re.search(r"function Get-SP2013CultureHexLcid.*?\$explicitMap\s*=\s*@\{(.*?)\n\s*\}", gui_txt, re.S)
    if not m_hex:
        fail("[LP-HEX] Could not find Get-SP2013CultureHexLcid explicitMap in scripts/Start-SPInstallerGUI.ps1")
    else:
        hex_map = {k.lower(): v.upper() for k, v in re.findall(r'"([a-z0-9-]+)"\s*=\s*"([0-9A-Fa-f]{4})"', m_hex.group(1))}
        if hex_map.get("sr-latn-cs") != "081A" or hex_map.get("sr-cyrl-cs") != "0C1A":
            fail(f"[LP-HEX] Get-SP2013CultureHexLcid Serbian mapping must be 081A/0C1A (Hive 14-15), got {hex_map.get('sr-latn-cs')}/{hex_map.get('sr-cyrl-cs')}")

    cat_txt = open("scripts/modules/SPInstaller.Catalog.ps1", encoding="utf-8-sig").read()
    m_pmap = re.search(r"\$script:ProofingCompanionMap\s*=\s*@\{(.*?)\n\}", cat_txt, re.S)
    if not m_pmap:
        fail("[LP-PROOF] Could not find $script:ProofingCompanionMap in scripts/modules/SPInstaller.Catalog.ps1")
    else:
        pmap = {}
        for line in m_pmap.group(1).splitlines():
            mm = re.search(r'"([a-z0-9-]+)"\s*=\s*@\(([^)]+)\)', line)
            if mm:
                pmap[mm.group(1).lower()] = set(re.findall(r'"([a-z0-9-]+)"', mm.group(2)))
        if "sr-latn-cs" not in pmap or not {"hr-hr", "sr-cyrl-cs"}.issubset(pmap["sr-latn-cs"]):
            fail(f"[LP-PROOF] ProofingCompanionMap missing sr-latn-cs companions (hr-hr, sr-cyrl-cs): {pmap.get('sr-latn-cs')}")
        if "sr-cyrl-cs" not in pmap:
            fail("[LP-PROOF] ProofingCompanionMap missing sr-cyrl-cs key")
        for k, vals in pmap.items():
            if k != "bs-latn-ba" and "bs-latn-ba" in vals:
                fail(f"[LP-PROOF] ProofingCompanionMap['{k}'] must not map bs-latn-ba proofing onto non-Bosnian culture")

    print(f"[OK] Checked Language Pack LCID & Proofing consistency across 7 editions ({checked_items} catalog items).")


def check_license_override_hygiene() -> None:
    ovr_path = "config/license-override.ini"
    if not os.path.isfile(ovr_path):
        fail(f"[LIC-OVR] Missing {ovr_path}")
        return
    raw = open(ovr_path, "rb").read()
    if raw.startswith(b"\xef\xbb\xbf"):
        fail(f"[LIC-OVR-BOM] UTF-8 BOM found in {ovr_path}")
    if b"\r\n" in raw:
        fail(f"[LIC-OVR-CRLF] CRLF found in {ovr_path}")
    txt = raw.decode("utf-8")
    has_commented = False
    for ln in txt.splitlines():
        s = ln.strip()
        if not s:
            continue
        if s.startswith(("#", ";")):
            if "ALLOW_UNSUPPORTED_LICENSE_VARIANTS = I_ACCEPT_FULL_LICENSE_RESPONSIBILITY" in s:
                has_commented = True
            continue
        if re.match(r"^ALLOW_UNSUPPORTED_LICENSE_VARIANTS\s*=", s):
            fail(f"[LIC-OVR-UNLOCKED] {ovr_path} must remain commented out by default in repository, found active line: {s}")
    if not has_commented:
        fail(f"[LIC-OVR-TEMPLATE] {ovr_path} missing commented template line '# ALLOW_UNSUPPORTED_LICENSE_VARIANTS = I_ACCEPT_FULL_LICENSE_RESPONSIBILITY'")

    state_ps1 = open("scripts/modules/SPInstaller.State.ps1", encoding="utf-8-sig").read()
    m_pwd = re.search(r"\$script:SPLicenseOverrideUnlockPassword\s*=\s*'([^']+)'", state_ps1)
    if not m_pwd or not m_pwd.group(1):
        fail("[LIC-OVR-PWD] Missing $script:SPLicenseOverrideUnlockPassword in scripts/modules/SPInstaller.State.ps1")
        return
    unlock_pwd = m_pwd.group(1)
    doc_check_files = sorted(glob.glob("doc/**/*", recursive=True) + glob.glob("config/licenses/**/*", recursive=True) + [ovr_path])
    for df in doc_check_files:
        if not os.path.isfile(df):
            continue
        dtxt = open(df, encoding="utf-8-sig", errors="ignore").read()
        if unlock_pwd in dtxt:
            fail(f"[LIC-OVR-DOC-LEAK] Unlock password must NOT appear in documentation/config file: {df}")

    print(f"[OK] Checked {ovr_path} (locked by default) and verified unlock password is absent from docs/licenses.")


def main() -> int:
    check_json_files()
    check_links_catalogs()
    check_language_pack_lcid_and_proofing_consistency()
    check_installation_steps()
    check_xml_and_ini_and_sql()
    check_i18n_and_tooltips()
    check_secrets_and_hygiene()
    check_changelog_and_version()
    check_license_override_hygiene()

    if errors:
        print(f"\n[FAILED] {len(errors)} validation error(s) found:", file=sys.stderr)
        for e in errors:
            print(f"  - {e}", file=sys.stderr)
        return 1
    print("\n[PASS] All catalog, XML, INI, SQL, i18n, tooltip, and hygiene checks passed!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
