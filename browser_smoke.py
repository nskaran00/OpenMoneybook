#!/usr/bin/env python3
"""
OpenMoneybook v1.35 — Reproducible Headless Chromium Smoke Test
Run with: python3 tests/browser_smoke.py
Requires: selenium + Chrome/Chromium installed locally.
"""
import os, re, time, json
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
with open(os.path.join(ROOT, "Index.html"), "r", encoding="utf-8") as f:
    raw_html = f.read()

offline_html = re.sub(r'<link[^>]+href=["\']https?://[^"\']+["\'][^>]*>', '', raw_html)
offline_html = re.sub(r'<script[^>]+src=["\']https?://[^"\']+["\'][^>]*>\s*</script>', '', offline_html)

opts = Options()
opts.add_argument("--headless=new")
opts.add_argument("--no-sandbox")
opts.add_argument("--disable-dev-shm-usage")
opts.add_argument("--disable-gpu")
opts.add_argument("--window-size=1440,900")

driver = webdriver.Chrome(options=opts)
try:
    driver.get("about:blank")
    fid = driver.execute_cdp_cmd("Page.getFrameTree", {})["frameTree"]["frame"]["id"]
    driver.execute_cdp_cmd("Page.setDocumentContent", {"frameId": fid, "html": offline_html})
    time.sleep(1.4)
    res = driver.execute_script("""
      const bootErr = getComputedStyle(document.getElementById('bootErrorBanner')).display !== 'none';
      const version = document.getElementById('appVersionBadge')?.textContent?.trim();
      switchTab('settings');
      syncCurrencyLockUI();
      const ccyLockedWithData = document.getElementById('cfgCurrency').disabled === true;
      document.getElementById('cfgCurrencyUnlockCheck').checked = true;
      syncCurrencyLockUI();
      const ccyUnlockedByCheckbox = document.getElementById('cfgCurrency').disabled === false;
      runDataHealthCheck();
      const healthText = document.getElementById('dataHealthResults')?.textContent || '';
      return {
        bootErr, version, ccyLockedWithData, ccyUnlockedByCheckbox,
        hasConservationPass: healthText.includes('Account Balance Conservation Check passed')
      };
    """)
    print("BROWSER SMOKE:", json.dumps(res, indent=2))
    # Verify clicking edit icon on Categories opens #renameModal and renames cleanly
    rename_res = driver.execute_script("""
      if (typeof switchTab === 'function') switchTab('settings');
      const editBtn = document.querySelector('#chipCategories .chip-edit, [data-action="cascade-rename"][data-kind="Categories"]');
      if (!editBtn) return { foundBtn: false };
      editBtn.click();
      const modal = document.getElementById('renameModal');
      const openOk = Boolean(modal && modal.style.display === 'flex');
      const oldV = document.getElementById('renameOldVal') ? document.getElementById('renameOldVal').value : '';
      if (document.getElementById('renameNewVal')) document.getElementById('renameNewVal').value = oldV + ' Renamed';
      if (typeof executeCascadingRename === 'function') executeCascadingRename();
      const closedOk = Boolean(modal && modal.style.display === 'none');
      const stackedOk = !document.getElementById('cfgUiMode').closest('.grid-2');
      return { foundBtn: true, openOk, closedOk, stackedOk, oldV };
    """)
    print("RENAME MODAL SMOKE:", json.dumps(rename_res, indent=2))
    assert rename_res.get("foundBtn") and rename_res.get("openOk") and rename_res.get("closedOk") and rename_res.get("stackedOk")
    assert not res["bootErr"] and res["version"] == "v1.37"
    # NEW-01 Regression Gate: Press Enter on #navItemSplits & verify zero SEVERE console errors
    nav_el = driver.find_element(By.ID, "navItemSplits")
    driver.execute_script("arguments[0].focus();", nav_el)
    nav_el.send_keys(Keys.ENTER)
    time.sleep(0.2)
    splits_active = driver.execute_script("return document.getElementById('tab-splits').classList.contains('active');")
    severe_logs = [l for l in driver.get_log("browser") if l.get("level") == "SEVERE"]
    print("KEYBOARD NAV SMOKE:", json.dumps({"splitsActive": splits_active, "severeConsoleCount": len(severe_logs)}))
    assert splits_active, "Pressing Enter on #navItemSplits did not activate Splits tab!"
    assert len(severe_logs) == 0, f"Found SEVERE browser console errors: {severe_logs}"
    assert res["ccyLockedWithData"] and res["ccyUnlockedByCheckbox"] and res["hasConservationPass"]

    # AUD-03 DOM-XSS Gate: malicious member name in SplitGroups must NOT inject DOM nodes
    xss_res = driver.execute_script("""
      configMap.SplitGroups = [{ name: 'Trip', members: ['Alice', '</option><img id="xssProbe" src="x">'] }];
      populateSplitModalDropdowns();
      return { xssInjected: Boolean(document.getElementById('xssProbe')) };
    """)
    print("DOM-XSS SMOKE:", json.dumps(xss_res))
    assert not xss_res["xssInjected"], "AUD-03 DOM-XSS regression detected in populateSplitModalDropdowns!"

    # AUD-10 WCAG 2.2 AA Gate: 0 unlabeled buttons & 0 unlabeled form inputs
    wcag_res = driver.execute_script("""
      const btns = Array.from(document.querySelectorAll('button'));
      const unlabeledButtons = btns.filter(b => !(b.textContent || '').trim() && !b.getAttribute('aria-label') && !b.getAttribute('aria-labelledby')).length;
      const inputs = Array.from(document.querySelectorAll('input:not([type="hidden"]), select, textarea'));
      const inputsWithoutLabel = inputs.filter(el => {
        if (el.getAttribute('aria-label') || el.getAttribute('aria-labelledby')) return false;
        if (el.closest('label')) return false;
        if (el.id && document.querySelector('label[for="' + CSS.escape(el.id) + '"]')) return false;
        return true;
      }).length;
      return { totalButtons: btns.length, unlabeledButtons, totalInputs: inputs.length, inputsWithoutLabel };
    """)
    print("WCAG SMOKE:", json.dumps(wcag_res))
    assert wcag_res["unlabeledButtons"] == 0, f"Unlabeled buttons found: {wcag_res}"
    assert wcag_res["inputsWithoutLabel"] == 0, f"Unlabeled inputs found: {wcag_res}"

    # NEW-05: Multi-Viewport Responsive & Integrity Alert Suite (Desktop, Tablet, Mobile, Small Mobile)
    viewports = [
        ("Desktop", 1440, 900),
        ("Tablet", 768, 1024),
        ("Mobile", 390, 844),
        ("SmallMobile", 320, 568),
    ]
    for vp_name, vp_w, vp_h in viewports:
        driver.set_window_size(vp_w, vp_h)
        time.sleep(0.2)
        vp_res = driver.execute_script("""
          db.Investments = [];
          db.Liabilities = [];
          db.Accounts = [
            { AccountID: 'DUP1', AccountName: 'Checking', Type: 'Bank', InitialBalance: 100, IsLiquid: true },
            { AccountID: 'DUP2', AccountName: 'checking ', Type: 'Bank', InitialBalance: 200, IsLiquid: true }
          ];
          db.Transactions = [{ TransactionID: 'U1', Date: '2026-02-01', Type: 'TRANSFER', Amount: 50, SourceAccount: 'Missing', DestinationAccount: 'Checking' }];
          if (typeof switchTab === 'function') switchTab('dashboard');
          refreshUI();
          const t = getGlobalTotals();
          const insightText = (document.getElementById('healthInsightsList') || document.body).innerText || '';
          const overflow = document.documentElement.scrollWidth - window.innerWidth;
          return {
            netWorth: t.netWorth,
            unassigned: t.unassignedBalance,
            dupCount: (t.duplicateAccounts || []).length,
            hasUnassignedAlert: insightText.includes('Unassigned Account Balance'),
            hasDupAlert: insightText.includes('Duplicate Account Rows Detected'),
            overflow: overflow
          };
        """)
        vp_logs = [l for l in driver.get_log("browser") if l.get("level") == "SEVERE"]
        print(f"VIEWPORT SMOKE [{vp_name} {vp_w}x{vp_h}]:", json.dumps(vp_res), f"SEVERE={len(vp_logs)}")
        assert vp_res["netWorth"] == 300, f"{vp_name}: Expected netWorth 300, got {vp_res}"
        assert vp_res["unassigned"] == -50, f"{vp_name}: Expected unassigned -50"
        assert vp_res["dupCount"] == 1, f"{vp_name}: Expected dupCount 1"
        assert vp_res["hasUnassignedAlert"] and vp_res["hasDupAlert"], f"{vp_name}: Missing integrity alerts"
        assert len(vp_logs) == 0, f"{vp_name}: Severe console errors: {vp_logs}"

    print("ALL BROWSER SMOKE ASSERTIONS PASSED (4 VIEWPORTS)!")
finally:
    driver.quit()
