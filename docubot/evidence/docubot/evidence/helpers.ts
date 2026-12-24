// Page helpers for the evidence chapter: the parts no docubot driver method covers yet.
import type { Page } from '@playwright/test';
import { pollUntil, reloadAppRoot, waitForAngular } from 'docubot';

/** A full page load, returned once the app has started (on a busy box that takes minutes). */
export async function freshApp(page: Page): Promise<void> {
  await reloadAppRoot(page);
  await page.locator('body.state-wait, body.app-loader-body').first().waitFor({ state: 'detached', timeout: 180_000 });
  await page.locator('[title="Playbook Logs"], [title="Click to see Executed Playbook Logs"]').first().waitFor({ state: 'visible', timeout: 90_000 });
  await waitForAngular(page);
}

/** The selected run as the logs panel shows it. The status is the first match after the name: a run can be named "Failed ...". */
async function shownRun(page: Page): Promise<{ name: string; status: string }> {
  return page.locator('#mySidenav .running-playbook-designer-container').first().evaluate((root) => {
    const lines = (root as HTMLElement).innerText.split('\n').map((l) => l.trim()).filter(Boolean);
    return { name: lines[0] ?? '', status: lines.slice(1).find((l) => /^(FINISHED|FAILED|RUNNING|AWAITING|INCIPIENT|PAUSED)/i.test(l)) ?? '' };
  });
}

/** Show one archived run in the open logs panel, through the panel's own row-click call: the panel has no search, and
 * paging a long history is slow. The address takes no /api prefix (the panel adds it). */
export async function showRun(page: Page, pk: string, name: string): Promise<{ name: string; status: string }> {
  await page.locator('#mySidenav div.rcard[data-ng-repeat]').first().waitFor({ state: 'visible', timeout: 120_000 });
  const iri = `/wf/api/historical-workflows/${pk}/`;
  const problem = await page.evaluate((a) => {
    const el = document.querySelector('[data-ng-controller="RunningPlaybookCtl"]') ?? document.querySelector('#mySidenav');
    const ng = (window as unknown as { angular?: { element(n: Element): { scope?(): unknown } } }).angular;
    const scope = (el && ng?.element(el).scope?.()) as { showRunningDetails?(id: string, r: Record<string, unknown>): void; $apply?(fn: () => void): void } | null;
    if (typeof scope?.showRunningDetails !== 'function') return 'the logs panel is not open';
    scope.$apply?.(() => scope.showRunningDetails!(a.iri, { '@id': a.iri, name: a.name, status: 'finished' }));
    return '';
  }, { iri, name });
  if (problem) throw new Error(problem);
  return pollUntil(`the run "${name}" shows in the logs panel`, async () => {
    const r = await shownRun(page).catch(() => null);
    return r?.name.includes(name) ? r : null;
  }, { timeoutMs: 120_000, intervalMs: 2_000 });
}

/** Do `fn` with the record view's zero-size value inputs marked hidden: they paint nothing, and the picture check reads them as
 * text without contrast. */
export async function withoutZeroSizeInputs(page: Page, fn: () => Promise<void>): Promise<void> {
  await page.evaluate(() => document.querySelectorAll<HTMLInputElement>('input[type="text"]:not([aria-hidden])').forEach((el) => {
    const r = el.getBoundingClientRect();
    if (!r.width && !r.height) { el.setAttribute('aria-hidden', 'true'); el.dataset.evidenceZero = '1'; }
  }));
  try { await fn(); } finally {
    await page.evaluate(() => document.querySelectorAll('input[data-evidence-zero]').forEach((el) => { el.removeAttribute('aria-hidden'); el.removeAttribute('data-evidence-zero'); })).catch(() => undefined);
  }
}

