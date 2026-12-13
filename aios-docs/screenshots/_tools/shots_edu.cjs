// Ảnh màn hình TL3 "Hướng dẫn Bản Giáo dục" – DỮ LIỆU MẪU của mock_edu.py (cổng 8098) qua vite.docs.config.mjs (cổng 5175).
//   node shots_edu.cjs <thư mục ra> [tên ảnh ...]      (cần playwright-core và Chromium của Playwright)
const { chromium } = require('playwright-core');
const path = require('path');
const OUT = process.argv[2];
const only = process.argv.slice(3);
const BASE = 'http://127.0.0.1:5175';
const exe = path.join(process.env.HOME, '.cache/ms-playwright/chromium-1148/chrome-linux/chrome');
const USERS = {
  admin: ['1001', 'Nguyễn Văn An', 'AD001', 'admin'],
  gv: ['2001', 'Lê Thị Hồng Nhung', 'GV012', 'active'],
  gs: ['2002', 'Trần Minh Khoa', 'GV011', 'active'],
  sv: ['3001', 'Đỗ Gia Huy', 'SV28001', 'shared'],
  sv9: ['3009', 'Đặng Quang Vinh', 'SV28009', 'shared'],
};
const L1 = '261_71ITDS30203_01';
let browser;
async function page(who) {
  const [id, name, owner, role] = USERS[who];
  const ctx = await browser.newContext({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1.5, locale: 'vi-VN', timezoneId: 'Asia/Ho_Chi_Minh' });
  await ctx.addInitScript((kv) => { if (!sessionStorage.getItem('_init')) { sessionStorage.setItem('_init', 1); sessionStorage.setItem('tara_web_notice', '1');
    for (const [k, v] of Object.entries(kv)) localStorage.setItem(k, v); } },
  { shot_web: '1', tara_theme: 'light', tara_token: id, tara_model: 'qwen3:32b',
    tara_user: JSON.stringify({ userId: id, ownerId: owner, userName: name, userRole: role, userOrg: 'Khoa Công nghệ Thông tin (mẫu)' }) });
  const p = await ctx.newPage();
  p.on('pageerror', e => console.log('PAGEERROR', e.message));
  p.on('console', m => { if (m.type() === 'error') console.log('CONSOLE', m.text().slice(0, 200)); });
  return p;
}
const go = async (p, url) => { await p.goto(BASE + url, { waitUntil: 'networkidle' }); await p.waitForTimeout(1200); };
const shot = (p, n) => p.screenshot({ path: path.join(OUT, n + '.png') });
const jobs = {
  async tl3_01_my_classes() { const p = await page('sv'); await go(p, '/edu?tab=mine'); await shot(p, 'tl3_01_my_classes'); },
  async tl3_02_register() { const p = await page('sv9'); await go(p, '/edu?tab=register');
    await p.getByRole('button', { name: /Khoa học dữ liệu/ }).first().click(); await p.waitForTimeout(1000);
    await p.getByText('261_71ITDS30203_01', { exact: true }).click(); await p.waitForTimeout(800); await shot(p, 'tl3_02_register'); },
  async tl3_03_timetable() { const p = await page('sv'); await go(p, '/edu?tab=timetable'); await shot(p, 'tl3_03_timetable'); },
  async tl3_04_assignments() { const p = await page('gv'); await go(p, `/edu/class/${L1}`); await shot(p, 'tl3_04_assignments'); },
  async tl3_05_ai_grade() {
    const p = await page('gv'); await go(p, `/edu/class/${L1}`);
    await p.getByRole('button', { name: 'Bài nộp, chấm điểm' }).first().click(); await p.waitForTimeout(1500);
    await p.getByRole('button', { name: /SV28002/ }).click(); await p.waitForTimeout(800);
    await shot(p, 'tl3_05_ai_grade');
  },
  async tl3_06_student_assignment() { const p = await page('sv'); await go(p, `/edu/class/${L1}`); await shot(p, 'tl3_06_student_assignment'); },
  async tl3_07_exams() { const p = await page('gv'); await go(p, `/edu/class/${L1}?tab=exams`); await shot(p, 'tl3_07_exams'); },
  async tl3_08_gradebook() { const p = await page('gv'); await go(p, `/edu/class/${L1}?tab=grades`); await shot(p, 'tl3_08_gradebook'); },
  async tl3_09_graduation() { const p = await page('gs'); await go(p, '/edu?tab=graduation'); await shot(p, 'tl3_09_graduation'); },
  async tl3_10_devops() { const p = await page('sv'); await go(p, '/edu?tab=devops'); await shot(p, 'tl3_10_devops'); },
  async tl3_11_archive() {
    const p = await page('gv'); await go(p, '/edu?tab=archive');
    await p.getByRole('button', { name: 'Thư mục SV (Sinh viên, Projects)' }).click(); await p.waitForTimeout(800);
    await p.getByRole('button', { name: 'Sinh viên', exact: true }).click(); await p.waitForTimeout(600);
    await p.getByRole('button', { name: '3001', exact: true }).click(); await p.waitForTimeout(600);
    await p.getByRole('button', { name: 'Quizz', exact: true }).click(); await p.waitForTimeout(600);
    await shot(p, 'tl3_11_archive');
  },
  async tl3_12_manage() { const p = await page('gs'); await go(p, '/edu?tab=manage');
    const sel = p.locator('select').filter({ hasText: 'Chọn môn' });
    await sel.selectOption(await sel.locator('option', { hasText: '71ITDS30203' }).getAttribute('value')); await p.waitForTimeout(1500); await shot(p, 'tl3_12_manage'); },
  async tl3_13_admin() { const p = await page('admin'); await go(p, '/edu?tab=admin'); await shot(p, 'tl3_13_admin'); },
  // Trợ lý AI lập trình (/agents) của giảng viên: cần mock_edu.py chạy trên mã có agent_gateway, Vite từ ~/ai-work-edu
  async tl3_14_agents() { const p = await page('gv'); await go(p, '/agents'); await p.waitForTimeout(1500); await shot(p, 'tl3_14_agents'); },
};
(async () => {
  browser = await chromium.launch({ executablePath: exe });
  for (const [n, fn] of Object.entries(jobs)) {
    if (only.length && !only.includes(n)) continue;
    try { await fn(); console.log('ok', n); } catch (e) { console.log('LỖI', n, e.message.split('\n')[0]); }
  }
  await browser.close();
})();
