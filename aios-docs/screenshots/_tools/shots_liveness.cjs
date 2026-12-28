// Ảnh Liveness cho TL1, TL2: node shots_liveness.cjs <thư mục ra> (cần mock_liveness.py cổng 8098, Vite vite.docs.config.mjs cổng 5175).
// Màn hình quét FaceID: camera là hình vẽ minh họa, kênh /ws/auth trả đúng câu hướng dẫn của identity/faceid.py. Không có người thật.
const { chromium } = require(process.env.PLAYWRIGHT || 'playwright');
const fs = require('node:fs'), path = require('node:path');
const OUT = process.argv[2], BASE = 'http://127.0.0.1:5175';
const SESS = JSON.parse(fs.readFileSync(path.join(__dirname, 'sess.json')));
const KHOA = { ...SESS, tara_token: '1101', tara_user: JSON.stringify({ userId: '1101', ownerId: 'NV011', userName: 'Trần Minh Khoa', userRole: 'member', userOrg: 'AI-TECH Center - Vanlang University' }) };
(async () => {
  const b = await chromium.launch();
  const page = async (ls, h = 900) => {
    const ctx = await b.newContext({ viewport: { width: 1440, height: h }, deviceScaleFactor: 1.5, locale: 'vi-VN', timezoneId: 'Asia/Ho_Chi_Minh' });
    await ctx.addInitScript(kv => { for (const [k, v] of Object.entries(kv)) localStorage.setItem(k, v); sessionStorage.setItem('tara_web_notice', '1'); }, ls);
    const p = await ctx.newPage(); p.on('pageerror', e => console.log('ERR', e.message)); return p;
  };
  // 1. Người dùng đang bị bắt buộc Liveness: bước há miệng, bước quay mặt
  for (const [name, msg, pose] of [
    ['mouth', { challenge: 'OPEN_MOUTH', step: 1, steps: 2, message: 'Bước 1/2: Nhìn thẳng, há miệng to và giữ tới khi được nhắc ngậm lại.' }, 'mouth'],
    ['turn', { challenge: 'TURN_RIGHT', step: 2, steps: 2, message: 'Bước 2/2: Từ từ quay mặt sang bên phải của bạn.' }, 'turn']]) {
    const p = await page({ shot_web: '1' });
    await p.addInitScript(pose => {
      navigator.mediaDevices.getUserMedia = async () => {
        const c = document.createElement('canvas'); c.width = 640; c.height = 480; const g = c.getContext('2d');
        const el = (x, y, rx, ry, f) => { g.fillStyle = f; g.beginPath(); g.ellipse(x, y, rx, ry, 0, 0, 7); g.fill(); };
        const draw = () => {
          const bg = g.createLinearGradient(0, 0, 0, 480); bg.addColorStop(0, '#13245a'); bg.addColorStop(1, '#3a5a86'); g.fillStyle = bg; g.fillRect(0, 0, 640, 480);
          const k = pose === 'turn' ? 34 : 0;      // hình gốc chưa lật gương: quay sang phải của người dùng là sang trái hình gốc
          el(320, 520, 170, 130, '#64748b'); el(320, 225, 100, 132, '#deb494');
          el(280 - k, 195, 10, 10, '#282828'); el(360 - k, 195, k ? 8 : 10, 10, '#282828');
          el(320 - k * 1.5, 232, 9, 14, '#c99a78');
          if (pose === 'mouth') { el(320, 298, 32, 34, '#a53c3c'); el(320, 300, 25, 27, '#3b0f12'); }
          else { g.strokeStyle = '#a53c3c'; g.lineWidth = 6; g.beginPath(); g.arc(320 - k, 262, 34, .5, 2.6); g.stroke(); }
          requestAnimationFrame(draw);
        }; draw(); return c.captureStream(15);
      };
    }, pose);
    await p.routeWebSocket(/\/ws\/auth/, ws => ws.onMessage(m => { if (String(m).includes('verify_faceid')) ws.send(JSON.stringify({ status: 'LIVENESS', ...msg })); }));
    await p.route('**/api/auth/login', r => r.fulfill({ json: { status: 'REQUIRE_FACEID', message: 'Quản trị viên yêu cầu tài khoản này xác thực FaceID bằng Liveness (kiểm tra người thật) ở mỗi lần đăng nhập.' } }));
    await p.goto(BASE + '/'); const pc = p.locator('input[type=password]').first(); await pc.fill('123456'); await pc.press('Enter');
    await p.getByText(msg.message).waitFor({ timeout: 12000 }); await p.waitForTimeout(800);
    await p.locator('div.max-w-sm').first().screenshot({ path: `${OUT}/${name}.png` }); console.log('ok', name); await p.context().close();
  }
  // 2. Quản trị viên: trước và sau khi bật
  {
    const p = await page(SESS); p.on('dialog', d => { console.log('hộp xác nhận:', d.message()); d.accept(); });
    await p.goto(BASE + '/identity'); await p.getByPlaceholder(/Họ tên, mã nhân sự/).fill('Trần Minh'); await p.locator('table').getByText('Trần Minh Khoa').first().click({ timeout: 12000 });
    const btn = p.getByRole('button', { name: 'Bật Liveness' }); await btn.waitFor(); await btn.scrollIntoViewIfNeeded();
    const card = p.locator('section,div').filter({ has: p.getByText('Ảnh FaceID trong hồ sơ', { exact: true }) }).filter({ has: btn }).last();
    await p.waitForTimeout(600); await card.screenshot({ path: `${OUT}/admin_off.png` });
    await btn.click(); await p.waitForTimeout(800);
    const pass = p.locator('input[type=password]').last(); await pass.waitFor(); await p.screenshot({ path: `${OUT}/stepup.png` });
    await pass.fill('123456'); await pass.press('Enter');
    await p.getByRole('button', { name: 'Đã tin tưởng, tắt Liveness' }).waitFor(); await p.waitForTimeout(500);
    await p.getByText('Ảnh FaceID trong hồ sơ', { exact: true }).evaluate(e => { e.scrollIntoView({ block: 'start' }); });
    await p.waitForTimeout(500); await p.screenshot({ path: `${OUT}/admin_on_full.png` }); console.log('ok admin');
  }
  // 3. Người dùng đang bị bắt buộc: Hồ sơ của tôi
  {
    const p = await page(KHOA); await p.goto(BASE + '/identity');
    const n = p.getByText('Quản trị viên yêu cầu bạn xác thực FaceID bằng Liveness'); 
    await p.getByText('Hồ sơ của tôi').first().click().catch(() => {}); await n.waitFor(); await p.waitForTimeout(600);
    const card = p.locator('section,div').filter({ has: p.getByText('Ảnh FaceID trong hồ sơ', { exact: true }) }).filter({ has: n }).last();
    await card.screenshot({ path: `${OUT}/self.png` }); console.log('ok self');
  }
  await b.close();
})().catch(e => { console.error('FAIL', e.message); process.exit(1); });
