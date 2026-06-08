/**
 * [기능 요약]
 * - 설정 파일(config.json) 관리 웹 서버
 * - 포트 3000에서 실행
 * - config.json 읽기/쓰기 API 제공
 * - 웹 UI 제공 (config-ui.html)
 */

import express from 'express';
import * as fs from 'fs';
import * as path from 'path';

const app = express();
const PORT = 3000;
const CONFIG_FILE = path.resolve('config.json');

// 미들웨어
app.use(express.json());
app.use(express.static(path.resolve('.')));

// ===== API: config.json 읽기 =====
app.get('/api/config', (req, res) => {
  try {
    if (!fs.existsSync(CONFIG_FILE)) {
      return res.json({});
    }
    const config = JSON.parse(fs.readFileSync(CONFIG_FILE, 'utf-8'));
    res.json(config);
  } catch (err) {
    console.error('❌ config.json 읽기 실패:', err);
    res.status(500).json({ error: String(err) });
  }
});

// ===== API: config.json 저장 =====
app.post('/api/config', (req, res) => {
  try {
    const config = req.body;
    fs.writeFileSync(CONFIG_FILE, JSON.stringify(config, null, 2), 'utf-8');
    console.log('✅ config.json 저장 완료:', config);
    res.json({ success: true, message: '설정이 저장되었습니다.' });
  } catch (err) {
    console.error('❌ config.json 저장 실패:', err);
    res.status(500).json({ error: String(err) });
  }
});

// ===== 서버 시작 =====
app.listen(PORT, () => {
  console.log(`\n✅ 설정 서버 실행 중: http://localhost:${PORT}/config-ui.html\n`);
});
