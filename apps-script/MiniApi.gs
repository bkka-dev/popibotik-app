// В начале существующей функции doPost(e) добавь:
// if (e.parameter.mini === '1') return miniRequest_(e);
function miniUser_(raw) {
  const fields = Object.create(null);
  for (const pair of String(raw || '').split('&')) {
    const i = pair.indexOf('=');
    if (i < 1) throw Error('auth');
    const key = decodeURIComponent(pair.slice(0,i));
    if (Object.prototype.hasOwnProperty.call(fields,key)) throw Error('auth');
    fields[key] = decodeURIComponent(pair.slice(i+1).replace(/\+/g,' '));
  }
  const hash = fields.hash;
  delete fields.hash;
  const body = Object.keys(fields).sort().map(k => k+'='+fields[k]).join('\n');
  const bytes = s => Utilities.newBlob(s).getBytes();
  const sign = Utilities.computeHmacSha256Signature;
  const secret = sign(bytes(props.getProperty('TOKEN')),bytes('WebAppData'));
  const proof = sign(bytes(body),secret).map(b => ('0'+(b&255).toString(16)).slice(-2)).join('');
  const age = Date.now()/1000 - Number(fields.auth_date);
  if (proof !== hash || !Number.isFinite(age) || age < -60 || age > 3600) throw Error('auth');
  const user = JSON.parse(fields.user);
  if (![props.getProperty('user1'),props.getProperty('user2')].includes(String(user.id))) throw Error('auth');
  return user;
}

function miniRequest_(e) {
  const json = obj => ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
  let req, user;
  try {
    req = JSON.parse(e.postData.contents);
    user = miniUser_(req.auth);
  } catch (_) { return json({error:'Открой приложение заново из чата с привязанного аккаунта.'}); }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(12000)) return json({error:'Бот занят. Попробуй ещё раз.'});
  try {
    const sheet = SpreadsheetApp.openById(props.getProperty('BOOK')).getSheets()[0];
    const rows = sheet.getDataRange().getDisplayValues();
    const day = Utilities.formatDate(new Date(),'Asia/Tashkent','yyyy-MM-dd');
    const value = String(req.text || '').trim();
    if (['place','wish','mood'].includes(req.action)) {
      if (!value || value.length > 400) return json({error:'Введи от 1 до 400 символов.'});
      const dup = req.action === 'place' && rows.some(r=>r[0]==='place' && r[4].toLowerCase()===value.toLowerCase());
      if (!dup) {
        const idx = req.action === 'mood' ? rows.findIndex(r=>r[0]==='mood' && r[1]===String(user.id) && r[2]===day) : -1;
        sheet.getRange(idx<0 ? rows.length+1 : idx+1,1,1,6).setNumberFormat('@')
          .setValues([[req.action,String(user.id),day,"'"+user.first_name,"'"+value,'']]);
      }
    } else if (req.action === 'done') {
      const row = Number.isInteger(req.row) && rows[req.row-1];
      if (!row || row[0]!=='wish' || row[4]!==value) return json({error:'Список изменился. Обнови вкладку.'});
      sheet.getRange(req.row,6).setValue('да');
    } else if (req.action !== 'list') return json({error:'Неизвестная команда.'});
    if (req.action !== 'list') SpreadsheetApp.flush();
    const data = req.action === 'list' ? rows : sheet.getDataRange().getDisplayValues();
    return json({places:data.filter(r=>r[0]==='place').map(r=>r[4]),
      moods:data.filter(r=>r[0]==='mood' && r[2]===day).map(r=>r[3]+' — '+r[4]),
      wishes:data.map((r,i)=>({type:r[0],row:i+1,text:r[4],done:r[5]==='да'})).filter(w=>w.type==='wish')});
  } catch (_) { return json({error:'Не удалось прочитать или сохранить запись.'}); }
  finally { lock.releaseLock(); }
}