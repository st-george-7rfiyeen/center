const DB = {
  students: ['الطلبة', ['id','الاسم','ولي الأمر','موبايل الطالب','خصم %','ملاحظات','واتساب المتابعة']],
  teachers: ['المدرسين', ['id','الاسم','الموبايل','المواد','المراحل']],
  rooms:    ['الفصول', ['id','الاسم','السعة']],
  groups:   ['الحصص', ['id','المادة','المرحلة','المدرس','الفصل','النوع','اليوم','التاريخ','من','إلى','السعر','عدد الحصص','الحالة','نظام الحساب','القيمة','تاريخ البداية','تاريخ النهاية','طريقة الدفع']],
  bookings: ['الاشتراكات', ['id','الطالب','الحصة','التاريخ','الإجمالي','الخصم','الصافي','عدد الحصص','المستخدم','الدفع']],
  attend:   ['الحضور', ['id','الاشتراك','الطالب','الحصة','التاريخ','المستوى','الواجب','ملاحظات','المستخدم','القيمة','المدفوع','اسم الطالب','أُرسل']],
  cash:     ['الخزنة', ['id','التاريخ','النوع','البند','المبلغ','المدرس','البيان','المستخدم']],
  users:    ['المستخدمين', ['id','الاسم','الرقم السري','الدور','المدرس','الإيميل']]
};
const DAYS = ['الأحد','الاثنين','الثلاثاء','الأربعاء','الخميس','الجمعة','السبت'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('سنتر البطل التعليمي')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  let out;
  try { const q = JSON.parse(e.postData.contents); out = {result: api(q.pin, q.action, q.data)}; }
  catch (err) { out = {error: err.message}; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* شغّلها مرة واحدة من المحرر */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const st = ss.getSheetByName('الطلبة');
  if (st && st.getLastColumn()) { const i = st.getRange(1, 1, 1, st.getLastColumn()).getValues()[0].indexOf('إخوة الرب'); if (i >= 0) st.deleteColumn(i + 1); }
  Object.values(DB).forEach(([name, head]) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1a35a0').setFontColor('#fff');
    sh.setFrozenRows(1); sh.setRightToLeft(true);
  });
  if (!read_('users').length) save_('users', {'الاسم':'المدير','الرقم السري':'135790','الدور':'مدير'});
  installReminders();
}

function read_(t) {
  const [head, ...rows] = SpreadsheetApp.getActive().getSheetByName(DB[t][0]).getDataRange().getDisplayValues();
  return rows.filter(r => r[0]).map(r => Object.fromEntries(head.map((h, i) => [h, r[i]])));
}

function save_(t, o) {
  const [name, head] = DB[t], sh = SpreadsheetApp.getActive().getSheetByName(name), all = read_(t);
  let row = sh.getLastRow() + 1;
  if (o.id) {
    const i = sh.getRange(1, 1, sh.getLastRow()).getDisplayValues().findIndex(r => r[0] === String(o.id));
    if (i < 1) throw new Error('السجل غير موجود');
    row = i + 1;
    o = Object.assign(all.find(x => x.id === String(o.id)), o);
  } else o.id = String(Math.max(0, ...all.map(x => +x.id)) + 1);
  sh.getRange(row, 1, 1, head.length).setNumberFormat('@').setValues([head.map(h => String(o[h] ?? ''))]);
  return o;
}

const t12_ = s => { const [H, M] = String(s).split(':').map(Number); return (H % 12 || 12) + ':' + String(M).padStart(2, '0') + (H >= 12 ? ' م' : ' ص'); };
const today_ = () => Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd');
const find_ = (t, id) => {
  const x = read_(t).find(r => r.id === String(id));
  if (!x) throw new Error('اختيار غير صحيح: ' + DB[t][0]);
  return x;
};
const used_ = (b, att) => att.filter(a => a['الاشتراك'] === b.id).length;
const open_ = (b, att, g) => b['الدفع'] === 'بالحصة' ? !(g['تاريخ النهاية'] && g['تاريخ النهاية'] < today_()) : used_(b, att) < +b['عدد الحصص'];
const net_ = (price, s) => { const d = Math.round(price * Math.min(100, +s['خصم %'] || 0) / 100); return [price, d, price - d]; };
const rng_ = x => x['النوع'] === 'مراجعة نهائية' ? [x['التاريخ'], x['التاريخ']] : [x['تاريخ البداية'] || '0000-00-00', x['تاريخ النهاية'] || '9999-12-31'];
const delRow_ = (t, id) => { const sh = SpreadsheetApp.getActive().getSheetByName(DB[t][0]), i = sh.getRange(1, 1, sh.getLastRow()).getDisplayValues().findIndex(r => r[0] === String(id)); if (i > 0) sh.deleteRow(i + 1); };

function api(pin, action, d) {
  const cache = CacheService.getScriptCache(), fails = +cache.get('fails') || 0;
  if (fails >= 10) throw new Error('محاولات كثيرة، حاول بعد 10 دقائق');
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const u = read_('users').find(x => x['الرقم السري'] === String(pin));
    if (!u) { cache.put('fails', String(fails + 1), 600); throw new Error('الرقم السري غير صحيح'); }
    const role = u['الدور'];
    const allow = {'مدير':['load','save','book','checkin','note','cash','report','cancelAtt','cloneGroup','walkin','sent'],
                   'مشرف':['load','save','book','checkin','note','cancelAtt','cloneGroup','walkin'], 'مدرس':['load','report','note']};
    if (!(allow[role] || []).includes(action)) throw new Error('ليس لديك صلاحية');
    return ACTIONS_[action](d || {}, u);
  } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
}

const ACTIONS_ = {
  load(d, u) {
    const out = {role: u['الدور'], name: u['الاسم'], today: today_(), now: Utilities.formatDate(new Date(), 'Africa/Cairo', 'HH:mm')};
    Object.keys(DB).forEach(t => out[t] = read_(t));
    if (out.role !== 'مدير') { out.users = []; out.cash = []; }
    out.groups.forEach(x => { x['إيجار'] = x['نظام الحساب'] === 'إيجار فصل' ? 'نعم' : ''; if (out.role !== 'مدير') { delete x['نظام الحساب']; delete x['القيمة']; } });
    if (out.role === 'مدرس') {
      out.groups = out.groups.filter(g => g['المدرس'] === u['المدرس']);
      const mine = new Set(out.groups.map(g => g.id));
      out.bookings = out.bookings.filter(b => mine.has(b['الحصة']));
      out.attend = out.attend.filter(a => mine.has(a['الحصة']));
      const st = new Set(out.bookings.map(b => b['الطالب']));
      out.students = out.students.filter(s => st.has(s.id));
      out.teachers = out.teachers.filter(t => t.id === u['المدرس']).map(t => ({id: t.id, 'الاسم': t['الاسم']}));
    }
    return out;
  },

  save({table, row}, u) {
    const ok = u['الدور'] === 'مدير' ? ['students','teachers','rooms','groups','users'] : ['students','teachers','rooms','groups'];
    if (!ok.includes(table)) throw new Error('ليس لديك صلاحية');
    if (u['الدور'] !== 'مدير') { delete row['خصم %']; delete row['نظام الحساب']; delete row['القيمة']; }
    if (table === 'users' && read_('users').some(x => x['الرقم السري'] === row['الرقم السري'] && x.id !== row.id))
      throw new Error('اختر رقم سري آخر');
    if (table === 'groups') checkGroup_(row);
    return save_(table, row);
  },

  book({student, group}, u) {
    const s = find_('students', student), g = find_('groups', group), att = read_('attend');
    if (g['الحالة'] === 'متوقفة') throw new Error('هذه الحصة متوقفة');
    if (g['نظام الحساب'] === 'إيجار فصل') throw new Error('حصة إيجار فصل: لا توجد اشتراكات، أصدر إيصال حضور من الاستقبال');
    if (g['تاريخ النهاية'] && g['تاريخ النهاية'] < today_()) throw new Error('انتهت فترة هذه الحصة');
    const active = read_('bookings').filter(b => b['الحصة'] === g.id && open_(b, att, g));
    if (active.some(b => b['الطالب'] === s.id)) throw new Error('الطالب مشترك بالفعل');
    if (active.length >= +find_('rooms', g['الفصل'])['السعة']) throw new Error('الفصل مكتمل العدد');
    const per = g['طريقة الدفع'] === 'بالحصة', [total, disc, net] = per ? [0, 0, 0] : net_(+g['السعر'], s);
    const b = save_('bookings', {'الطالب':s.id, 'الحصة':g.id, 'التاريخ':today_(), 'الإجمالي':total, 'الخصم':disc, 'الصافي':net,
      'عدد الحصص':per ? '' : g['عدد الحصص'], 'المستخدم':u['الاسم'], 'الدفع':per ? 'بالحصة' : 'اشتراك كامل'});
    const lines = [['الطالب',s['الاسم']], ['المادة',g['المادة'] + ' - ' + g['المرحلة']]];
    if (per) return {title:'تسجيل في حصة', no:b.id, lines:[...lines, ['سعر الحصة بعد الخصم', net_(+g['السعر'], s)[2]], ['الدفع','عند كل دخول']]};
    save_('cash', {'التاريخ':today_(), 'النوع':'إيراد', 'البند':'اشتراك', 'المبلغ':net, 'البيان':'إيصال ' + b.id, 'المستخدم':u['الاسم']});
    return {title:'إيصال اشتراك', no:b.id, lines:[...lines, ['عدد الحصص',g['عدد الحصص']], ['القيمة',total], ['الخصم',disc], ['المدفوع',net]]};
  },

  checkin({student, group}, u) {
    const s = find_('students', student), g = find_('groups', group), att = read_('attend'), day = today_();
    if (att.some(a => a['الطالب'] === s.id && a['الحصة'] === g.id && a['التاريخ'] === day))
      throw new Error('تم تسجيل حضوره اليوم');
    if (g['نظام الحساب'] === 'إيجار فصل') throw new Error('حصة إيجار فصل: لا توجد اشتراكات، أصدر إيصال حضور من الاستقبال');
    assertToday_(g, day);
    const b = read_('bookings').find(b => b['الطالب'] === s.id && b['الحصة'] === g.id && open_(b, att, g));
    if (!b) throw new Error('لا يوجد اشتراك ساري، جدّد الاشتراك أولاً');
    const per = b['الدفع'] === 'بالحصة', [price, disc, net] = net_(+g['السعر'], s);
    const a = save_('attend', Object.assign({'الاشتراك':b.id, 'الطالب':s.id, 'الحصة':g.id, 'التاريخ':day, 'المستخدم':u['الاسم']}, per ? {'القيمة':price, 'المدفوع':net} : {}));
    const lines = [['الطالب',s['الاسم']], ['المادة',g['المادة']], ['الفصل',find_('rooms', g['الفصل'])['الاسم']],
      ['الموعد',g['اليوم'].replace(/،/g, ' و') + ' ' + t12_(g['من']) + ' - ' + t12_(g['إلى'])]];
    if (per) {
      save_('cash', {'التاريخ':day, 'النوع':'إيراد', 'البند':'حصة', 'المبلغ':net, 'البيان':'حضور ' + a.id, 'المستخدم':u['الاسم']});
      return {title:'إيصال دخول حصة', no:a.id, lines:[...lines, ['سعر الحصة',price], ['الخصم',disc], ['المدفوع',net]]};
    }
    return {title:'إيصال دخول حصة', no:a.id, lines:[...lines, ['قيمة الاشتراك',b['الصافي']], ['الحصص المتبقية', +b['عدد الحصص'] - used_(b, att) - 1]]};
  },

  sent({id}) { return save_('attend', {id, 'أُرسل':'نعم'}); },

  walkin({group, name}, u) {
    const g = find_('groups', group), day = today_();
    if (g['نظام الحساب'] !== 'إيجار فصل') throw new Error('هذه ليست حصة إيجار فصل');
    if (g['الحالة'] === 'متوقفة') throw new Error('هذه الحصة متوقفة');
    assertToday_(g, day);
    const nm = String(name || '').trim() || 'طالب', a = save_('attend', {'الاشتراك':'', 'الطالب':'', 'الحصة':g.id, 'التاريخ':day, 'المستخدم':u['الاسم'], 'اسم الطالب':nm});
    return {title:'إيصال حضور', no:a.id, lines:[['الاسم',nm], ['المادة',g['المادة'] + ' - ' + g['المرحلة']], ['المدرس',find_('teachers', g['المدرس'])['الاسم']],
      ['الفصل',find_('rooms', g['الفصل'])['الاسم']], ['الموعد',t12_(g['من']) + ' - ' + t12_(g['إلى'])]]};
  },

  cloneGroup({id}) {
    const old = find_('groups', id), st = old['تاريخ البداية'], en = old['تاريخ النهاية'];
    if (old['النوع'] !== 'دورية') throw new Error('النسخ متاح للحصص الدورية فقط');
    if (!st || !en) throw new Error('حدد تاريخ البداية والنهاية للحصة أولاً من زر تعديل');
    const D_ = x => new Date(x + 'T12:00:00Z'), ds = D_(st), de = D_(en), copy = Object.assign({}, old, {'الحالة': 'متاحة'});
    const full = ds.getUTCDate() === 1 && new Date(de.getTime() + 864e5).getUTCDate() === 1;
    const ns = new Date(de.getTime() + 864e5), months = (de.getUTCFullYear() - ds.getUTCFullYear()) * 12 + de.getUTCMonth() - ds.getUTCMonth() + 1;
    const ne = full ? new Date(Date.UTC(ns.getUTCFullYear(), ns.getUTCMonth() + months, 0, 12)) : new Date(ns.getTime() + (de - ds));
    copy['تاريخ البداية'] = ns.toISOString().slice(0, 10); copy['تاريخ النهاية'] = ne.toISOString().slice(0, 10);
    delete copy.id; checkGroup_(copy);
    return save_('groups', copy);
  },

  cancelAtt({id}) {
    if (find_('attend', id)['التاريخ'] !== today_()) throw new Error('يمكن إلغاء حضور اليوم فقط');
    const c = read_('cash').find(x => x['البيان'] === 'حضور ' + id);
    delRow_('attend', id);
    if (c) delRow_('cash', c.id);
    return true;
  },

  note({id, level, homework, notes}, u) {
    const a = find_('attend', id);
    if (u['الدور'] === 'مدرس' && find_('groups', a['الحصة'])['المدرس'] !== u['المدرس']) throw new Error('ليست حصتك');
    return save_('attend', {id, 'المستوى':level, 'الواجب':homework, 'ملاحظات':notes, 'أُرسل':''});
  },

  cash({type, item, amount, teacher, text}, u) {
    if (!(+amount > 0)) throw new Error('اكتب مبلغ صحيح');
    return save_('cash', {'التاريخ':today_(), 'النوع':type, 'البند':item, 'المبلغ':amount, 'المدرس':teacher, 'البيان':text, 'المستخدم':u['الاسم']});
  },

  report({month}, u) {
    const inM = x => x['التاريخ'].startsWith(month), sum = (a, k) => a.reduce((n, x) => n + +x[k], 0);
    const cash = read_('cash').filter(inM), att = read_('attend').filter(inM), books = read_('bookings').filter(inM), groups = read_('groups');
    const income = sum(cash.filter(c => c['النوع'] === 'إيراد'), 'المبلغ'), expense = sum(cash.filter(c => c['النوع'] === 'مصروف'), 'المبلغ');
    const teachers = read_('teachers').filter(t => u['الدور'] !== 'مدرس' || t.id === u['المدرس']).map(t => {
      const details = groups.filter(g => g['المدرس'] === t.id).map(g => {
        const mine = att.filter(a => a['الحصة'] === g.id), v = +g['القيمة'], days = new Set(mine.map(a => a['التاريخ'])).size, rent = g['نظام الحساب'] === 'إيجار فصل';
        const due = rent ? -days * v
          : g['نظام الحساب'] === 'نسبة %' ? (g['طريقة الدفع'] === 'بالحصة' ? sum(mine, 'القيمة') : sum(books.filter(b => b['الحصة'] === g.id), 'الإجمالي')) * v / 100
          : g['نظام الحساب'] === 'بالطالب' ? mine.length * v
          : days * v;
        return {name: g['المادة'] + ' - ' + g['المرحلة'], deal: rent ? 'إيجار فصل ' + v + ' × ' + days + ' يوم' : g['نظام الحساب'] + ' ' + g['القيمة'], due: Math.round(due), rent};
      });
      const due = details.filter(x => !x.rent).reduce((n, x) => n + x.due, 0), rentDue = -details.filter(x => x.rent).reduce((n, x) => n + x.due, 0);
      const paid = sum(cash.filter(c => c['المدرس'] === t.id && c['النوع'] === 'مصروف'), 'المبلغ');
      const rentPaid = sum(cash.filter(c => c['المدرس'] === t.id && c['النوع'] === 'إيراد' && c['البند'] === 'إيجار فصل'), 'المبلغ');
      return {name: t['الاسم'], details, due, paid, rentDue, rentPaid, rest: due - paid - (rentDue - rentPaid)};
    });
    return u['الدور'] === 'مدرس' ? {teachers} : {income, expense, net: income - expense, teachers};
  }
};

function assertToday_(g, day) {
  const dn = DAYS[new Date(day + 'T12:00:00Z').getUTCDay()], rv = g['النوع'] === 'مراجعة نهائية';
  if (rv ? g['التاريخ'] !== day : !g['اليوم'].split('،').includes(dn))
    throw new Error('هذه الحصة ليست اليوم، ميعادها: ' + g['اليوم'] + (g['التاريخ'] ? ' ' + g['التاريخ'] : ''));
  if (!rv && ((g['تاريخ البداية'] && day < g['تاريخ البداية']) || (g['تاريخ النهاية'] && day > g['تاريخ النهاية'])))
    throw new Error('الحصة خارج فترتها: من ' + g['تاريخ البداية'] + ' إلى ' + g['تاريخ النهاية']);
}

function checkGroup_(g) {
  const t = find_('teachers', g['المدرس']), has = (l, v) => !l || l.split('،').map(x => x.trim()).includes(v);
  if (!has(t['المواد'], g['المادة'])) throw new Error('المدرس لا يدرّس هذه المادة');
  if (!has(t['المراحل'], g['المرحلة'])) throw new Error('المدرس لا يدرّس هذه المرحلة');
  if (g['النوع'] === 'مراجعة نهائية') {
    if (!g['التاريخ']) throw new Error('حدد تاريخ المراجعة');
    g['اليوم'] = DAYS[new Date(g['التاريخ'] + 'T12:00:00Z').getUTCDay()];
    g['تاريخ البداية'] = g['تاريخ النهاية'] = '';
  } else {
    g['التاريخ'] = '';
    if (!String(g['اليوم']).split('،').filter(Boolean).length) throw new Error('اختر يوماً واحداً على الأقل');
    if (!g['تاريخ البداية'] || !g['تاريخ النهاية']) throw new Error('حدد تاريخ بداية ونهاية الحصة الدورية');
    if (g['تاريخ النهاية'] < g['تاريخ البداية']) throw new Error('تاريخ النهاية قبل البداية');
  }
  if (!(g['من'] < g['إلى'])) throw new Error('راجع وقت البداية والنهاية');
  if (g['الحالة'] === 'متوقفة') return;
  const clash = read_('groups').find(x => x.id !== g.id && x['الحالة'] !== 'متوقفة' && x['اليوم'].split('،').some(d => g['اليوم'].split('،').includes(d))
    && rng_(g)[0] <= rng_(x)[1] && rng_(x)[0] <= rng_(g)[1]
    && g['من'] < x['إلى'] && x['من'] < g['إلى']
    && (x['الفصل'] === g['الفصل'] || x['المدرس'] === g['المدرس']));
  if (clash) throw new Error('تعارض في الفصل أو المدرس مع: ' + clash['المادة'] + ' ' + t12_(clash['من']));
}

/* تذكير بالحصة قبلها بساعتين بالإيميل (بيتشغل كل 15 دقيقة) */
function installReminders() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'sendReminders').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendReminders').timeBased().everyMinutes(15).create();
}

function sendReminders() {
  const day = today_(), props = PropertiesService.getScriptProperties();
  const mins = t => +String(t).slice(0, 2) * 60 + +String(t).slice(3, 5), now = mins(Utilities.formatDate(new Date(), 'Africa/Cairo', 'HH:mm'));
  const users = read_('users').filter(u => u['الإيميل']), rooms = read_('rooms'), books = read_('bookings'), att = read_('attend'), teachers = read_('teachers');
  Object.keys(props.getProperties()).forEach(k => { if (k.indexOf('rem:') === 0 && !k.endsWith(':' + day)) props.deleteProperty(k); });
  read_('groups').forEach(g => {
    if (g['الحالة'] === 'متوقفة') return;
    try { assertToday_(g, day); } catch (e) { return; }
    const diff = mins(g['من']) - now, key = 'rem:' + g.id + ':' + day;
    if (diff <= 0 || diff > 120 || props.getProperty(key)) return;
    const to = users.filter(u => u['الدور'] !== 'مدرس' || u['المدرس'] === g['المدرس']).map(u => u['الإيميل']).join(',');
    if (!to) return;
    const subs = books.filter(b => b['الحصة'] === g.id && open_(b, att, g)).length, room = rooms.find(r => r.id === g['الفصل']) || {}, t = teachers.find(x => x.id === g['المدرس']) || {};
    MailApp.sendEmail(to, 'تذكير: حصة ' + g['المادة'] + ' الساعة ' + t12_(g['من']),
      'سنتر البطل التعليمي\n\nالحصة: ' + g['المادة'] + ' - ' + g['المرحلة'] + '\nالمدرس: ' + (t['الاسم'] || '') + '\nالفصل: ' + (room['الاسم'] || '') +
      '\nالموعد: ' + t12_(g['من']) + ' - ' + t12_(g['إلى']) + '\nعدد المشتركين: ' + subs + ' من ' + (room['السعة'] || ''));
    props.setProperty(key, '1');
  });
}
