const scheduleDays = ['ΔΕΥΤΕΡΑ', 'ΤΡΙΤΗ', 'ΤΕΤΑΡΤΗ', 'ΠΕΜΠΤΗ', 'ΠΑΡΑΣΚΕΥΗ', 'ΣΑΒΒΑΤΟ', 'ΚΥΡΙΑΚΗ'];
const excelKey = value => String(value ?? '').normalize('NFD').replace(/\p{M}/gu, '').trim().replace(/\s+/g, ' ').toUpperCase();
const xmlNodes = (root, tag) => [...root.getElementsByTagNameNS('*', tag)];
const excelText = node => xmlNodes(node, 't').map(t => t.textContent).join('');

async function readExcelSheets(file, includeSheet) {
  if (!/\.xlsx$/i.test(file.name)) throw Error('Επίλεξε αρχείο .xlsx.');
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  async function xml(path) {
    const entry = zip.file(path);
    if (!entry) throw Error('Λείπει τμήμα του βιβλίου Excel.');
    const doc = new DOMParser().parseFromString(await entry.async('string'), 'application/xml');
    if (doc.querySelector('parsererror')) throw Error('Το αρχείο Excel δεν διαβάζεται.');
    return doc;
  }
  const [book, rels] = await Promise.all([xml('xl/workbook.xml'), xml('xl/_rels/workbook.xml.rels')]);
  const targets = new Map(xmlNodes(rels, 'Relationship').map(r => [r.getAttribute('Id'), r.getAttribute('Target')]));
  const strings = zip.file('xl/sharedStrings.xml') ? xmlNodes(await xml('xl/sharedStrings.xml'), 'si').map(excelText) : [];
  const sheets = xmlNodes(book, 'sheet').filter(s => includeSheet(excelKey(s.getAttribute('name'))));
  return Promise.all(sheets.map(async sheet => {
    const rel = [...sheet.attributes].find(a => a.localName === 'id');
    const target = targets.get(rel?.value);
    const path = target?.startsWith('/') ? target.slice(1) : 'xl/' + target;
    const doc = await xml(path);
    const cells = new Map(xmlNodes(doc, 'c').map(c => {
      const type = c.getAttribute('t');
      const value = xmlNodes(c, 'v')[0]?.textContent || '';
      return [c.getAttribute('r'), type === 's' ? strings[Number(value)] || '' : type === 'inlineStr' ? excelText(c) : value];
    }));
    return {name:sheet.getAttribute('name'),cells};
  }));
}

async function readWeeklySchedule(file) {
  const sheets = await readExcelSheets(file,name=>scheduleDays.includes(name));
  if (!sheets.length) throw Error('Δεν βρέθηκαν ημερήσια φύλλα με ελληνικές ονομασίες ημερών.');
  return sheets.map(({name,cells})=>scheduleSheet(name,cells)).sort((a,b) => scheduleDays.indexOf(excelKey(a.name)) - scheduleDays.indexOf(excelKey(b.name)));
}

function scheduleResource(header) {
  const h = excelKey(header);
  const tennis = h.match(/^ΓΗΠΕΔΟ\s*([1-6])\b/);
  const mini = h.match(/^ΜΙΝΙ\s*([12])\b/);
  const padel = h.match(/^PADEL\s*([12])\b/);
  if (tennis) return {id:'T'+tennis[1], sport:'tennis'};
  if (mini) return {id:'MINI'+mini[1], sport:'tennis', name:'Μίνι '+mini[1]};
  if (padel) return {id:'P'+padel[1], sport:'padel'};
  if (h === 'PILATES') return {id:'R1', sport:'pilates'};
  return null;
}

function scheduleSheet(name, cells) {
  const date = (cells.get('B1') || '').match(/\b(\d{1,2})[/.](\d{1,2})(?:[/.](\d{4}))?\b/);
  if (!date) throw Error('Λείπει ημερομηνία από το φύλλο '+name+'.');
  const headers = [...cells].filter(([cell]) => /^[A-Z]+4$/.test(cell));
  const result = {name, day:+date[1], month:+date[2], year:date[3] || '', entries:[], skipped:0};
  let columns = 0;
  for (const [cell, label] of headers) {
    const resource = scheduleResource(label);
    if (!resource) continue;
    columns++;
    const column = cell.slice(0,-1);
    const nextColumn = String.fromCharCode(column.charCodeAt(0)+1);
    const seen = new Set();
    let previous = null;
    for (let row=5; row<=200; row++) {
      const slot = cells.get('A'+row);
      const raw = (cells.get(column+row) || '').trim();
      if (!slot || !raw) { previous=null; continue; }
      if (excelKey(raw) === 'ΔΕΣ ΑΡΧΕΙΟ PADEL') { result.skipped++; previous=null; continue; }
      const coach = (cells.get(nextColumn+row) || '').trim().replace(/^[ΧX×-]$/iu, '');
      const range = raw.match(/^\s*(\d{1,2}:\d{2})\s*[-–—]\s*(\d{1,2}:\d{2})/);
      const start = range ? E.mins(range[1]) : slot.includes(':') ? E.mins(slot.slice(0,5)) : Math.round(Number(slot)*1440);
      const end = range ? E.mins(range[2]) : start+60;
      if (!Number.isFinite(start) || !Number.isFinite(end)) { previous=null; continue; }
      const signature = [start,end,excelKey(raw),excelKey(coach)].join('|');
      if (seen.has(signature)) continue;
      seen.add(signature);
      if (!range && previous && previous.end===start && previous.raw===raw && previous.coach===coach) {
        previous.end=end;
        previous.cells+=' / '+column+row;
        continue;
      }
      const lesson = raw.match(/\b(?:PR\s*([12])|PRIVATE)\b/i);
      const activity = resource.sport==='pilates' ? (lesson?.[1]==='1'||lesson&&!lesson[1]?'private':'session') : (lesson||coach?'lesson':'court');
      const line = raw.replace(/^\s*\d{1,2}:\d{2}\s*[-–—]\s*\d{1,2}:\d{2}\s*/, '')
        .replace(/^\s*(?:PR\s*[12]|PRIVATE)\b\s*/i,'').split(/\r?\n/).find(x=>x.trim()) || '';
      const suggested = line.replace(/\s*\([^)]*\)\s*(?=$|\s+[-–—])/g,'').split(/\s+[-–—]\s+|\s*;\s*/).map(x=>x.trim());
      const names = suggested.every(x=>/^[\p{L}\p{M}.'’ -]+$/u.test(x)&&x.split(/\s+/).length>=2&&!/\bGROUP\b/i.test(x)) ? suggested.join('; ') : '';
      previous = {resource,label,cells:column+row,start,end,raw,coach,activity,names,expected:Number(lesson?.[1])||0};
      result.entries.push(previous);
    }
  }
  if (!columns) throw Error('Δεν βρέθηκαν εγκαταστάσεις στο φύλλο '+name+'.');
  return result;
}

function importScheduleEntry(db, entry, fields) {
  const value = key => String(fields.get(key) || '').trim();
  const day = value('day'), start = E.mins(value('start')), end = E.mins(value('end'));
  const activity = value('activity');
  const names = value('players').split(/[;\n]+/).map(s=>s.trim()).filter(Boolean);
  const {sport,id:resource} = entry.resource;
  E.check(names.length && new Set(names.map(excelKey)).size===names.length,'Συμπλήρωσε διαφορετικά ονόματα παικτών.');
  if (entry.expected && E.coachNeeded(activity)) E.check(names.length===entry.expected,'Το PR'+entry.expected+' απαιτεί '+entry.expected+' συμμετέχοντες.');
  const staged = E.clone(db);
  function findName(list, name) {
    const id = name.match(/^#([A-Za-z0-9-]+)$/)?.[1];
    if (id) return E.check(list.find(person=>String(person.id)===id),'Δεν βρέθηκε καρτέλα '+name+'.');
    const matches = list.filter(person=>[person.name,...(person.aliases||[])].some(label=>excelKey(label)===excelKey(name)));
    E.check(matches.length<2,'Πάνω από μία καρτέλα με το όνομα '+name+'. Κωδικοί: '+matches.map(p=>'#'+p.id).join(', '));
    if (matches[0]) return matches[0];
    const similar = similarPeople(list,name);
    E.check(!similar.length||fields.has('confirmNew'),'Πιθανή αντιστοίχιση για '+name+': '+similar.slice(0,5).map(p=>p.name+' #'+p.id).join(', ')+'. Βάλε #κωδικό ή επιβεβαίωσε νέο άτομο.');
    return null;
  }
  let added = 0;
  const players = names.map(name => {
    const existing = findName(staged.players,name);
    if (existing) return existing.id;
    const profile = {level:E.defaultLevel(sport),gender:'any',surface:'',frequency:0,av:E.allAv()};
    const player = {id:E.nextPlayerId(staged),name,gender:'X',phone:'',notes:'',travel:0,profiles:{[sport]:profile},importedFromExcel:true};
    staged.players.push(player);
    added++;
    return player.id;
  });
  if (!E.get(staged.resources,resource) && entry.resource.name) staged.resources.push({...entry.resource,active:true,surface:''});
  const coachLabel = value('coach');
  let coach = null;
  if (E.coachNeeded(activity)) {
    E.check(coachLabel,'Συμπλήρωσε τον προπονητή.');
    let person = findName(staged.coaches,coachLabel);
    if (!person) {
      E.check(fields.has('newCoach'),'Επίλεξε δημιουργία καρτέλας για νέο προπονητή.');
      person = {id:E.id(staged,'c'),name:coachLabel,sports:[sport],av:E.allAv(),max:35,absences:[],notes:''};
      staged.coaches.push(person);
    }
    coach = person.id;
  }
  const matches = staged.bookings.filter(b=>b.resource===resource&&b.day===day&&b.start===start&&b.end===end);
  if (matches.some(b=>b.activity===activity&&b.coach===coach&&b.players.length===players.length&&players.every(p=>b.players.includes(p)))) return {duplicate:true};
  E.check(!staged.bookings.some(b=>b.status==='completed'&&b.resource===resource&&b.day===day&&b.start<end&&start<b.end),'Σύγκρουση με ολοκληρωμένη κράτηση.');
  E.addBooking(staged,{sport,resource,day,start,end,activity,players,coach,fixed:false},{allowUnknownAge:true});
  return {db:staged,added};
}
function setupScheduleImport() {
  const picker = $('#schedule-xlsx');
  const preview = $('#schedule-preview');
  picker.onchange = async () => {
    const file = picker.files[0];
    if (!file) { preview.replaceChildren(); return; }
    preview.textContent = 'Ανάγνωση αρχείου…';
    try {
      const sheets = await readWeeklySchedule(file);
      if (!preview.isConnected || picker.files[0] !== file) return;
      const entries = sheets.flatMap(sheet=>sheet.entries);
      const skipped = sheets.reduce((count,sheet)=>count+sheet.skipped,0);
      let index = 0;
      preview.innerHTML = `<p>${sheets.length} ημερήσια φύλλα · ${entries.length} εγγραφές προς έλεγχο · ${skipped} παραπομπές σε άλλο αρχείο πάντελ.</p>
        <form id="schedule-import-form">
          <div class="toolbar">
            ${field('Έτος για ημερομηνίες χωρίς έτος', input('year',E.today().slice(0,4),'number','min="1900" max="9999" required'))}
            <label class="checkrow"><input type="checkbox" name="newCoach"> Δημιουργία καρτέλας για νέους προπονητές</label>
          </div>
          <div class="toolbar"><button type="button" data-schedule-bulk="file">Εισαγωγή όλων των εγγραφών του αρχείου</button></div>
          <p id="schedule-result" role="status" aria-live="polite"></p>
          <p>Μπορείς να εισαγάγεις ολόκληρο το αρχείο, μία ημέρα ή μεμονωμένες εγγραφές. Διόρθωσε τα πεδία που χρειάζονται έλεγχο πριν δοκιμάσεις ξανά. Χώρισε τα ονόματα με ελληνικό ερωτηματικό (;). Οι νέοι παίκτες αποκτούν καρτέλα και χρειάζονται ημερομηνία γέννησης πριν χρησιμοποιηθούν στην εύρεση συμπαικτών.</p>
          ${sheets.map((sheet,i)=>`<details class="schedule-day" ${i===0?'open':''}>
            <summary>${esc(sheet.name)} · ${sheet.day}/${sheet.month} · ${sheet.entries.length} εγγραφές</summary>
            <div class="toolbar"><button type="button" data-schedule-bulk="day">Εισαγωγή όλων των εγγραφών της ημέρας</button></div>
            <div class="schedule-rows">${sheet.entries.map(entry=>schedulePreviewRow(entry,sheet,index++)).join('')}</div>
          </details>`).join('')}
          <button type="submit" value="selected">Εισαγωγή επιλεγμένων κρατήσεων</button>
        </form>`;
      const form = preview.querySelector('form');
      const result = preview.querySelector('#schedule-result');
      function importRows(scope, container) {
        if (!form.reportValidity()) return;
        const bulk = scope === 'day' || scope === 'file';
        const selected = [...container.querySelectorAll('[data-schedule-index]')].filter(row => {
          const checkbox = row.querySelector('[name=selected]');
          return !checkbox.disabled && (bulk || checkbox.checked);
        });
        if (!selected.length) {
          result.textContent = bulk ? 'Δεν υπάρχουν άλλες εγγραφές σε αυτή την επιλογή.' : 'Επίλεξε τουλάχιστον μία εγγραφή.';
          toast(result.textContent);
          return;
        }
        let working = db, saved = 0, players = 0, duplicates = 0, failed = 0;
        const successes = [];
        for (const row of selected) {
          const entry = entries[Number(row.dataset.scheduleIndex)];
          const fields = new FormData();
          fields.set('day', (row.dataset.year || form.elements.year.value)+'-'+row.dataset.month+'-'+row.dataset.day);
          for (const key of ['start','end','activity','players','coach']) fields.set(key,row.querySelector('[name='+key+']').value);
          if (form.elements.newCoach.checked) fields.set('newCoach','yes');
          if (row.querySelector('[name=confirmNew]').checked) fields.set('confirmNew','yes');
          const status = row.querySelector('.schedule-row-status');
          try {
            if (bulk && /(?:^|[^\p{L}])ΑΚΥΡ/u.test(excelKey(entry.raw))) {
              throw Error('Το κελί αναφέρει ακύρωση. Έλεγξέ το πριν από μεμονωμένη εισαγωγή.');
            }
            const output = importScheduleEntry(working,entry,fields);
            if (output.duplicate) {
              duplicates++;
              status.textContent = 'Υπάρχει ήδη.';
              row.querySelector('[name=selected]').checked = false;
              continue;
            }
            working = output.db;
            players += output.added;
            saved++;
            successes.push(row);
          } catch (err) {
            failed++;
            if (scope !== 'file') row.closest('.schedule-day').open = true;
            status.textContent = err.message;
          }
        }
        if (saved) {
          try {
            E.audit(working,'Εισαγωγή Excel',saved+' κρατήσεις · '+players+' νέοι παίκτες',user.name);
            localStorage.setItem(key,JSON.stringify(working));
            db = working;
            storageError = false;
            for (const row of successes) {
              const checkbox = row.querySelector('[name=selected]');
              checkbox.checked = false;
              checkbox.disabled = true;
              row.querySelector('.schedule-row-status').textContent = 'Αποθηκεύτηκε.';
            }
          } catch {
            result.textContent = 'Η τοπική αποθήκευση απέτυχε. Καμία από τις νέες αλλαγές δεν εφαρμόστηκε.';
            return;
          }
        }
        result.textContent = `${saved} κρατήσεις · ${players} νέοι παίκτες · ${duplicates} ήδη καταχωρισμένες · ${failed} χρειάζονται διόρθωση.`;
        toast(result.textContent);
      }
      form.onsubmit = event => {
        event.preventDefault();
        importRows('selected',form);
      };
      for (const button of form.querySelectorAll('[data-schedule-bulk]')) {
        button.onclick = () => {
          const scope = button.dataset.scheduleBulk;
          importRows(scope,scope === 'day' ? button.closest('.schedule-day') : form);
        };
      }
    } catch (err) {
      if (preview.isConnected && picker.files[0] === file) preview.textContent = err.message;
    }
  };
}

function schedulePreviewRow(entry,sheet,index) {
  const padded = value => String(value).padStart(2,'0');
  const activities = entry.resource.sport === 'pilates' ? ['session','private'] : entry.resource.sport === 'tennis' ? ['court','lesson','single','double'] : ['court','lesson','double'];
  return `<fieldset class="schedule-row" data-schedule-index="${index}" data-year="${esc(sheet.year)}" data-month="${padded(sheet.month)}" data-day="${padded(sheet.day)}">
    <legend>${esc(entry.label)} · ${esc(entry.cells)}</legend>
    <label class="checkrow"><input type="checkbox" name="selected"> Εισαγωγή εγγραφής</label>
    <div class="grid">
      ${field('Έναρξη',input('start',E.tm(entry.start)))}
      ${field('Λήξη',input('end',E.tm(entry.end)))}
      ${field('Δραστηριότητα',select('activity',activities.map(a=>[a,actName(a)]),entry.activity))}
      ${field('Προπονητής',input('coach',entry.coach))}
    </div>
    ${field('Παίκτες ή #κωδικοί καρτελών',input('players',entry.names))}
    <label class="checkrow"><input type="checkbox" name="confirmNew"> Δημιουργία νέας καρτέλας ακόμη κι αν υπάρχει παρόμοιο όνομα</label>
    <details><summary>Αρχικό κελί Excel</summary><p class="schedule-source">${esc(entry.raw)}</p></details>
    <p class="schedule-row-status mini" role="status"></p>
  </fieldset>`;
}

function nameWords(name) {
  const greek = 'ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡΣΤΥΦΧΨΩ';
  const latin = ['A','V','G','D','E','Z','I','TH','I','K','L','M','N','X','O','P','R','S','T','I','F','CH','PS','O'];
  return (excelKey(name).match(/[\p{L}]+/gu)||[]).map(word => {
    const aliases = {GEORGE:'GIORGOS', GIORGOS:'GIORGOS', GIORG:'GIORG', YORGOS:'GIORGOS'};
    word = [...word.replaceAll('ΟΥ','OU')].map(letter => latin[greek.indexOf(letter)] || letter).join('');
    return (aliases[word]||word).replaceAll('PH','F').replaceAll('Y','I');
  });
}

function nameWordMatch(a,b) {
  if (a===b) return true;
  if (Math.min(a.length,b.length)>=3&&(a.startsWith(b)||b.startsWith(a))) return true;
  if (Math.min(a.length,b.length)<4||Math.abs(a.length-b.length)>1) return false;
  const [short,long] = a.length<=b.length?[a,b]:[b,a];
  const difference = [...short].findIndex((c,i)=>c!==long[i]);
  if (short.length!==long.length) return difference<0 || short.slice(difference)===long.slice(difference+1);
  return short.slice(difference+1)===long.slice(difference+1) ||
    short[difference]===long[difference+1] && short[difference+1]===long[difference] && short.slice(difference+2)===long.slice(difference+2);
}

function similarPeople(people,name,excludeId) {
  const words = nameWords(name);
  if (words.length<2) return [];
  return people.filter(person=>{
    if (person.id===excludeId || / · DEMO \d+$/.test(person.name)) return false;
    const candidate = nameWords(person.name);
    if (candidate.length<2) return false;
    const first = words[0], last = words.at(-1), a = candidate[0], b = candidate.at(-1);
    return nameWordMatch(first,a)&&nameWordMatch(last,b) || nameWordMatch(first,b)&&nameWordMatch(last,a);
  });
}

async function readMemberRegistry(file) {
  const [sheet] = await readExcelSheets(file,name=>name==='DATA');
  if (!sheet) throw Error('Δεν βρέθηκε φύλλο DATA στο αρχείο.');
  const {cells} = sheet;
  if (excelKey(cells.get('B1'))!=='ΟΝΟΜΑ' || !excelKey(cells.get('C1')).includes('ΤΗΛΕΦΩΝΟ')) {
    throw Error('Το φύλλο DATA δεν έχει τη μορφή του μητρώου του κλαμπ.');
  }
  const numbers = [...new Set([...cells.keys()].filter(k=>/^[AB]\d+$/.test(k)).map(k=>Number(k.slice(1))))].sort((a,b)=>a-b);
  return numbers.filter(row=>row>1).flatMap(row=>{
    const col = letter=>String(cells.get(letter+row)||'').trim();
    const name = [col('B'),col('A')].filter(Boolean).join(' ').replace(/\s+/g,' ');
    if (!name) return [];
    const birthYear = registryBirthYear(col('H'));
    return [{row,name,phone:excelPhoneText(col('C')),phone2:excelPhoneText(col('D')),birthYear,tennisLevel:registryTennisLevel(col('J'))}];
  });
}

function registryTennisLevel(value) {
  const code = excelKey(value).match(/^#?(A\+|[A-G])(?=\s|\(|$)/)?.[1];
  return ['G','F','E','D','C','B','A','A+'].indexOf(code)+1 || null;
}

function registryBirthYear(value) {
  const text = String(value ?? '').trim();
  if (!/^\d+(?:[.,]\d+)?(?:e[+-]?\d+)?$/i.test(text)) return null;
  const year = Number(text.replace(',','.'));
  return Number.isInteger(year) && year >= 1000 && year <= Number(E.today().slice(0,4)) ? year : null;
}

function registryMemberValues(players, members, field) {
  const nameKey = name => (excelKey(name).match(/[\p{L}]+/gu)||[]).sort().join(' ');
  const playersByName = new Map();
  const playersByPhone = new Map();
  const normalizedPhones = person => new Set([person.phone,person.phone2].map(duplicatePhone).filter(Boolean));
  for (const player of players) {
    for (const label of new Set([player.name,...(player.aliases||[])].map(nameKey))) {
      if (!label) continue;
      const matches = playersByName.get(label) || [];
      matches.push(player);
      playersByName.set(label,matches);
    }
    for (const phone of normalizedPhones(player)) {
      const matches = playersByPhone.get(phone) || [];
      matches.push(player);
      playersByPhone.set(phone,matches);
    }
  }
  const values = new Map();
  for (const member of members) {
    if (!member[field]) continue;
    const matches = playersByName.get(nameKey(member.name)) || [];
    const phoneMatches = new Set([...normalizedPhones(member)].flatMap(phone=>playersByPhone.get(phone)||[]));
    const candidates = matches.length>1 ? matches.filter(player=>phoneMatches.has(player)) :
      matches.length===1 ? matches : similarPeople([...phoneMatches],member.name);
    const player = candidates.length===1 ? candidates[0] : null;
    if (!player) continue;
    if (!values.has(player.id)) values.set(player.id,new Set());
    values.get(player.id).add(member[field]);
  }
  return new Map([...values].filter(([,choices])=>choices.size===1).map(([id,choices])=>[id,[...choices][0]]));
}

function replaceMemberRegistry(database, members) {
  const next = E.clone(database);
  for (const key of ['requests','bookings','holds','relations','cancellations','audit']) next[key]=[];
  next.players = members.map(({name,phone,phone2,birthYear,tennisLevel,aliases,notes})=>({
    id:E.nextPlayerId(next),name,phone,phone2,birthYear,aliases:aliases||[],gender:'X',notes:notes||'',travel:0,importedFromExcel:true,
    profiles:{tennis:{level:tennisLevel || E.defaultLevel('tennis'),gender:'any',surface:'',frequency:0,av:E.allAv()}}
  }));
  return next;
}

function setupRegistryImport() {
  const picker = $('#member-registry');
  const preview = $('#member-registry-preview');
  picker.onchange = async () => {
    const file = picker.files[0];
    preview.textContent = file?'Ανάγνωση μητρώου…':'';
    if (!file) return;
    try {
      const members = await readMemberRegistry(file);
      if (!preview.isConnected || picker.files[0]!==file) return;
      if (!members.length) throw Error('Το φύλλο DATA δεν έχει εγγραφές παικτών.');
      const groups = new Map();
      for (const member of members) {
        const name = excelKey(member.name);
        if (!groups.has(name)) groups.set(name,[]);
        groups.get(name).push(member);
      }
      const repeated = [...groups.values()].filter(group=>group.length>1);
      preview.innerHTML = `<p>${members.length} γραμμές παικτών · ${repeated.length} ομάδες με ίδιο όνομα.</p>
        <p>Η επιλογή του αρχείου συμπληρώνει αυτόματα τα έτη γέννησης που λείπουν όπου υπάρχει σαφής αντιστοίχιση. Από το έτος υπολογίζεται η ηλικία στην καρτέλα. Όπου το Excel δίνει επίπεδο τένις, ενημερώνεται και το επίπεδο της καρτέλας.</p>
        <p>Οι καρτέλες με κοινό τηλέφωνο και συμβατό όνομα συγχωνεύονται αυτόματα. Μπορείς να ελέγξεις και να αποεπιλέξεις άλλες γραμμές με ίδιο όνομα.</p>
        ${repeated.length?`<details><summary>Έλεγχος εγγραφών με ίδιο όνομα</summary>${repeated.map(group=>`<fieldset><legend>${esc(group[0].name)}</legend>${group.map(m=>`<label class="checkrow"><input type="checkbox" data-registry-row="${m.row}" checked> Γραμμή ${m.row} · ${esc(m.phone||'—')} · ${m.birthYear||'—'}</label>`).join('')}</fieldset>`).join('')}</details>`:''}
        <div class="toolbar">${btn('Εξαγωγή αντιγράφου JSON','export','','secondary')}<button type="button" class="danger" id="apply-registry">Αντικατάσταση μητρώου και εκκαθάριση κρατήσεων</button></div>
        <p role="status" id="member-registry-result"></p>`;
      const result = preview.querySelector('#member-registry-result');
      const years = registryMemberValues(db.players,members,'birthYear');
      const levels = registryMemberValues(db.players,members,'tennisLevel');
      const updates = db.players.filter(player =>
        (years.has(player.id) && !E.validDate(player.birthdate) && !registryBirthYear(player.birthYear)) ||
        (levels.has(player.id) && player.profiles.tennis && player.profiles.tennis.level!==levels.get(player.id)));
      const sourceYears = members.filter(member=>member.birthYear).length;
      result.textContent = sourceYears+' γραμμές στο Excel έχουν έγκυρο έτος γέννησης. ';
      if (updates.length) {
        try {
          const next = E.clone(db);
          const updatedIds = new Set(updates.map(player=>player.id));
          let yearCount = 0, levelCount = 0;
          for (const player of next.players) {
            if (!updatedIds.has(player.id)) continue;
            if (years.has(player.id) && !E.validDate(player.birthdate) && !registryBirthYear(player.birthYear)) {
              player.birthdate = '';
              player.birthYear = years.get(player.id);
              yearCount++;
            }
            if (levels.has(player.id) && player.profiles.tennis && player.profiles.tennis.level!==levels.get(player.id)) {
              player.profiles.tennis.level = levels.get(player.id);
              levelCount++;
            }
          }
          E.audit(next,'Ενημέρωση μητρώου Excel',yearCount+' έτη γέννησης · '+levelCount+' επίπεδα τένις',user.name);
          localStorage.setItem(key,JSON.stringify(next));
          db = next;
          results = [];
          storageError = false;
          result.textContent += yearCount+' έτη γέννησης και '+levelCount+' επίπεδα τένις ενημερώθηκαν.';
        } catch (err) {
          result.textContent += 'Η αποθήκευση των ενημερώσεων απέτυχε.';
        }
      } else {
        result.textContent += 'Δεν χρειάστηκαν ενημερώσεις σε υπάρχουσες καρτέλες.';
      }
      preview.querySelector('#apply-registry').onclick = () => {
        const excluded = new Set([...preview.querySelectorAll('[data-registry-row]:not(:checked)')].map(input=>Number(input.dataset.registryRow)));
        const selected = members.filter(m=>!excluded.has(m.row));
        const chosen = mergeRegistryRows(selected);
        if (!chosen.length) return;
        if (!confirm('Θα διαγραφούν οι υπάρχοντες παίκτες, κρατήσεις και αιτήματα. Θα εισαχθούν ' +chosen.length+' εγγραφές μετά από '+(selected.length-chosen.length)+' συγχωνεύσεις. Οι εγκαταστάσεις και οι προπονητές θα διατηρηθούν. Συνέχεια;')) return;
        try {
          const next = replaceMemberRegistry(db,chosen);
          E.audit(next,'Αντικατάσταση μητρώου',chosen.length+' εγγραφές',user.name);
          localStorage.setItem(key,JSON.stringify(next));
          db = next;
          storageError = false;
          current = profileId = null;
          searchText = '';
          results = [];
          go('players');
          toast('Εισήχθησαν '+chosen.length+' εγγραφές παικτών.');
        } catch (err) {
          preview.querySelector('#member-registry-result').textContent = err.message;
        }
      };
    } catch (err) {
      if (preview.isConnected && picker.files[0]===file) preview.textContent = err.message;
    }
  };
}

function excelPhoneText(value) {
  const text = String(value ?? '').trim();
  const scientific = /^\d+(?:[.,]\d+)?e[+-]?\d+$/i.test(text);
  const decimal = /^\d{10,14}[.,]0*$/.test(text);
  if (!scientific && !decimal) return text;
  const number = Number(text.replace(',','.'));
  if (!Number.isSafeInteger(number) || !/^[1-9]\d{9,13}$/.test(String(number))) return text;
  return String(number);
}

function repairStoredPhones(database) {
  let changed = 0;
  for (const player of database.players) {
    for (const key of ['phone','phone2']) {
      if (player[key] == null) continue;
      const clean = excelPhoneText(player[key]);
      if (player[key] !== clean) {
        player[key] = clean;
        changed++;
      }
    }
  }
  return changed;
}

function repairMemberPhones() {
  const next = E.clone(db);
  const changed = repairStoredPhones(next);
  if (!changed) {
    toast('Δεν βρέθηκαν τηλέφωνα σε μορφή Excel προς διόρθωση.');
    return;
  }
  localStorage.setItem(key,JSON.stringify(next));
  db = next;
  storageError = false;
  render();
  toast('Διορθώθηκαν '+changed+' τηλέφωνα.');
}

function duplicatePhone(value) {
  let digits = excelPhoneText(value).replace(/[\s()+.-]/g,'');
  if (/^0030\d{10}$/.test(digits)) digits=digits.slice(4);
  if (/^30\d{10}$/.test(digits)) digits=digits.slice(2);
  return /^[1-9]\d{9}$/.test(digits)?digits:'';
}

function duplicateIdentity(name) {
  const aliases = {ΝΙΚΟΛΑΟΣ:'ΝΙΚΟΣ'};
  return (excelKey(name).match(/[\p{L}]+/gu)||[]).map(word=>aliases[word]||word).sort().join(' ');
}

function duplicateMemberPairs(members) {
  const byPhone = new Map(), pairs = new Map();
  for (const [i,member] of members.entries()) {
    const identity = duplicateIdentity(member.name);
    if (!identity.includes(' ')) continue;
    const phones = new Set([member.phone,member.phone2].map(duplicatePhone).filter(Boolean));
    for (const phone of phones) {
      const match = phone+'|'+identity;
      const previous = byPhone.get(match)||[];
      for (const j of previous) {
        const other = members[j];
        const year = p=>Number(p.birthdate?.slice(0,4)||p.birthYear)||0;
        if (year(member)&&year(other)&&year(member)!==year(other)) continue;
        if (member.birthdate&&other.birthdate&&member.birthdate!==other.birthdate) continue;
        if (['M','F'].includes(member.gender)&&['M','F'].includes(other.gender)&&member.gender!==other.gender) continue;
        pairs.set(j+'|'+i,[j,i]);
      }
      previous.push(i);
      byPhone.set(match,previous);
    }
  }
  return [...pairs.values()];
}

function combinedMember(first,second) {
  const name = second.name.length>first.name.length?second.name:first.name;
  const phones = new Map();
  for (const phone of [first.phone,first.phone2,second.phone,second.phone2].filter(Boolean)) {
    const key = duplicatePhone(phone)||phone;
    if (!phones.has(key)) phones.set(key,excelPhoneText(phone));
  }
  const [phone='',phone2='',...extra] = phones.values();
  const notes=[...new Set([first.notes,second.notes,...extra.map(value=>'Τηλέφωνο: '+value)].filter(Boolean))].join('\n');
  return {...first,name,phone,phone2,notes,birthYear:first.birthYear||second.birthYear,tennisLevel:first.tennisLevel||second.tennisLevel,
    birthdate:first.birthdate||second.birthdate,age:first.age??second.age,
    gender:first.gender==='X'?second.gender:first.gender,
    aliases:[...new Set([first.name,second.name,...(first.aliases||[]),...(second.aliases||[])])].filter(alias=>alias!==name)};
}

function mergeRegistryRows(members) {
  const result = members.slice();
  for (const [i,j] of duplicateMemberPairs(members)) {
    if (!result[i]||!result[j]||!duplicateMemberPairs([result[i],result[j]]).length) continue;
    result[i]=combinedMember(result[i],result[j]);
    result[j]=null;
  }
  return result.filter(Boolean);
}

function mergeExistingMembers(database) {
  const next=E.clone(database);
  const suggestions=duplicateMemberPairs(next.players).map(([i,j])=>[next.players[i],next.players[j]]);
  const merged=[], skipped=[];
  for (const [a,b] of suggestions) {
    const first=E.get(next.players,a.id), second=E.get(next.players,b.id);
    if (!first||!second||!duplicateMemberPairs([first,second]).length) continue;
    const both = ids=>ids?.includes(first.id)&&ids.includes(second.id);
    const slots=[...next.bookings,...next.holds];
    const firstSlots=slots.filter(s=>s.players.includes(first.id));
    const secondSlots=slots.filter(s=>s.players.includes(second.id));
    const blocked=firstSlots.some(x=>secondSlots.some(y=>E.overlap(x,y))) ||
      next.requests.some(r=>both(r.players)||both(r.previousHold?.players)) ||
      next.cancellations?.some(c=>both(c.entries.map(e=>e.player)));
    if (blocked) { skipped.push([first.name,second.name]); continue; }
    const change=id=>id===second.id?first.id:id;
    const ids=list=>[...new Set(list.map(change))];
    function references(item) {
      for (const key of ['players','attended','declined','original']) if (Array.isArray(item[key])) item[key]=ids(item[key]);
      for (const key of ['members','feedback','entries']) for (const entry of item[key]||[]) {
        entry.player=change(entry.player);
        if (entry.replacement) entry.replacement=change(entry.replacement);
      }
      if (item.answers&&Object.hasOwn(item.answers,second.id)) {
        item.answers[first.id]=item.answers[second.id];
        delete item.answers[second.id];
      }
    }
    for (const item of [...slots,...next.requests,...(next.cancellations||[])]) {
      references(item);
      if (item.previousHold) references(item.previousHold);
    }
    Object.assign(first,combinedMember(first,second),{
      profiles:{...second.profiles,...first.profiles},guardians:[...(first.guardians||[]),...(second.guardians||[])]
    });
    next.players=next.players.filter(p=>p.id!==second.id);
    for (const p of next.players) if (p.guardians) {
      const linked=new Set();
      p.guardians=p.guardians.filter(g=>{
        if (!g.memberId) return true;
        g.memberId=change(g.memberId);
        if (g.memberId===p.id||linked.has(g.memberId)) return false;
        linked.add(g.memberId);
        return true;
      });
    }
    const relations=new Map();
    const priority={blocked:3,negative:2,positive:1};
    for (const edge of next.relations) {
      edge.a=change(edge.a);
      edge.b=change(edge.b);
      if (edge.a===edge.b) continue;
      const key=[edge.a,edge.b,edge.sport].join('|');
      if (!relations.has(key)||(priority[edge.state]||0)>(priority[relations.get(key).state]||0)) relations.set(key,edge);
    }
    next.relations=[...relations.values()];
    merged.push([a.name,b.name]);
  }
  return {next,merged,skipped};
}

function reviewMemberDuplicates() {
  const {next,merged,skipped}=mergeExistingMembers(db);
  const list=pairs=>`<ul>${pairs.map(pair=>`<li>${esc(pair.join(' / '))}</li>`).join('')}</ul>`;
  dialog('Διπλοεγγραφές πελατών',`<form>
    <p>${merged.length} συγχωνεύσεις με κοινό τηλέφωνο και συμβατό ονοματεπώνυμο.</p>
    ${merged.length?`<details><summary>Καρτέλες που θα συγχωνευτούν</summary>${list(merged)}</details>`:''}
    ${skipped.length?`<details><summary>${skipped.length} περιπτώσεις με συγκρούσεις συμμετοχής</summary>${list(skipped)}</details>`:''}
    ${merged.length?'<button type="submit">Συγχώνευση διπλοεγγραφών</button>':''}
  </form>`,()=>{
    if (!merged.length) return;
    E.audit(next,'Συγχώνευση πελατών',merged.length+' διπλοεγγραφές',user.name);
    localStorage.setItem(key,JSON.stringify(next));
    db=next;
    profileId=null;
    results=[];
    toast('Συγχωνεύτηκαν '+merged.length+' διπλοεγγραφές.');
  });
}
