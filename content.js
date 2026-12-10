(() => {
  if (!location.pathname.endsWith("/htmlpresent")) return;

  const sleep = (ms) => new Promise(resolve => setTimeout(resolve, ms));

  function extractSlideText() {
    // У HTML-представленні Google Slides текст слайдів присутній у DOM.
    const bodyText = document.body?.innerText || "";
    return bodyText
      .replace(/\u00a0/g, " ")
      .replace(/[ \t]+/g, " ")
      .replace(/\n{3,}/g, "\n\n")
      .trim();
  }

  function crc32(bytes) {
    let c = -1;
    for (let i = 0; i < bytes.length; i++) {
      c ^= bytes[i];
      for (let j = 0; j < 8; j++) c = (c >>> 1) ^ (0xEDB88320 & -(c & 1));
    }
    return (c ^ -1) >>> 0;
  }

  function makeZip(files) {
    const enc = new TextEncoder();
    const local = [], central = [];
    let offset = 0;
    const u16 = (n) => [n & 255, (n >>> 8) & 255];
    const u32 = (n) => [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255];
    for (const [name, content] of Object.entries(files)) {
      const nameBytes = enc.encode(name);
      const data = content instanceof Uint8Array ? content : enc.encode(content);
      const crc = crc32(data);
      const localHeader = new Uint8Array([
        ...u32(0x04034b50), ...u16(20), ...u16(0), ...u16(0), ...u16(0), ...u16(0),
        ...u32(crc), ...u32(data.length), ...u32(data.length), ...u16(nameBytes.length), ...u16(0)
      ]);
      local.push(localHeader, nameBytes, data);
      const centralHeader = new Uint8Array([
        ...u32(0x02014b50), ...u16(20), ...u16(20), ...u16(0), ...u16(0), ...u16(0), ...u16(0),
        ...u32(crc), ...u32(data.length), ...u32(data.length), ...u16(nameBytes.length), ...u16(0),
        ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(offset)
      ]);
      central.push(centralHeader, nameBytes);
      offset += localHeader.length + nameBytes.length + data.length;
    }
    const centralSize = central.reduce((s, a) => s + a.length, 0);
    const count = Object.keys(files).length;
    const end = new Uint8Array([
      ...u32(0x06054b50), ...u16(0), ...u16(0), ...u16(count), ...u16(count),
      ...u32(centralSize), ...u32(offset), ...u16(0)
    ]);
    return new Blob([...local, ...central, end], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  }

  function xmlEscape(value) {
    return String(value ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;")
      .replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;");
  }

  function colName(n) {
    let s = "";
    while (n) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }

  function cell(ref, value, numeric = false, style = 0) {
    if (numeric) return `<c r="${ref}" s="${style}"><v>${Number(value)}</v></c>`;
    return `<c r="${ref}" t="inlineStr" s="${style}"><is><t xml:space="preserve">${xmlEscape(value)}</t></is></c>`;
  }

  async function unzipEntries(buffer) {
    const bytes = new Uint8Array(buffer);
    const view = new DataView(buffer);
    let eocd = -1;
    for (let p = bytes.length - 22; p >= Math.max(0, bytes.length - 65557); p--) {
      if (view.getUint32(p, true) === 0x06054b50) { eocd = p; break; }
    }
    if (eocd < 0) throw new Error("Не вдалося прочитати Excel-шаблон.");
    const count = view.getUint16(eocd + 10, true);
    let p = view.getUint32(eocd + 16, true);
    const decoder = new TextDecoder();
    const files = {};
    for (let i = 0; i < count; i++) {
      if (view.getUint32(p, true) !== 0x02014b50) throw new Error("Пошкоджений Excel-шаблон.");
      const method = view.getUint16(p + 10, true);
      const compressedSize = view.getUint32(p + 20, true);
      const nameLen = view.getUint16(p + 28, true);
      const extraLen = view.getUint16(p + 30, true);
      const commentLen = view.getUint16(p + 32, true);
      const localOffset = view.getUint32(p + 42, true);
      const name = decoder.decode(bytes.slice(p + 46, p + 46 + nameLen));
      const localNameLen = view.getUint16(localOffset + 26, true);
      const localExtraLen = view.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + localNameLen + localExtraLen;
      const compressed = bytes.slice(dataStart, dataStart + compressedSize);
      let raw;
      if (method === 0) raw = compressed;
      else if (method === 8) {
        const stream = new Blob([compressed]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
        raw = new Uint8Array(await new Response(stream).arrayBuffer());
      } else throw new Error(`Непідтримуваний тип стиснення у шаблоні: ${method}`);
      files[name] = (name.endsWith(".xml") || name.endsWith(".rels")) ? decoder.decode(raw) : raw;
      p += 46 + nameLen + extraLen + commentLen;
    }
    return files;
  }

  async function createWorkbook(questions) {
    const templateResponse = await fetch(chrome.runtime.getURL("KahootQuizTemplate.xlsx"));
    if (!templateResponse.ok) throw new Error("Не вдалося завантажити Excel-шаблон розширення.");
    const files = await unzipEntries(await templateResponse.arrayBuffer());
    let shared = files["xl/sharedStrings.xml"];
    let sheet = files["xl/worksheets/sheet1.xml"];
    if (!shared || !sheet) throw new Error("У шаблоні не знайдено аркуш або sharedStrings.");

    let nextIndex = Number(shared.match(/uniqueCount="(\d+)"/)?.[1] || 0);
    const newStrings = [];
    const escapeXml = (v) => String(v ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;")
      .replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&apos;");

    function replaceCell(xml, ref, value, isNumber = false) {
      const re = new RegExp(`<c r="${ref}"([^>]*?)(?:\\s*/>|>([\\s\\S]*?)<\\/c>)`);
      const match = xml.match(re);
      if (!match) throw new Error(`У шаблоні не знайдено клітинку ${ref}.`);
      let attrs = match[1].replace(/\s+t="[^"]*"/g, "");
      if (isNumber) {
        return xml.replace(re, `<c r="${ref}"${attrs}><v>${Number(value)}</v></c>`);
      }
      const index = nextIndex++;
      newStrings.push(`<si><t xml:space="preserve">${escapeXml(value)}</t></si>`);
      return xml.replace(re, `<c r="${ref}"${attrs} t="s"><v>${index}</v></c>`);
    }

    for (let i = 0; i < 20; i++) {
      const q = questions[i];
      const row = i + 9;
      sheet = replaceCell(sheet, `A${row}`, i + 1, true);
      sheet = replaceCell(sheet, `B${row}`, q.question);
      for (let a = 0; a < 4; a++) sheet = replaceCell(sheet, `${colName(a + 3)}${row}`, q.answers[a]);
      sheet = replaceCell(sheet, `G${row}`, 60, true);
      sheet = replaceCell(sheet, `H${row}`, q.correctAnswers.join(","));
    }

    shared = shared.replace(/count="\d+"/, `count="${nextIndex}"`)
      .replace(/uniqueCount="\d+"/, `uniqueCount="${nextIndex}"`)
      .replace("</sst>", `${newStrings.join("")}</sst>`);
    files["xl/sharedStrings.xml"] = shared;
    files["xl/worksheets/sheet1.xml"] = sheet;
    return makeZip(files);
  }

  const schema = {
    type: "object", additionalProperties: false, required: ["questions"],
    properties: { questions: { type: "array", minItems: 20, maxItems: 20, items: {
      type: "object", additionalProperties: false,
      required: ["question", "answers", "correctAnswers"],
      properties: {
        question: { type: "string" },
        answers: { type: "array", minItems: 4, maxItems: 4, items: { type: "string" } },
        correctAnswers: { type: "array", minItems: 1, maxItems: 4, items: { type: "integer", enum: [1,2,3,4] } }
      }
    } } }
  };

  async function generateQuiz(sourceText) {
    const { openaiApiKey, model = "gpt-4o-mini" } = await chrome.storage.local.get(["openaiApiKey", "model"]);
    if (!openaiApiKey) throw new Error("Не знайдено API key. Відкрий розширення та збережи ключ.");
    const response = await fetch("https://api.openai.com/v1/chat/completions", {
      method: "POST",
      headers: { "Content-Type": "application/json", "Authorization": `Bearer ${openaiApiKey}` },
      body: JSON.stringify({
        model,
        messages: [
          { role: "system", content: `Ти — генератор якісних навчальних Kahoot-тестів українською мовою.

На основі наданого тексту або файлу створи рівно 20 запитань, перевіряючи **виключно теоретичні знання про мови програмування, бібліотеки, фреймворки та інструменти, які використовуються в матеріалі.**

### Що перевіряти
- Призначення та можливості мов програмування.
- Функціонал бібліотек і фреймворків.
- Призначення інструментів і середовищ розробки.
- Теоретичні принципи роботи технологій.
- Особливості та відмінності між технологіями.

### Що заборонено
- Запитання про конкретні скрипти, написані в матеріалі.
- Змінні, функції, методи та класи, створені автором коду.
- Аналіз, читання або прогнозування результату виконання коду.
- Практичні завдання, вправи та контекст проведення уроку.
- Запитання про те, що саме було написано або зроблено в коді.

Не використовуй код як джерело запитань. Навіть якщо в ньому є цікаві приклади, перевіряй лише загальний функціонал технологій, які застосовуються. Якщо теоретичної інформації про певну технологію недостатньо, не вигадуй фактів.

### Формат тесту
- Рівно 20 запитань.
- Кожне запитання — максимум 120 символів.
- Рівно 4 варіанти відповіді, кожен — максимум 75 символів.
- Час на кожне запитання — 60 секунд.
- Правильна відповідь може бути одна або декілька.
- У полі "correctAnswers" вказуй номери правильних варіантів від 1 до 4.

### Якість відповідей
- Усі чотири варіанти мають бути правдоподібними.
- Використовуй схожі за змістом поняття, технології та функціональні можливості як відволікаючі варіанти.
- Неправильні відповіді мають бути достатньо переконливими, щоб вимагати знання теми.
- Не використовуй очевидно безглузді або жартівливі варіанти.
- Усі варіанти мають бути приблизно однаковими за довжиною.
- Правильна відповідь не повинна систематично бути найдовшою або найдетальнішою.
- Випадково розподіляй позиції правильних відповідей.
- Не використовуй «усі відповіді правильні» або «жодна з відповідей».

### Перевірка перед відповіддю
Переконайся, що кожне запитання перевіряє теоретичні знання про технології, а не запам'ятовування конкретного коду. Перевір кількість запитань, довжину тексту, кількість варіантів та правильні відповіді.

Поверни виключно JSON відповідно до заданої схеми. Не додавай пояснень, Markdown або тексту поза JSON.` },
          { role: "user", content: `Створи рівно 20 запитань Kahoot за цією презентацією. Обмеження: питання до 120 символів, кожна відповідь до 75 символів. correctAnswers — номери правильних варіантів від 1 до 4.\n\nТЕКСТ ПРЕЗЕНТАЦІЇ:\n${sourceText.slice(0, 90000)}` }
        ],
        response_format: { type: "json_schema", json_schema: { name: "kahoot_quiz", strict: true, schema } },
        max_completion_tokens: 7000
      })
    });
    const data = await response.json();
    if (!response.ok) throw new Error(data.error?.message || `OpenAI API помилка: ${response.status}`);
    const content = data.choices?.[0]?.message?.content;
    if (!content) throw new Error("OpenAI не повернув текст відповіді.");
    const parsed = JSON.parse(content);
    if (!Array.isArray(parsed.questions) || parsed.questions.length !== 20) throw new Error("Модель повернула не 20 запитань.");
    return parsed.questions.map((q, i) => {
      const question = String(q.question || "").trim();
      const answers = (q.answers || []).map(a => String(a).trim());
      const correctAnswers = [...new Set(q.correctAnswers || [])].filter(n => [1,2,3,4].includes(n));
      if (!question || answers.length !== 4 || answers.some(a => !a) || !correctAnswers.length) throw new Error(`Некоректне запитання №${i+1}.`);
      if (question.length > 120 || answers.some(a => a.length > 75)) throw new Error(`Перевищено ліміт символів у запитанні №${i+1}. Спробуй згенерувати ще раз.`);
      return { question, answers, correctAnswers };
    });
  }

  async function run() {
    await sleep(2500);
    const source = extractSlideText();
    if (source.length < 80) {
      alert("Не вдалося отримати достатньо тексту зі слайдів. Перевір, чи презентація відкривається у HTML-представленні та чи маєш до неї доступ.");
      return;
    }
    try {
      document.title = "Створення Kahoot…";
      const questions = await generateQuiz(source);
      const blob = await createWorkbook(questions);
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "KahootQuiz.xlsx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 30000);
      alert("Готово! Kahoot на 20 запитань завантажено у KahootQuiz.xlsx");
    } catch (error) {
      console.error(error);
      alert(`Не вдалося створити Kahoot:\n${error.message}`);
    }
  }

  run();
})();