import './style.css';
import { readDocx, writeDocx } from './core/docx';
import { analyzeDocx, type DocxAnalysis } from './core/analyzer';
import { applyStyles } from './core/styles';
import {
  applySection,
  normalizeNumberingXml,
} from './core/section';
import { postprocess } from './core/postprocess';
import { GOST_PRESET, DEFAULT_OPTIONS } from './presets/gost';
import type { TransformOptions } from './presets/types';
import { setStatus } from './ui/status';

const app = document.getElementById('app')!;

app.innerHTML = `
  <header class="site-header">
    <div class="logo">
      <span class="logo-mark">§</span>
      <span class="logo-text">ГОСТ-форматтер</span>
    </div>
    <div class="header-actions">
      <a class="header-link" href="#how">Как это работает</a>
      <a class="header-link" href="#features">Возможности</a>
      <button id="themeToggle" class="theme-toggle" type="button" aria-label="Переключить тему">
        <span class="icon moon">☾</span>
        <span class="knob"></span>
        <span class="icon sun">☀</span>
      </button>
    </div>
  </header>

  <div id="dragOverlay" class="drag-overlay">
    <div class="inner">Отпустите файл, чтобы загрузить</div>
  </div>

  <section id="uploadStage" class="stage">
    <div class="kicker">Пошаговая настройка</div>
    <div class="hero">
      <h1>Документ под ГОСТ за секунды</h1>
      <p>Загрузите DOCX — мы приведём шрифт, интервал, отступы, поля, таблицы и нумерацию к требованиям КГУ / ГОСТ.</p>
      <div class="badges">
        <span class="badge">Times New Roman · 14 pt</span>
        <span class="badge">Интервал 1.5</span>
        <span class="badge">Отступ 1.25 см</span>
        <span class="badge">Поля 3 / 1 / 2 / 2 см</span>
        <span class="badge">Таблицы 12 pt</span>
      </div>
    </div>

    <div class="quick-actions">
      <button class="action-btn active" id="btnClean" type="button">
        <span class="action-icon">🧹</span>
        <span>Очистка</span>
      </button>
      <button class="action-btn active" id="btnPageNum" type="button">
        <span class="action-icon">#</span>
        <span>Нумерация</span>
      </button>
      <button class="action-btn" id="btnLetterhead" type="button">
        <span class="action-icon">🏢</span>
        <span>Шапка</span>
      </button>
      <button class="action-btn" id="btnTitlePage" type="button">
        <span class="action-icon">📑</span>
        <span>Титульник</span>
      </button>
    </div>

    <div class="drop-card" id="dropCard">
      <div class="drop-icon" id="dropIcon">⇪</div>
      <div class="title" id="dropTitle">Перетащите .docx в любое место страницы</div>
      <div class="hint" id="dropHint">Файл обрабатывается локально в браузере и никуда не загружается</div>
      <label class="btn" id="pickBtn">
        Выбрать файл
        <input id="fileInput" type="file" accept=".docx" hidden />
      </label>
      <div class="file-actions" id="fileActions" style="display:none">
        <button class="btn" id="replaceBtn" type="button">Заменить файл</button>
        <button class="btn btn-primary" id="editBtn" type="button">Сделать по ГОСТ и скачать</button>
      </div>
    </div>

    <div id="status" class="status"></div>
    <section id="analysisPanel" class="analysis-panel" hidden aria-live="polite"></section>
  </section>

  <div class="modal-backdrop" id="modalClean">
    <div class="modal">
      <div class="modal-head">
        <h3>Очистка отступов и разрывов</h3>
        <button class="modal-close" data-close="modalClean">✕</button>
      </div>
      <div class="modal-body">
        <label>Сокращать повторяющиеся пустые абзацы. Табуляции и разрывы сохраняются, если могут быть значимыми.</label>
        <div class="segmented" id="segClean">
          <button type="button" data-val="on" class="active">Включено</button>
          <button type="button" data-val="off">Выключено</button>
        </div>
      </div>
      <div class="modal-actions">
        <button class="btn btn-primary" data-close="modalClean">Готово</button>
      </div>
    </div>
  </div>

  <div class="modal-backdrop" id="modalPageNum">
    <div class="modal">
      <div class="modal-head">
        <h3>Нумерация страниц</h3>
        <button class="modal-close" data-close="modalPageNum">✕</button>
      </div>
      <div class="modal-body">
        <label>По КГУ: снизу по центру, титул без номера (если он есть), первая страница текста — «2».</label>
        <div class="segmented" id="segPageNum">
          <button type="button" data-val="on" class="active">Включена</button>
          <button type="button" data-val="off">Выключена</button>
        </div>
        <label>Позиция номера:</label>
        <div class="segmented" id="segPos">
          <button type="button" data-val="top">Сверху по центру</button>
          <button type="button" data-val="bottom" class="active">Снизу по центру</button>
        </div>
      </div>
      <div class="modal-actions">
        <button class="btn btn-primary" data-close="modalPageNum">Готово</button>
      </div>
    </div>
  </div>

  <div class="modal-backdrop" id="modalLetterhead">
    <div class="modal">
      <div class="modal-head">
        <h3>Шапка-бланк</h3>
        <button class="modal-close" data-close="modalLetterhead">✕</button>
      </div>
      <div class="modal-body">
        <label>Добавить наименование организации в начало документа:</label>
        <input type="text" id="orgName" value="${DEFAULT_OPTIONS.organizationName}" />
        <div class="segmented" id="segLetterhead">
          <button type="button" data-val="on">Включено</button>
          <button type="button" data-val="off" class="active">Выключено</button>
        </div>
      </div>
      <div class="modal-actions">
        <button class="btn btn-primary" data-close="modalLetterhead">Готово</button>
      </div>
    </div>
  </div>

  <div class="modal-backdrop" id="modalTitlePage">
    <div class="modal">
      <div class="modal-head">
        <h3>Титульный лист</h3>
        <button class="modal-close" data-close="modalTitlePage">✕</button>
      </div>
      <div class="modal-body">
        <div class="segmented" id="segTitle">
          <button type="button" data-val="on">Включено</button>
          <button type="button" data-val="off" class="active">Выключено</button>
        </div>
        <label>Наименование организации</label>
        <input type="text" id="tpOrg" value="${DEFAULT_OPTIONS.organizationName}" />
        <label>Вид документа</label>
        <input type="text" id="tpType" value="${DEFAULT_OPTIONS.documentType}" />
        <label>Название работы</label>
        <input type="text" id="tpTitle" value="${DEFAULT_OPTIONS.documentTitle}" />
        <label>Роль исполнителя</label>
        <input type="text" id="tpRole" value="${DEFAULT_OPTIONS.authorRole}" />
        <label>ФИО исполнителя</label>
        <input type="text" id="tpAuthor" value="${DEFAULT_OPTIONS.authorName}" />
        <label>Проверил</label>
        <input type="text" id="tpReviewer" value="${DEFAULT_OPTIONS.reviewerName}" />
        <label>Город | Год</label>
        <input type="text" id="tpCityYear" value="${DEFAULT_OPTIONS.cityAndYear}" />
      </div>
      <div class="modal-actions">
        <button class="btn btn-primary" data-close="modalTitlePage">Готово</button>
      </div>
    </div>
  </div>

  <section id="how" class="section">
    <div class="section-head">
      <div class="section-tag">Как это работает</div>
      <h2>Три шага до готового документа</h2>
      <p>Никаких настроек и ручного ввода — только загрузка файла и получение результата.</p>
    </div>
    <div class="flow">
      <div class="flow-item">
        <div class="flow-num">1</div>
        <div class="flow-body">
          <h3>Загрузите DOCX</h3>
          <p>Перетащите файл в любое место страницы или выберите через кнопку.</p>
        </div>
      </div>
      <div class="flow-connector"></div>
      <div class="flow-item">
        <div class="flow-num">2</div>
        <div class="flow-body">
          <h3>Нажмите «Сделать по ГОСТ»</h3>
          <p>Мы очистим документ, применим шрифт, интервал, отступы, поля, таблицы и нумерацию.</p>
        </div>
      </div>
      <div class="flow-connector"></div>
      <div class="flow-item">
        <div class="flow-num">3</div>
        <div class="flow-body">
          <h3>Скачайте результат</h3>
          <p>Файл с суффиксом _ГОСТ автоматически сохранится и откроется в Word.</p>
        </div>
      </div>
    </div>
  </section>

  <section id="features" class="features-band">
    <div class="section">
      <div class="section-head">
        <div class="section-tag">Возможности</div>
        <h2>Почему это удобно</h2>
        <p>Обработка идёт прямо в браузере — быстро, приватно и без установки программ.</p>
      </div>
      <div class="features-grid">
        <div class="feature">
          <div class="ico">⚡</div>
          <h3>Мгновенно</h3>
          <p>Файл обрабатывается локально за секунды — ничего не загружается на сервер.</p>
        </div>
        <div class="feature">
          <div class="ico">🎯</div>
          <h3>Точно по требованиям</h3>
          <p>Times New Roman 14 pt, интервал 1.5, отступ 1.25 см, поля 3/1/2/2 см, таблицы 12 pt.</p>
        </div>
        <div class="feature">
          <div class="ico">🧹</div>
          <h3>Чистка «слайдовых» дыр</h3>
          <p>Сокращаем повторяющиеся пустые абзацы, сохраняя табуляции и значимые разрывы.</p>
        </div>
        <div class="feature">
          <div class="ico">📊</div>
          <h3>Таблицы и нумерация</h3>
          <p>Границы, отступы ячеек, шрифт 12 pt и нумерация по правилам КГУ — автоматически.</p>
        </div>
      </div>
    </div>
  </section>

  <footer class="site-footer">
    <div class="footer-inner">
      <div>© ${new Date().getFullYear()} ГОСТ-форматтер · работает локально в браузере</div>
      <div>Сделано по <a href="https://www.consultant.ru/document/cons_doc_LAW_511170/" target="_blank" rel="noopener">ГОСТ Р 7.0.97-2025</a></div>
    </div>
  </footer>
`;

const themeToggle = document.getElementById('themeToggle') as HTMLButtonElement;
const savedTheme = localStorage.getItem('theme') ?? 'dark';
document.documentElement.dataset.theme = savedTheme;

themeToggle.addEventListener('click', () => {
  const next =
    document.documentElement.dataset.theme === 'dark'
      ? 'light'
      : 'dark';

  document.documentElement.dataset.theme = next;
  localStorage.setItem('theme', next);
});

const state: TransformOptions = { ...DEFAULT_OPTIONS };
let pageNumberPosition: 'top' | 'bottom' = 'bottom';

const dragOverlay = document.getElementById('dragOverlay')!;
const fileInput = document.getElementById('fileInput') as HTMLInputElement;
const dropCard = document.getElementById('dropCard')!;
const dropIcon = document.getElementById('dropIcon')!;
const dropTitle = document.getElementById('dropTitle')!;
const dropHint = document.getElementById('dropHint')!;
const pickBtn = document.getElementById('pickBtn')!;
const fileActions = document.getElementById('fileActions')!;
const replaceBtn = document.getElementById('replaceBtn') as HTMLButtonElement;
const editBtn = document.getElementById('editBtn') as HTMLButtonElement;
const analysisPanel = document.getElementById('analysisPanel') as HTMLElement;

const btnClean = document.getElementById('btnClean') as HTMLButtonElement;
const btnPageNum = document.getElementById('btnPageNum') as HTMLButtonElement;
const btnLetterhead = document.getElementById('btnLetterhead') as HTMLButtonElement;
const btnTitlePage = document.getElementById('btnTitlePage') as HTMLButtonElement;

function openModal(id: string): void {
  document.getElementById(id)?.classList.add('open');
}

function closeModal(id: string): void {
  document.getElementById(id)?.classList.remove('open');
}

document.querySelectorAll('[data-close]').forEach(btn => {
  btn.addEventListener('click', () => {
    closeModal((btn as HTMLElement).dataset.close!);
  });
});

document.querySelectorAll('.modal-backdrop').forEach(backdrop => {
  backdrop.addEventListener('click', e => {
    if (e.target === backdrop) {
      backdrop.classList.remove('open');
    }
  });
});

btnClean.addEventListener('click', () => openModal('modalClean'));
btnPageNum.addEventListener('click', () => openModal('modalPageNum'));
btnLetterhead.addEventListener('click', () => openModal('modalLetterhead'));
btnTitlePage.addEventListener('click', () => openModal('modalTitlePage'));

function setupSegment(
  id: string,
  onChange: (val: string) => void,
): void {
  const seg = document.getElementById(id)!;

  seg.addEventListener('click', e => {
    const target = e.target as HTMLElement;

    if (target.tagName !== 'BUTTON') return;

    seg.querySelectorAll('button').forEach(button => {
      button.classList.toggle('active', button === target);
    });

    onChange(target.dataset.val!);
  });
}

setupSegment('segClean', val => {
  state.cleanManualSpacing = val === 'on';
  btnClean.classList.toggle('active', state.cleanManualSpacing);
});

setupSegment('segPageNum', val => {
  state.pageNumbers = val === 'on';
  btnPageNum.classList.toggle('active', state.pageNumbers);
});

setupSegment('segPos', val => {
  pageNumberPosition = val as 'top' | 'bottom';
});

setupSegment('segLetterhead', val => {
  state.addLetterhead = val === 'on';
  btnLetterhead.classList.toggle('active', state.addLetterhead);
});

setupSegment('segTitle', val => {
  state.addTitlePage = val === 'on';
  btnTitlePage.classList.toggle('active', state.addTitlePage);
});

const bindInput = (
  id: string,
  key: keyof TransformOptions,
) => {
  const el = document.getElementById(id) as HTMLInputElement | null;

  el?.addEventListener('input', () => {
    (state[key] as string) = el.value;
  });
};

bindInput('orgName', 'organizationName');
bindInput('tpOrg', 'organizationName');
bindInput('tpType', 'documentType');
bindInput('tpTitle', 'documentTitle');
bindInput('tpRole', 'authorRole');
bindInput('tpAuthor', 'authorName');
bindInput('tpReviewer', 'reviewerName');
bindInput('tpCityYear', 'cityAndYear');

let currentFile: File | null = null;

async function setFile(file: File): Promise<void> {
  if (!file.name.toLowerCase().endsWith('.docx')) {
    setStatus('Нужен файл .docx', 'error');
    return;
  }

  currentFile = file;
  dropCard.classList.add('has-file');
  dropIcon.textContent = '📄';
  dropTitle.textContent = file.name;
  dropHint.textContent = 'Файл готов к обработке';
  pickBtn.style.display = 'none';
  fileActions.style.display = 'flex';
  analysisPanel.hidden = false;
  analysisPanel.innerHTML =
    '<div class="analysis-loading">Анализируем структуру DOCX…</div>';

  setStatus('Файл принят. Выполняем первичный анализ…', 'info');

  try {
    const analysis = await analyzeDocx(await readDocx(file));

    if (currentFile !== file) return;

    renderAnalysis(analysis);

    setStatus(
      'Первичный анализ завершён. Документ готов к следующему этапу.',
      'success',
    );
  } catch (error) {
    if (currentFile !== file) return;

    analysisPanel.replaceChildren();
    analysisPanel.hidden = true;

    setStatus(
      'Не удалось проанализировать DOCX: ' +
        (error as Error).message,
      'error',
    );
  }
}

function renderAnalysis(analysis: DocxAnalysis): void {
  analysisPanel.replaceChildren();

  const heading = document.createElement('h2');
  heading.textContent = 'Предварительный анализ документа';

  const intro = document.createElement('p');
  intro.className = 'analysis-intro';
  intro.textContent =
    'Это инвентаризация содержимого DOCX, а не автоматическое решение об удалении объектов. Подозрительные элементы сначала отмечаются для проверки.';

  const metrics = document.createElement('div');
  metrics.className = 'analysis-metrics';

  for (const metric of analysis.metrics) {
    const card = document.createElement('article');
    card.className = 'analysis-metric';

    const label = document.createElement('span');
    label.textContent = metric.label;

    const value = document.createElement('strong');
    value.textContent = String(metric.value);

    card.append(label, value);

    if (metric.note) {
      const note = document.createElement('small');
      note.textContent = metric.note;
      card.append(note);
    }

    metrics.append(card);
  }

  const findingsTitle = document.createElement('h3');
  findingsTitle.textContent = 'Что требует внимания';

  const findings = document.createElement('div');
  findings.className = 'analysis-findings';

  for (const finding of analysis.findings) {
    const item = document.createElement('article');
    item.className = `analysis-finding ${finding.level}`;

    const title = document.createElement('strong');
    title.textContent = finding.title;

    const detail = document.createElement('p');
    detail.textContent = finding.detail;

    item.append(title, detail);
    findings.append(item);
  }

  analysisPanel.append(
    heading,
    intro,
    metrics,
    findingsTitle,
    findings,
  );
}

function resetCard(): void {
  currentFile = null;
  fileInput.value = '';
  dropCard.classList.remove('has-file');
  dropIcon.textContent = '⇪';
  dropTitle.textContent = 'Перетащите .docx в любое место страницы';
  dropHint.textContent =
    'Файл обрабатывается локально в браузере и никуда не загружается';
  pickBtn.style.display = '';
  fileActions.style.display = 'none';
  setStatus('');
  analysisPanel.hidden = true;
  analysisPanel.replaceChildren();
}

fileInput.addEventListener('change', () => {
  const file = fileInput.files?.[0];

  if (file) {
    setFile(file);
  }
});

replaceBtn.addEventListener('click', () => fileInput.click());

let dragCounter = 0;

window.addEventListener('dragenter', e => {
  e.preventDefault();
  dragCounter++;
  dragOverlay.classList.add('active');
});

window.addEventListener('dragover', e => {
  e.preventDefault();
});

window.addEventListener('dragleave', e => {
  e.preventDefault();
  dragCounter--;

  if (dragCounter <= 0) {
    dragCounter = 0;
    dragOverlay.classList.remove('active');
  }
});

window.addEventListener('drop', e => {
  e.preventDefault();
  dragCounter = 0;
  dragOverlay.classList.remove('active');

  const file = e.dataTransfer?.files?.[0];

  if (file) {
    setFile(file);
  }
});

editBtn.addEventListener('click', async () => {
  if (!currentFile) return;

  try {
    editBtn.disabled = true;
    setStatus('Применяем ГОСТ…', 'info');

    const options: TransformOptions = {
      ...state,
      pageNumberPosition,
      cityAndYear: state.cityAndYear.replace(/\s*\|\s*/g, '\n'),
    };

    // Читаем исходный документ.
    const parts = await readDocx(currentFile);

    // Сначала нормализуем стили.
    const newStyles = parts.stylesXml
      ? applyStyles(parts.stylesXml, GOST_PRESET)
      : undefined;

    // Анализ структуры при обработке должен учитывать
    // уже нормализованные стили.
    const stylesForDocument =
      newStyles ?? parts.stylesXml ?? undefined;

    // Нормализуем настоящие определения списков Word.
    const newNumbering = parts.numberingXml
      ? normalizeNumberingXml(parts.numberingXml)
      : undefined;

    // Затем нормализуем содержимое и секции.
    let newDocument = applySection(
      parts.documentXml,
      GOST_PRESET,
      options,
      stylesForDocument,
    );

    // Титульный лист и шапку добавляем после нормализации
    // основного документа.
    newDocument = postprocess(
      newDocument,
      GOST_PRESET,
      options,
    );

    // Сохраняем обработанные части DOCX.
    const blob = await writeDocx(parts, {
      stylesXml: newStyles,
      documentXml: newDocument,
      numberingXml: newNumbering,
      pageNumbers: options.pageNumbers,
      pageNumberPosition: options.pageNumberPosition,
      hasTitlePage: options.addTitlePage,
    });

    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');

    a.href = url;
    a.download = currentFile.name.replace(
      /\.docx$/i,
      '_ГОСТ.docx',
    );

    document.body.appendChild(a);
    a.click();
    a.remove();

    // Не отзываем URL сразу после click:
    // браузеру нужно время начать загрузку.
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);

    setStatus('Готово! Файл _ГОСТ.docx скачан.', 'success');
  } catch (e) {
    const message = e instanceof Error
      ? e.message
      : 'Неизвестная ошибка';

    setStatus('Ошибка: ' + message, 'error');
  } finally {
    editBtn.disabled = false;
  }
});

void resetCard;