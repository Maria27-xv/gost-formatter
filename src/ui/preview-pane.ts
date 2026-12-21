import { renderAsync } from 'docx-preview';

export async function renderPreview(blob: Blob, container: HTMLElement): Promise<void> {
  container.innerHTML = '';

  const temp = document.createElement('div');
  temp.className = 'docx-preview';
  container.appendChild(temp);

  await renderAsync(blob, temp, undefined, {
    className: 'docx-preview',
    inWrapper: true,
    ignoreWidth: false,
    ignoreHeight: false,
    breakPages: true,
    renderHeaders: true,
    renderFooters: true,
    useBase64URL: true,
  });

  const wrapper = temp.querySelector('.docx-wrapper') as HTMLElement | null;
  if (!wrapper) return;

  // Контейнер-подложка, чтобы листы чётко отделялись друг от друга
  wrapper.style.background = '#1b1628';
  wrapper.style.padding = '32px 16px';
  wrapper.style.display = 'flex';
  wrapper.style.flexDirection = 'column';
  wrapper.style.alignItems = 'center';
  wrapper.style.gap = '32px';
  wrapper.style.borderRadius = '12px';

  const pages = Array.from(wrapper.querySelectorAll('section.docx')) as HTMLElement[];
  const total = pages.length;

  pages.forEach((page, index) => {
    // Белый лист с чёткой тенью и рамкой, как в Word/Google Docs
    page.style.background = '#ffffff';
    page.style.color = '#111111';
    page.style.position = 'relative';
    page.style.boxShadow = '0 4px 24px rgba(0,0,0,0.5), 0 0 0 1px rgba(255,255,255,0.08)';
    page.style.borderRadius = '2px';
    page.style.overflow = 'hidden';
    page.style.padding = '20mm 15mm 20mm 30mm';
    page.style.width = '210mm';
    page.style.minHeight = '297mm';
    page.style.margin = '0';
    page.style.boxSizing = 'border-box';

    // Плашка-номер страницы сверху по центру
    const badge = document.createElement('div');
    badge.textContent = `Страница ${index + 1} из ${total}`;
    badge.style.cssText = `
      position: absolute;
      top: 8px;
      left: 50%;
      transform: translateX(-50%);
      background: rgba(124, 58, 237, 0.9);
      color: #fff;
      font: 600 11px system-ui, sans-serif;
      padding: 3px 10px;
      border-radius: 999px;
      pointer-events: none;
    `;
    page.appendChild(badge);

    // Масштабируем под ширину контейнера
    const containerWidth = container.clientWidth - 32;
    const pageWidthPx = 794; // 210mm при 96dpi
    const scale = Math.min(1, containerWidth / pageWidthPx);
    if (scale < 1) {
      page.style.transform = `scale(${scale})`;
      page.style.transformOrigin = 'top center';
      page.style.marginBottom = `${-page.offsetHeight * (1 - scale)}px`;
    }
  });

  container.scrollTop = 0;
}