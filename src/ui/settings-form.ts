import type { Preset } from '../presets/types';

export function renderSettingsForm(container: HTMLElement, preset: Preset): void {
  container.innerHTML = `
    <div class="field">
      <label>Шрифт</label>
      <input id="font" type="text" value="${preset.font}" />
    </div>
    <div class="field">
      <label>Кегль (pt)</label>
      <input id="fontSize" type="number" min="8" max="36" value="${preset.fontSizePt}" />
    </div>
    <div class="field">
      <label>Межстрочный интервал</label>
      <select id="lineSpacing">
        <option value="1" ${preset.lineSpacing === 1 ? 'selected' : ''}>1</option>
        <option value="1.5" ${preset.lineSpacing === 1.5 ? 'selected' : ''}>1.5</option>
      </select>
    </div>
    <div class="field">
      <label>Абзацный отступ (см)</label>
      <input id="firstLineIndent" type="number" step="0.05" value="${preset.firstLineIndentCm}" />
    </div>
    <fieldset>
      <legend>Поля (см)</legend>
      <div class="field"><label>Верх</label><input id="marginTop" type="number" step="0.1" value="${preset.marginsCm.top}" /></div>
      <div class="field"><label>Право</label><input id="marginRight" type="number" step="0.1" value="${preset.marginsCm.right}" /></div>
      <div class="field"><label>Низ</label><input id="marginBottom" type="number" step="0.1" value="${preset.marginsCm.bottom}" /></div>
      <div class="field"><label>Лево</label><input id="marginLeft" type="number" step="0.1" value="${preset.marginsCm.left}" /></div>
    </fieldset>
    <div class="field">
      <label><input id="justify" type="checkbox" ${preset.justify ? 'checked' : ''} /> Выравнивание по ширине</label>
    </div>
  `;
}

export function readSettingsForm(): Preset {
  const val = (id: string) => (document.getElementById(id) as HTMLInputElement).value;
  const num = (id: string) => Number(val(id));
  return {
    font: val('font'),
    fontSizePt: num('fontSize'),
    lineSpacing: num('lineSpacing') as 1 | 1.5,
    firstLineIndentCm: num('firstLineIndent'),
    marginsCm: {
      top: num('marginTop'),
      right: num('marginRight'),
      bottom: num('marginBottom'),
      left: num('marginLeft'),
    },
    justify: (document.getElementById('justify') as HTMLInputElement).checked,
  };
}