// ============================================================================
// Logic cho Trang Dịch xuôi (forward.html)
// Hiển thị dạng bảng Excel: Cột 1 Tiếng Anh | Cột 2 Tiếng Việt | Cột 3 Ghi chú
// ============================================================================

import {
  state,
  getMyTranslatorKey,
  getForwardFieldValue,
  calcForwardProgress,
  getMyForwardSubmissions,
  getFilteredForwardItemIds,
  getItemOrdinal,
  stripLeadingNumber,
  toSentenceCase,
  renderSubmissionBadge,
  renderFilterBar,
  escapeHtml,
  registerCommonWindowHandlers,
  bootPage
} from './common.js';

function renderForwardPage() {
  const main = document.getElementById('app-content');
  if (!main || !state.currentUser) return;

  const myKey = getMyTranslatorKey();
  const p = calcForwardProgress(myKey);
  const filteredIds = getFilteredForwardItemIds();
  const submitted = getMyForwardSubmissions().length > 0;
  const isAllDone = p.total > 0 && p.completed >= p.total;

  main.innerHTML = `
    <div class="space-y-4">
      <div class="bg-white rounded-2xl px-5 py-3.5 border border-sky-100 shadow-sm flex flex-wrap items-center justify-between gap-3">
        <div class="flex items-center gap-2.5 flex-wrap">
          <h2 class="text-lg font-bold text-sky-950">Dịch xuôi</h2>
          <span id="forward-progress-badge" class="px-2.5 py-0.5 text-sm font-bold rounded-full bg-sky-100 text-sky-800 border border-sky-200">
            ${p.completed}/${p.total} (${p.percent}%)
          </span>
          ${renderSubmissionBadge()}
        </div>
        <div class="flex items-center gap-2 flex-wrap">
          <span id="auto-save-status" class="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-xl bg-emerald-50 text-emerald-700 border border-emerald-200">
            <span class="w-2 h-2 rounded-full bg-emerald-500"></span>
            <span>Đã tự động lưu</span>
          </span>
          <button type="button" onclick="openOriginalPreviewModal()" class="px-3.5 py-2 text-sm font-semibold rounded-xl border border-sky-200 bg-sky-50 hover:bg-sky-100 text-sky-900 shadow-sm transition">
            Xem bản gốc
          </button>
          <button type="button" onclick="openSubmittedModal('MINE')" class="px-3.5 py-2 text-sm font-semibold rounded-xl border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 shadow-sm transition">
            Xem bản đã gửi
          </button>
          <button id="btn-submit-forward" type="button" onclick="confirmSubmitForwardTranslation()" title="${isAllDone ? 'Gửi toàn bộ bản dịch cho Điều phối viên' : 'Cần hoàn thành tất cả các mục trước khi gửi'}" class="px-4 py-2 text-sm font-bold rounded-xl shadow-sm transition ${isAllDone ? 'bg-emerald-600 hover:bg-emerald-700 text-white' : 'bg-slate-200 hover:bg-slate-300 text-slate-600'}">
            ${submitted ? 'Gửi bản dịch mới' : 'Gửi bản dịch'}
          </button>
        </div>
      </div>

      ${renderFilterBar({ showSearch: false })}

      ${filteredIds.length === 0 ? `
        <div class="bg-white rounded-2xl p-6 text-center text-base text-slate-500 border border-sky-100">Không có mục nào khớp với bộ lọc hiện tại.</div>
      ` : `
        <div class="bg-white rounded-2xl border border-slate-300 shadow-sm overflow-hidden">
          <div class="overflow-x-auto">
            <table class="w-full min-w-[780px] border-collapse table-fixed">
              <thead>
                <tr class="bg-sky-100/90 text-sky-950 text-xs sm:text-sm font-bold uppercase tracking-wide border-b border-slate-300">
                  <th class="w-14 py-3 px-2 text-center border-r border-slate-300 bg-slate-100 text-slate-600">STT</th>
                  <th class="w-[34%] py-3 px-3.5 text-left border-r border-slate-300">TIẾNG ANH</th>
                  <th class="w-[40%] py-3 px-3.5 text-left border-r border-slate-300">TIẾNG VIỆT</th>
                  <th class="w-[26%] py-3 px-3.5 text-left">GHI CHÚ</th>
                </tr>
              </thead>
              <tbody class="divide-y divide-slate-300 text-sm sm:text-base">
                ${filteredIds.map(id => {
                  const item = state.items[id];
                  const itemNo = getItemOrdinal(id);
                  const currentText = getForwardFieldValue(id, 'text');
                  const isDone = currentText.trim().length > 0;
                  return `
                    <tr data-forward-row="${id}" class="bg-white hover:bg-sky-50/30 transition-colors">
                      <td class="py-2.5 px-2 text-center align-middle border-r border-slate-300 bg-slate-50/90 select-none">
                        <div id="row-num-${id}" class="text-xs font-bold ${isDone ? 'text-emerald-700' : 'text-slate-500'}">${itemNo}</div>
                      </td>
                      <td class="py-2.5 px-3.5 text-left align-middle border-r border-slate-300 bg-slate-50/40 text-sky-950 leading-relaxed whitespace-pre-wrap break-words">${escapeHtml(toSentenceCase(stripLeadingNumber(item.source)))}</td>
                      <td onclick="this.querySelector('textarea')?.focus()" class="p-0 text-left align-middle border-r border-slate-300 cursor-text focus-within:bg-sky-50/40 focus-within:ring-2 focus-within:ring-inset focus-within:ring-sky-400">
                        <textarea
                          rows="1"
                          data-bind-forward="${id}:text"
                          oninput="updateForwardField('${id}', 'text', this.value); autoResizeTextarea(this)"
                          onblur="flushAutoSaveForwardDrafts()"
                          class="w-full px-3 py-2.5 text-left text-sm sm:text-base leading-relaxed bg-transparent text-sky-950 focus:outline-none resize-none overflow-hidden block"
                        >${escapeHtml(currentText)}</textarea>
                      </td>
                      <td onclick="this.querySelector('textarea')?.focus()" class="p-0 text-left align-middle cursor-text focus-within:bg-sky-50/40 focus-within:ring-2 focus-within:ring-inset focus-within:ring-sky-400">
                        <textarea
                          rows="1"
                          data-bind-forward="${id}:note"
                          oninput="updateForwardField('${id}', 'note', this.value); autoResizeTextarea(this)"
                          onblur="flushAutoSaveForwardDrafts()"
                          class="w-full px-3 py-2.5 text-left text-sm sm:text-base leading-relaxed bg-transparent text-slate-700 focus:outline-none resize-none overflow-hidden block"
                        >${escapeHtml(getForwardFieldValue(id, 'note'))}</textarea>
                      </td>
                    </tr>
                  `;
                }).join('')}
              </tbody>
            </table>
          </div>
        </div>
      `}
    </div>
  `;

  // Tự căn chỉnh chiều cao các ô nhập liệu vừa khít nội dung để căn giữa dọc chuẩn xác
  main.querySelectorAll('textarea[data-bind-forward]').forEach(ta => {
    ta.style.height = 'auto';
    ta.style.height = `${ta.scrollHeight}px`;
  });
}

registerCommonWindowHandlers();
bootPage('forward', renderForwardPage);
