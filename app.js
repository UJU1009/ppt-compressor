(() => {
  const dropZone = document.getElementById('dropZone');
  const fileInput = document.getElementById('fileInput');
  const selectedFileBar = document.getElementById('selectedFileBar');
  const selectedFileName = document.getElementById('selectedFileName');
  const selectedFileSize = document.getElementById('selectedFileSize');
  const btnClearFile = document.getElementById('btnClearFile');
  const targetMBInput = document.getElementById('targetMBInput');
  const presetBtns = document.querySelectorAll('.preset-btn');
  const optPreserveFonts = document.getElementById('optPreserveFonts');
  const optSmartResize = document.getElementById('optSmartResize');
  const optRemoveUnused = document.getElementById('optRemoveUnused');
  const btnStartCompress = document.getElementById('btnStartCompress');
  const errorAlert = document.getElementById('errorAlert');
  const btnCopyUrl = document.getElementById('btnCopyUrl');

  const uploadSection = document.getElementById('uploadSection');
  const progressSection = document.getElementById('progressSection');
  const resultSection = document.getElementById('resultSection');

  const progressFileName = document.getElementById('progressFileName');
  const progressPercent = document.getElementById('progressPercent');
  const progressBar = document.getElementById('progressBar');
  const progressMessage = document.getElementById('progressMessage');

  const resultBanner = document.getElementById('resultBanner');
  const resultStatusIcon = document.getElementById('resultStatusIcon');
  const resultHeadline = document.getElementById('resultHeadline');
  const resultSubline = document.getElementById('resultSubline');
  const btnDownload = document.getElementById('btnDownload');
  const btnReset = document.getElementById('btnReset');

  const warningsBox = document.getElementById('warningsBox');
  const warningsList = document.getElementById('warningsList');
  const retryWithoutFontsWrap = document.getElementById('retryWithoutFontsWrap');
  const btnRetryWithoutFonts = document.getElementById('btnRetryWithoutFonts');

  let currentFile = null;
  let currentDownloadUrl = null;

  function formatBytes(bytes) {
    if (bytes === 0) return '0 B';
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  }

  function showError(msg) {
    if (!msg) {
      errorAlert.classList.add('hidden');
      errorAlert.textContent = '';
      return;
    }
    errorAlert.textContent = msg;
    errorAlert.classList.remove('hidden');
  }

  function updateStartButtonLabel() {
    const mb = Number(targetMBInput.value) || 10;
    btnStartCompress.innerHTML = `
      <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/></svg>
      최고 화질 유지하며 ${mb}MB 이하로 변환 시작
    `;
  }

  function selectFile(file) {
    showError('');
    if (!file) return;
    const lower = file.name.toLowerCase();
    if (lower.endsWith('.ppt')) {
      showError('구버전(.ppt) 파일은 직접 처리할 수 없습니다. PowerPoint에서 ".pptx" 형식으로 저장한 뒤 올려 주세요.');
      return;
    }
    if (!lower.endsWith('.pptx')) {
      showError('PowerPoint 파일(.pptx)만 업로드할 수 있습니다.');
      return;
    }
    currentFile = file;
    selectedFileName.textContent = file.name;
    selectedFileSize.textContent = `원본 크기: ${formatBytes(file.size)}`;
    dropZone.classList.add('hidden');
    selectedFileBar.classList.remove('hidden');
    btnStartCompress.disabled = false;
  }

  function clearFile() {
    currentFile = null;
    fileInput.value = '';
    selectedFileBar.classList.add('hidden');
    dropZone.classList.remove('hidden');
    btnStartCompress.disabled = true;
    showError('');
  }

  btnCopyUrl.addEventListener('click', async () => {
    try {
      await navigator.clipboard.writeText(window.location.href);
      const orig = btnCopyUrl.innerHTML;
      btnCopyUrl.textContent = '✓ 주소가 복사되었습니다!';
      setTimeout(() => {
        btnCopyUrl.innerHTML = orig;
      }, 2000);
    } catch (_) {
      window.prompt('아래 주소를 복사해서 다른 컴퓨터에서 열어 보세요:', window.location.href);
    }
  });

  dropZone.addEventListener('click', () => fileInput.click());
  dropZone.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      fileInput.click();
    }
  });

  ['dragenter', 'dragover'].forEach((evt) => {
    dropZone.addEventListener(evt, (e) => {
      e.preventDefault();
      dropZone.classList.add('drag-over');
    });
  });

  ['dragleave', 'drop'].forEach((evt) => {
    dropZone.addEventListener(evt, (e) => {
      e.preventDefault();
      dropZone.classList.remove('drag-over');
    });
  });

  dropZone.addEventListener('drop', (e) => {
    const file = e.dataTransfer?.files?.[0];
    if (file) selectFile(file);
  });

  fileInput.addEventListener('change', () => {
    const file = fileInput.files?.[0];
    if (file) selectFile(file);
  });

  btnClearFile.addEventListener('click', clearFile);

  presetBtns.forEach((btn) => {
    btn.addEventListener('click', () => {
      presetBtns.forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      targetMBInput.value = btn.dataset.mb;
      updateStartButtonLabel();
    });
  });

  targetMBInput.addEventListener('input', () => {
    presetBtns.forEach((b) => {
      b.classList.toggle('active', b.dataset.mb === targetMBInput.value);
    });
    updateStartButtonLabel();
  });

  async function startCompression(overrideOptions = {}) {
    if (!currentFile) return;
    showError('');

    const preserveFonts =
      overrideOptions.preserveFonts !== undefined
        ? overrideOptions.preserveFonts
        : optPreserveFonts.checked;

    const options = {
      targetMB: Math.min(100, Math.max(1, Number(targetMBInput.value) || 10)),
      preserveFonts,
      smartResize: optSmartResize.checked,
      removeUnusedMedia: optRemoveUnused.checked,
    };

    uploadSection.classList.add('hidden');
    resultSection.classList.add('hidden');
    progressSection.classList.remove('hidden');
    progressFileName.textContent = `${currentFile.name} (${formatBytes(currentFile.size)})`;
    progressPercent.textContent = '3%';
    progressBar.style.width = '3%';
    progressMessage.textContent = '브라우저 엔진이 PPTX를 불러오는 중...';

    try {
      const { blob, report } = await window.PPTXCompressor.compressPptxFile(
        currentFile,
        options,
        (prog) => {
          const pct = Math.min(100, Math.max(0, prog.percent || 0));
          progressPercent.textContent = `${pct}%`;
          progressBar.style.width = `${pct}%`;
          progressMessage.textContent = prog.message || '최적화 중...';
        }
      );

      if (currentDownloadUrl) URL.revokeObjectURL(currentDownloadUrl);
      currentDownloadUrl = URL.createObjectURL(blob);
      renderReport(report, currentDownloadUrl);
    } catch (err) {
      progressSection.classList.add('hidden');
      uploadSection.classList.remove('hidden');
      showError(err?.message || 'PPTX 변환 중 오류가 발생했습니다.');
    }
  }

  function renderReport(report, downloadUrl) {
    progressSection.classList.add('hidden');
    resultSection.classList.remove('hidden');

    if (report.targetAchieved) {
      resultBanner.classList.remove('banner-warn');
      resultStatusIcon.textContent = '✓';
      resultHeadline.textContent = `${report.targetMB}MB 이하 초고화질 변환 완료!`;
      resultSubline.textContent = `${report.outputFileName} · 글자/서식 100% 보존 상태로 안전하게 최적화되었습니다.`;
    } else {
      resultBanner.classList.add('banner-warn');
      resultStatusIcon.textContent = '!';
      resultHeadline.textContent = `최대 압축 완료 (${formatBytes(report.finalSize)})`;
      resultSubline.textContent = `이미지 최적화는 완료했으나 아래 사유로 ${report.targetMB}MB를 초과했습니다.`;
    }

    btnDownload.href = downloadUrl;
    btnDownload.setAttribute('download', report.outputFileName);

    if (report.warnings && report.warnings.length > 0) {
      warningsBox.classList.remove('hidden');
      warningsList.innerHTML = report.warnings.map((w) => `<li>${escapeHtml(w)}</li>`).join('');
      const hasHeavyFonts =
        report.stats.fontsPreserved && report.stats.fontBytes > 1024 * 1024;
      retryWithoutFontsWrap.classList.toggle('hidden', !hasHeavyFonts);
    } else {
      warningsBox.classList.add('hidden');
    }

    document.getElementById('kpiOrigSize').textContent = formatBytes(report.originalSize);
    document.getElementById('kpiSlideCount').textContent = `슬라이드 ${report.slideCount}장 · 이미지 ${report.stats.totalImages}개`;

    document.getElementById('kpiFinalSize').textContent = formatBytes(report.finalSize);
    document.getElementById('kpiSavedPercent').textContent =
      report.savedBytes > 0
        ? `${formatBytes(report.savedBytes)} 절감 (-${report.savedPercent}%)`
        : '원본 화질 그대로 유지';

    const p = report.appliedProfile;
    document.getElementById('kpiProfileLabel').textContent = p.label;
    document.getElementById('kpiProfileSpec').textContent =
      p.level >= 0
        ? `JPEG Q${p.jpegQ} · 다단계 고선명 리샘플링 · 최대 ${p.dpi} DPI`
        : '이미지 재인코딩 없음 (무손실)';

    document.getElementById('kpiProtectStatus').textContent = report.stats.fontsPreserved
      ? '폰트·텍스트 100% 유지'
      : '텍스트 유지 (폰트 제외)';
    document.getElementById('kpiElapsed').textContent = `벡터 ${report.stats.vectorCount}개 보존 · ${(report.elapsedMs / 1000).toFixed(1)}초 소요`;

    const categories = [
      { key: 'images', name: '사진·이미지' },
      { key: 'fonts', name: '임베디드 폰트' },
      { key: 'avMedia', name: '동영상·오디오' },
      { key: 'vectors', name: '벡터·수식·차트' },
      { key: 'xmlAndOther', name: '슬라이드 XML·기타' },
    ];
    const maxBytes = Math.max(
      1,
      ...categories.map((c) => Math.max(report.breakdown.before[c.key].bytes, report.breakdown.after[c.key].bytes))
    );

    const breakdownEl = document.getElementById('breakdownContainer');
    breakdownEl.innerHTML = categories
      .filter((c) => report.breakdown.before[c.key].bytes > 0 || report.breakdown.after[c.key].bytes > 0)
      .map((c) => {
        const b = report.breakdown.before[c.key].bytes;
        const a = report.breakdown.after[c.key].bytes;
        const bPct = Math.max(1, Math.round((b / maxBytes) * 100));
        const aPct = a > 0 ? Math.max(1, Math.round((a / maxBytes) * 100)) : 0;
        return `
          <div class="breakdown-row">
            <div class="breakdown-name">${c.name}</div>
            <div class="breakdown-bars">
              <div class="bar-track" title="변환 전: ${formatBytes(b)}">
                <div class="bar-before" style="width:${bPct}%"></div>
              </div>
              <div class="bar-track" title="변환 후: ${formatBytes(a)}">
                <div class="bar-after" style="width:${aPct}%"></div>
              </div>
            </div>
            <div class="breakdown-nums">
              ${formatBytes(b)} → <strong>${formatBytes(a)}</strong>
            </div>
          </div>
        `;
      })
      .join('');

    const historyEl = document.getElementById('searchHistoryList');
    historyEl.innerHTML = (report.searchHistory || [])
      .map((h) => {
        const isSelected = h.label === p.label && h.size === report.finalSize;
        const cls = isSelected
          ? 'history-chip chip-selected'
          : h.passed
          ? 'history-chip chip-pass'
          : 'history-chip';
        const spec = h.jpegQ ? ` (Q${h.jpegQ})` : '';
        return `<span class="${cls}">${escapeHtml(h.label)}${spec} → ${formatBytes(h.size)} ${isSelected ? '★ 선택' : h.passed ? '✓' : '초과'}</span>`;
      })
      .join('');

    const details = report.imageDetails || [];
    document.getElementById('imageDetailCount').textContent = String(details.length);
    const tbody = document.getElementById('imageDetailBody');
    tbody.innerHTML = details
      .map((item) => {
        const savedPct =
          item.origSize > 0
            ? (((item.origSize - item.newSize) / item.origSize) * 100).toFixed(1)
            : '0.0';
        let tagCls = 'tag-status';
        if (item.status === '화질 최적화') tagCls += ' tag-opt';
        else if (item.status === '포맷 최적화') tagCls += ' tag-conv';
        else if (item.status === '미사용 제거') tagCls += ' tag-del';

        return `
          <tr>
            <td>${escapeHtml(item.name)}</td>
            <td><span class="${tagCls}">${escapeHtml(item.status)}</span></td>
            <td>${escapeHtml(item.origFormat)} → ${escapeHtml(item.newFormat)}</td>
            <td>${escapeHtml(item.origDim)} → ${escapeHtml(item.newDim)}</td>
            <td>${formatBytes(item.origSize)}</td>
            <td><strong>${formatBytes(item.newSize)}</strong></td>
            <td>${item.origSize > item.newSize ? `-${savedPct}%` : '0%'}</td>
          </tr>
        `;
      })
      .join('');
  }

  function escapeHtml(str) {
    return String(str ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  btnStartCompress.addEventListener('click', () => startCompression());
  btnRetryWithoutFonts.addEventListener('click', () => {
    optPreserveFonts.checked = false;
    startCompression({ preserveFonts: false });
  });
  btnReset.addEventListener('click', () => {
    resultSection.classList.add('hidden');
    uploadSection.classList.remove('hidden');
    clearFile();
  });

  updateStartButtonLabel();
})();
