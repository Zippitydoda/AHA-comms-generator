/* KHC Communication Merge Studio — Autocomplete School Picker & Batch Selection */

const SCHOOL_PICKER_MAX_SUGGESTIONS = 50;

function highlightSchoolNameMatch(schoolName, query) {
  const name = String(schoolName || "");
  const q = cleanStr(query);
  if (!q) return escapeHtml(name);

  const matchStart = name.toLowerCase().indexOf(q.toLowerCase());
  if (matchStart === -1) return escapeHtml(name);

  const matchEnd = matchStart + q.length;
  return (
    escapeHtml(name.slice(0, matchStart)) +
    `<mark class="search-match">${escapeHtml(name.slice(matchStart, matchEnd))}</mark>` +
    escapeHtml(name.slice(matchEnd))
  );
}

function getSchoolSearchRank(nameLower, queryLower) {
  if (nameLower.startsWith(queryLower)) return 0;
  if (nameLower.includes(` ${queryLower}`)) return 1;
  return 2;
}

function getMatchingSchoolsForQuery(query) {
  const qLower = cleanStr(query).toLowerCase();
  const matches = [];
  let alreadySelectedCount = 0;
  let totalAvailableCount = 0;

  for (let idx = 0; idx < state.schools.length; idx++) {
    const row = state.schools[idx];
    if (!row) continue;
    const name = cleanStr(row["School Name"]);
    const nameLower = name.toLowerCase();

    if (!row._selected) {
      totalAvailableCount++;
    }

    if (qLower && !nameLower.includes(qLower)) {
      continue;
    }

    if (row._selected) {
      alreadySelectedCount++;
      continue;
    }

    matches.push({
      idx,
      name: name || `School ${idx + 1}`,
      rank: qLower ? getSchoolSearchRank(nameLower, qLower) : 0,
    });
  }

  matches.sort((a, b) => {
    if (a.rank !== b.rank) return a.rank - b.rank;
    return a.name.localeCompare(b.name, undefined, { sensitivity: "base" });
  });

  return {
    matches,
    alreadySelectedCount,
    totalAvailableCount,
  };
}

function syncAfterBatchSelectionChange({ reloadEditor = true, triggerRender = true } = {}) {
  clearGeneratedOutputs();
  renderSchoolPicker();
  renderSchoolsTable();
  syncLiveStudioControls({ reloadEditor, triggerRender });
  scheduleOutlookQueueRebuild(60);
}

function addSchoolToBatch(schoolIdx, { focusPreview = true, clearQuery = true } = {}) {
  if (!Number.isInteger(schoolIdx) || schoolIdx < 0 || schoolIdx >= state.schools.length) {
    return false;
  }
  const row = state.schools[schoolIdx];
  if (!row) return false;

  row._selected = true;
  if (!state.schoolPicker.selectedOrder.includes(schoolIdx)) {
    state.schoolPicker.selectedOrder.push(schoolIdx);
  }
  if (focusPreview || state.preview.schoolIdx < 0) {
    state.preview.schoolIdx = schoolIdx;
  }

  if (clearQuery) {
    state.schoolPicker.query = "";
    const inputEl = document.getElementById("schoolSearchInput");
    if (inputEl) inputEl.value = "";
    state.schoolPicker.isOpen = false;
    state.schoolPicker.activeIndex = -1;
  }

  syncAfterBatchSelectionChange({ reloadEditor: true, triggerRender: true });
  return true;
}

function removeSchoolFromBatch(schoolIdx) {
  if (!Number.isInteger(schoolIdx) || schoolIdx < 0 || schoolIdx >= state.schools.length) {
    return false;
  }
  const row = state.schools[schoolIdx];
  if (!row) return false;

  row._selected = false;
  state.schoolPicker.selectedOrder = state.schoolPicker.selectedOrder.filter(
    (idx) => idx !== schoolIdx
  );

  if (state.preview.schoolIdx === schoolIdx) {
    const remaining = getSelectedSchoolIndices();
    state.preview.schoolIdx = remaining.length > 0 ? remaining[0] : -1;
  }

  syncAfterBatchSelectionChange({ reloadEditor: true, triggerRender: true });
  return true;
}

function addAllSchoolsToBatch() {
  if (state.schools.length === 0) return;

  const existingSet = new Set(
    state.schoolPicker.selectedOrder.filter(
      (idx) => idx >= 0 && idx < state.schools.length && state.schools[idx]?._selected
    )
  );
  const nextOrder = Array.from(existingSet);

  for (let i = 0; i < state.schools.length; i++) {
    if (!state.schools[i]) continue;
    state.schools[i]._selected = true;
    if (!existingSet.has(i)) {
      existingSet.add(i);
      nextOrder.push(i);
    }
  }

  state.schoolPicker.selectedOrder = nextOrder;
  if (
    state.preview.schoolIdx < 0 ||
    state.preview.schoolIdx >= state.schools.length ||
    !state.schools[state.preview.schoolIdx]?._selected
  ) {
    state.preview.schoolIdx = nextOrder.length > 0 ? nextOrder[0] : -1;
  }

  state.schoolPicker.query = "";
  state.schoolPicker.isOpen = false;
  state.schoolPicker.activeIndex = -1;
  const inputEl = document.getElementById("schoolSearchInput");
  if (inputEl) inputEl.value = "";

  syncAfterBatchSelectionChange({ reloadEditor: true, triggerRender: true });
}

function clearSelectedSchoolsBatch() {
  for (const row of state.schools) {
    if (row) row._selected = false;
  }
  state.schoolPicker.selectedOrder = [];
  state.preview.schoolIdx = -1;
  state.schoolPicker.isOpen = false;
  state.schoolPicker.activeIndex = -1;

  syncAfterBatchSelectionChange({ reloadEditor: true, triggerRender: true });
}

function closeSchoolSearchListbox() {
  state.schoolPicker.isOpen = false;
  state.schoolPicker.activeIndex = -1;
  const listboxEl = document.getElementById("schoolSearchListbox");
  const inputEl = document.getElementById("schoolSearchInput");
  if (listboxEl) {
    listboxEl.classList.add("hidden");
    listboxEl.innerHTML = "";
  }
  if (inputEl) {
    inputEl.setAttribute("aria-expanded", "false");
    inputEl.setAttribute("aria-activedescendant", "");
  }
}

function buildSchoolListboxEmptyHtml(query, alreadySelectedCount, totalSchoolsCount) {
  const q = cleanStr(query);
  if (totalSchoolsCount === 0) {
    return `<li class="school-listbox-empty">Upload a KHC tracker spreadsheet (.xlsx) first.</li>`;
  }
  if (!q && alreadySelectedCount === totalSchoolsCount) {
    return `<li class="school-listbox-empty">All ${totalSchoolsCount} schools are already in your batch.</li>`;
  }
  if (q && alreadySelectedCount > 0) {
    return `<li class="school-listbox-empty">All matching schools for &quot;${escapeHtml(q)}&quot; are already in your batch.</li>`;
  }
  return `<li class="school-listbox-empty">No schools matching &quot;${escapeHtml(q)}&quot;.</li>`;
}

function renderSchoolSearchListbox() {
  const listboxEl = document.getElementById("schoolSearchListbox");
  const inputEl = document.getElementById("schoolSearchInput");
  if (!listboxEl || !inputEl) return;

  if (!state.schoolPicker.isOpen || state.schools.length === 0) {
    closeSchoolSearchListbox();
    return;
  }

  const { matches, alreadySelectedCount } = getMatchingSchoolsForQuery(state.schoolPicker.query);
  const visible = matches.slice(0, SCHOOL_PICKER_MAX_SUGGESTIONS);

  listboxEl.classList.remove("hidden");
  inputEl.setAttribute("aria-expanded", "true");

  if (visible.length === 0) {
    state.schoolPicker.activeIndex = -1;
    inputEl.setAttribute("aria-activedescendant", "");
    listboxEl.innerHTML = buildSchoolListboxEmptyHtml(
      state.schoolPicker.query,
      alreadySelectedCount,
      state.schools.length
    );
    return;
  }

  if (state.schoolPicker.activeIndex >= visible.length) {
    state.schoolPicker.activeIndex = visible.length - 1;
  } else if (state.schoolPicker.activeIndex < 0) {
    state.schoolPicker.activeIndex = 0;
  }

  const optionHtml = visible
    .map((item, pos) => {
      const isActive = pos === state.schoolPicker.activeIndex;
      const optId = `school-option-${item.idx}`;
      return `
        <li id="${optId}"
            class="school-listbox-option${isActive ? " is-active" : ""}"
            role="option"
            data-idx="${item.idx}"
            data-pos="${pos}"
            aria-selected="${isActive ? "true" : "false"}">
          <span class="school-listbox-name">${highlightSchoolNameMatch(item.name, state.schoolPicker.query)}</span>
          <span class="school-listbox-add-hint">+ Add</span>
        </li>
      `;
    })
    .join("");

  const overflowCount = matches.length - visible.length;
  const overflowHtml =
    overflowCount > 0
      ? `<li class="school-listbox-meta">Showing first ${visible.length} of ${matches.length} matches — keep typing to narrow results</li>`
      : "";

  listboxEl.innerHTML = optionHtml + overflowHtml;
  const activeItem = visible[state.schoolPicker.activeIndex];
  inputEl.setAttribute("aria-activedescendant", activeItem ? `school-option-${activeItem.idx}` : "");
}

function syncListboxActiveHighlight(pos) {
  state.schoolPicker.activeIndex = pos;
  const listboxEl = document.getElementById("schoolSearchListbox");
  const inputEl = document.getElementById("schoolSearchInput");
  if (!listboxEl || !inputEl) return;

  let activeOptId = "";
  listboxEl.querySelectorAll(".school-listbox-option[data-pos]").forEach((optEl) => {
    const isActive = Number(optEl.getAttribute("data-pos")) === pos;
    optEl.classList.toggle("is-active", isActive);
    optEl.setAttribute("aria-selected", isActive ? "true" : "false");
    if (isActive) {
      activeOptId = optEl.id || "";
    }
  });
  inputEl.setAttribute("aria-activedescendant", activeOptId);
}

function scrollActiveSchoolOptionIntoView() {
  const listboxEl = document.getElementById("schoolSearchListbox");
  if (!listboxEl) return;
  const activeEl = listboxEl.querySelector(".school-listbox-option.is-active");
  if (activeEl && typeof activeEl.scrollIntoView === "function") {
    activeEl.scrollIntoView({ block: "nearest" });
  }
}

function renderSelectedSchoolChips(selectedIndices) {
  const wrapEl = document.getElementById("selectedSchoolsChipsWrap");
  const chipsEl = document.getElementById("selectedSchoolsChips");
  if (!wrapEl || !chipsEl) return;

  if (selectedIndices.length === 0) {
    wrapEl.classList.add("hidden");
    chipsEl.innerHTML = "";
    return;
  }

  wrapEl.classList.remove("hidden");
  chipsEl.innerHTML = selectedIndices
    .map((idx) => {
      const row = state.schools[idx];
      const name = cleanStr(row?.["School Name"]) || `School ${idx + 1}`;
      const modCount = row && row._modifiedCols ? row._modifiedCols.size : 0;
      const isActive = idx === state.preview.schoolIdx;
      const editedTag =
        modCount > 0
          ? `<span class="school-chip-edited" title="${modCount} inline override(s)">${modCount} edited</span>`
          : "";
      return `
        <span class="school-chip${isActive ? " is-active-preview" : ""}" data-idx="${idx}">
          <button type="button" class="school-chip-select" data-idx="${idx}" title="Preview ${escapeHtml(name)} in Live Preview">
            <span class="school-chip-name">${escapeHtml(name)}</span>
            ${editedTag}
          </button>
          <button type="button" class="school-chip-remove" data-idx="${idx}" aria-label="Remove ${escapeHtml(name)} from batch" title="Remove from batch">×</button>
        </span>
      `;
    })
    .join("");
}

function renderSchoolPicker() {
  const totalSchools = state.schools.length;
  const selectedIndices = getSelectedSchoolIndices();
  const selectedCount = selectedIndices.length;

  const countPill = document.getElementById("schoolPickerCountPill");
  const addAllBtn = document.getElementById("addAllSchoolsBtn");
  const clearBtn = document.getElementById("clearSelectedSchoolsBtn");
  const inputEl = document.getElementById("schoolSearchInput");

  if (countPill) {
    countPill.textContent =
      totalSchools > 0
        ? `${selectedCount} of ${totalSchools} selected`
        : "0 selected";
    countPill.classList.toggle("all-ready", selectedCount > 0);
  }

  if (addAllBtn) {
    addAllBtn.textContent = `Add All (${totalSchools})`;
    addAllBtn.disabled = totalSchools === 0 || selectedCount === totalSchools;
  }

  if (clearBtn) {
    clearBtn.disabled = selectedCount === 0;
  }

  if (inputEl) {
    const hasSchools = totalSchools > 0;
    inputEl.disabled = !hasSchools;
    inputEl.placeholder = hasSchools
      ? `Type a school name to add to batch (${totalSchools - selectedCount} available)...`
      : "Upload KHC tracker spreadsheet (.xlsx) above to search schools...";
  }

  renderSelectedSchoolChips(selectedIndices);

  if (state.schoolPicker.isOpen && totalSchools > 0) {
    renderSchoolSearchListbox();
  } else {
    closeSchoolSearchListbox();
  }
}

function wireSchoolPickerEvents() {
  const inputEl = document.getElementById("schoolSearchInput");
  const listboxEl = document.getElementById("schoolSearchListbox");
  const comboboxEl = document.getElementById("schoolCombobox");
  const chipsEl = document.getElementById("selectedSchoolsChips");
  const addAllBtn = document.getElementById("addAllSchoolsBtn");
  const clearBtn = document.getElementById("clearSelectedSchoolsBtn");

  if (inputEl) {
    inputEl.addEventListener("focus", () => {
      if (state.schools.length === 0) return;
      state.schoolPicker.isOpen = true;
      state.schoolPicker.activeIndex = 0;
      renderSchoolSearchListbox();
    });

    inputEl.addEventListener("input", (e) => {
      if (state.schools.length === 0) return;
      state.schoolPicker.query = e.target.value;
      state.schoolPicker.isOpen = true;
      state.schoolPicker.activeIndex = 0;
      renderSchoolSearchListbox();
    });

    inputEl.addEventListener("keydown", (e) => {
      if (state.schools.length === 0) return;
      const { matches } = getMatchingSchoolsForQuery(state.schoolPicker.query);
      const visible = matches.slice(0, SCHOOL_PICKER_MAX_SUGGESTIONS);

      if (e.key === "ArrowDown") {
        e.preventDefault();
        if (!state.schoolPicker.isOpen) {
          state.schoolPicker.isOpen = true;
          state.schoolPicker.activeIndex = 0;
        } else if (visible.length > 0) {
          state.schoolPicker.activeIndex = (state.schoolPicker.activeIndex + 1) % visible.length;
        }
        renderSchoolSearchListbox();
        scrollActiveSchoolOptionIntoView();
      } else if (e.key === "ArrowUp") {
        e.preventDefault();
        if (!state.schoolPicker.isOpen) {
          state.schoolPicker.isOpen = true;
          state.schoolPicker.activeIndex = Math.max(0, visible.length - 1);
        } else if (visible.length > 0) {
          state.schoolPicker.activeIndex =
            (state.schoolPicker.activeIndex - 1 + visible.length) % visible.length;
        }
        renderSchoolSearchListbox();
        scrollActiveSchoolOptionIntoView();
      } else if (e.key === "Enter") {
        if (!state.schoolPicker.isOpen) return;
        const target =
          visible[state.schoolPicker.activeIndex >= 0 ? state.schoolPicker.activeIndex : 0];
        if (target) {
          e.preventDefault();
          addSchoolToBatch(target.idx, { focusPreview: true, clearQuery: true });
          if (typeof inputEl.focus === "function") inputEl.focus();
        }
      } else if (e.key === "Escape") {
        if (state.schoolPicker.isOpen) {
          e.preventDefault();
          closeSchoolSearchListbox();
        } else if (state.schoolPicker.query) {
          e.preventDefault();
          state.schoolPicker.query = "";
          inputEl.value = "";
        }
      }
    });
  }

  if (listboxEl) {
    listboxEl.addEventListener("mousedown", (e) => {
      const optionEl = e.target.closest(".school-listbox-option[data-idx]");
      if (!optionEl) return;
      e.preventDefault();
      const idx = Number(optionEl.getAttribute("data-idx"));
      addSchoolToBatch(idx, { focusPreview: true, clearQuery: true });
      if (inputEl && typeof inputEl.focus === "function") {
        inputEl.focus();
      }
    });

    listboxEl.addEventListener("mousemove", (e) => {
      const optionEl = e.target.closest(".school-listbox-option[data-pos]");
      if (!optionEl) return;
      const pos = Number(optionEl.getAttribute("data-pos"));
      if (!Number.isNaN(pos) && pos !== state.schoolPicker.activeIndex) {
        syncListboxActiveHighlight(pos);
      }
    });
  }

  if (typeof document.addEventListener === "function") {
    document.addEventListener("click", (e) => {
      if (!state.schoolPicker.isOpen) return;
      if (comboboxEl && typeof comboboxEl.contains === "function" && !comboboxEl.contains(e.target)) {
        closeSchoolSearchListbox();
      }
    });
  }

  if (chipsEl) {
    chipsEl.addEventListener("click", (e) => {
      const removeBtn = e.target.closest(".school-chip-remove[data-idx]");
      if (removeBtn) {
        removeSchoolFromBatch(Number(removeBtn.getAttribute("data-idx")));
        return;
      }

      const selectBtn = e.target.closest(".school-chip-select[data-idx]");
      if (selectBtn) {
        const idx = Number(selectBtn.getAttribute("data-idx"));
        if (state.schools[idx] && state.schools[idx]._selected) {
          state.preview.schoolIdx = idx;
          syncLiveStudioControls({ reloadEditor: true, triggerRender: true });
          renderSchoolPicker();
        }
      }
    });
  }

  if (addAllBtn) {
    addAllBtn.addEventListener("click", addAllSchoolsToBatch);
  }
  if (clearBtn) {
    clearBtn.addEventListener("click", clearSelectedSchoolsBatch);
  }
}
