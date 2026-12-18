/* KHC Communication Merge Studio — Autocomplete School Picker & Batch Selection */

const SCHOOL_PICKER_MAX_SUGGESTIONS = 50;

function highlightSchoolNameMatch(schoolName, query) {
  const name = String(schoolName || "");
  const trimmedQuery = cleanStr(query);
  if (!trimmedQuery) return escapeHtml(name);

  const matchStart = name.toLowerCase().indexOf(trimmedQuery.toLowerCase());
  if (matchStart === -1) return escapeHtml(name);

  const matchEnd = matchStart + trimmedQuery.length;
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
  const normalizedQuery = cleanStr(query).toLowerCase();
  const matches = [];
  let alreadySelectedCount = 0;
  let totalAvailableCount = 0;

  for (let schoolIndex = 0; schoolIndex < state.schools.length; schoolIndex++) {
    const row = state.schools[schoolIndex];
    if (!row) continue;
    const name = cleanStr(row["School Name"]);
    const nameLower = name.toLowerCase();

    if (!row._selected) {
      totalAvailableCount++;
    }

    if (normalizedQuery && !nameLower.includes(normalizedQuery)) {
      continue;
    }

    if (row._selected) {
      alreadySelectedCount++;
      continue;
    }

    matches.push({
      idx: schoolIndex,
      name: name || `School ${schoolIndex + 1}`,
      rank: normalizedQuery ? getSchoolSearchRank(nameLower, normalizedQuery) : 0,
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

function addSchoolToBatch(schoolIndex, { focusPreview = true, clearQuery = true } = {}) {
  if (!Number.isInteger(schoolIndex) || schoolIndex < 0 || schoolIndex >= state.schools.length) {
    return false;
  }
  const row = state.schools[schoolIndex];
  if (!row) return false;

  row._selected = true;
  if (!state.schoolPicker.selectedOrder.includes(schoolIndex)) {
    state.schoolPicker.selectedOrder.push(schoolIndex);
  }
  if (focusPreview || state.preview.schoolIdx < 0) {
    state.preview.schoolIdx = schoolIndex;
  }

  if (clearQuery) {
    state.schoolPicker.query = "";
    const searchInputElement = document.getElementById("schoolSearchInput");
    if (searchInputElement) searchInputElement.value = "";
    state.schoolPicker.isOpen = false;
    state.schoolPicker.activeIndex = -1;
  }

  syncAfterBatchSelectionChange({ reloadEditor: true, triggerRender: true });
  return true;
}

function removeSchoolFromBatch(schoolIndex) {
  if (!Number.isInteger(schoolIndex) || schoolIndex < 0 || schoolIndex >= state.schools.length) {
    return false;
  }
  const row = state.schools[schoolIndex];
  if (!row) return false;

  row._selected = false;
  state.schoolPicker.selectedOrder = state.schoolPicker.selectedOrder.filter(
    (selectedIndex) => selectedIndex !== schoolIndex
  );

  if (state.preview.schoolIdx === schoolIndex) {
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
      (existingIndex) =>
        existingIndex >= 0 &&
        existingIndex < state.schools.length &&
        state.schools[existingIndex]?._selected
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
  const searchInputElement = document.getElementById("schoolSearchInput");
  if (searchInputElement) searchInputElement.value = "";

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
  const listboxElement = document.getElementById("schoolSearchListbox");
  const searchInputElement = document.getElementById("schoolSearchInput");
  if (listboxElement) {
    listboxElement.classList.add("hidden");
    listboxElement.innerHTML = "";
  }
  if (searchInputElement) {
    searchInputElement.setAttribute("aria-expanded", "false");
    searchInputElement.setAttribute("aria-activedescendant", "");
  }
}

function buildSchoolListboxEmptyHtml(query, alreadySelectedCount, totalSchoolsCount) {
  const trimmedQuery = cleanStr(query);
  if (totalSchoolsCount === 0) {
    return `<li class="school-listbox-empty">Upload a KHC tracker spreadsheet (.xlsx) first.</li>`;
  }
  if (!trimmedQuery && alreadySelectedCount === totalSchoolsCount) {
    return `<li class="school-listbox-empty">All ${totalSchoolsCount} schools are already in your batch.</li>`;
  }
  if (trimmedQuery && alreadySelectedCount > 0) {
    return `<li class="school-listbox-empty">All matching schools for &quot;${escapeHtml(trimmedQuery)}&quot; are already in your batch.</li>`;
  }
  return `<li class="school-listbox-empty">No schools matching &quot;${escapeHtml(trimmedQuery)}&quot;.</li>`;
}

function renderSchoolSearchListbox() {
  const listboxElement = document.getElementById("schoolSearchListbox");
  const searchInputElement = document.getElementById("schoolSearchInput");
  if (!listboxElement || !searchInputElement) return;

  if (!state.schoolPicker.isOpen || state.schools.length === 0) {
    closeSchoolSearchListbox();
    return;
  }

  const { matches, alreadySelectedCount } = getMatchingSchoolsForQuery(state.schoolPicker.query);
  const visible = matches.slice(0, SCHOOL_PICKER_MAX_SUGGESTIONS);

  listboxElement.classList.remove("hidden");
  searchInputElement.setAttribute("aria-expanded", "true");

  if (visible.length === 0) {
    state.schoolPicker.activeIndex = -1;
    searchInputElement.setAttribute("aria-activedescendant", "");
    listboxElement.innerHTML = buildSchoolListboxEmptyHtml(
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
    .map((item, optionPosition) => {
      const isActive = optionPosition === state.schoolPicker.activeIndex;
      const optionId = `school-option-${item.idx}`;
      return `
        <li id="${optionId}"
            class="school-listbox-option${isActive ? " is-active" : ""}"
            role="option"
            data-idx="${item.idx}"
            data-pos="${optionPosition}"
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

  listboxElement.innerHTML = optionHtml + overflowHtml;
  const activeItem = visible[state.schoolPicker.activeIndex];
  searchInputElement.setAttribute(
    "aria-activedescendant",
    activeItem ? `school-option-${activeItem.idx}` : ""
  );
}

function syncListboxActiveHighlight(optionPosition) {
  state.schoolPicker.activeIndex = optionPosition;
  const listboxElement = document.getElementById("schoolSearchListbox");
  const searchInputElement = document.getElementById("schoolSearchInput");
  if (!listboxElement || !searchInputElement) return;

  let activeOptionId = "";
  listboxElement.querySelectorAll(".school-listbox-option[data-pos]").forEach((optionElement) => {
    const isActive = Number(optionElement.getAttribute("data-pos")) === optionPosition;
    optionElement.classList.toggle("is-active", isActive);
    optionElement.setAttribute("aria-selected", isActive ? "true" : "false");
    if (isActive) {
      activeOptionId = optionElement.id || "";
    }
  });
  searchInputElement.setAttribute("aria-activedescendant", activeOptionId);
}

function scrollActiveSchoolOptionIntoView() {
  const listboxElement = document.getElementById("schoolSearchListbox");
  if (!listboxElement) return;
  const activeOptionElement = listboxElement.querySelector(".school-listbox-option.is-active");
  if (activeOptionElement && typeof activeOptionElement.scrollIntoView === "function") {
    activeOptionElement.scrollIntoView({ block: "nearest" });
  }
}

function renderSelectedSchoolChips(selectedIndices) {
  const chipsWrapper = document.getElementById("selectedSchoolsChipsWrap");
  const chipsContainer = document.getElementById("selectedSchoolsChips");
  if (!chipsWrapper || !chipsContainer) return;

  if (selectedIndices.length === 0) {
    chipsWrapper.classList.add("hidden");
    chipsContainer.innerHTML = "";
    return;
  }

  chipsWrapper.classList.remove("hidden");
  chipsContainer.innerHTML = selectedIndices
    .map((schoolIndex) => {
      const row = state.schools[schoolIndex];
      const name = cleanStr(row?.["School Name"]) || `School ${schoolIndex + 1}`;
      const modifiedColumnCount = row && row._modifiedCols ? row._modifiedCols.size : 0;
      const isActive = schoolIndex === state.preview.schoolIdx;
      const editedTag =
        modifiedColumnCount > 0
          ? `<span class="school-chip-edited" title="${modifiedColumnCount} inline override(s)">${modifiedColumnCount} edited</span>`
          : "";
      return `
        <span class="school-chip${isActive ? " is-active-preview" : ""}" data-idx="${schoolIndex}">
          <button type="button" class="school-chip-select" data-idx="${schoolIndex}" title="Preview ${escapeHtml(name)} in Live Preview">
            <span class="school-chip-name">${escapeHtml(name)}</span>
            ${editedTag}
          </button>
          <button type="button" class="school-chip-remove" data-idx="${schoolIndex}" aria-label="Remove ${escapeHtml(name)} from batch" title="Remove from batch">×</button>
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
  const addAllButton = document.getElementById("addAllSchoolsBtn");
  const clearSelectionButton = document.getElementById("clearSelectedSchoolsBtn");
  const searchInputElement = document.getElementById("schoolSearchInput");

  if (countPill) {
    countPill.textContent =
      totalSchools > 0
        ? `${selectedCount} of ${totalSchools} selected`
        : "0 selected";
    countPill.classList.toggle("all-ready", selectedCount > 0);
  }

  if (addAllButton) {
    addAllButton.textContent = `Add All (${totalSchools})`;
    addAllButton.disabled = totalSchools === 0 || selectedCount === totalSchools;
  }

  if (clearSelectionButton) {
    clearSelectionButton.disabled = selectedCount === 0;
  }

  if (searchInputElement) {
    const hasSchools = totalSchools > 0;
    searchInputElement.disabled = !hasSchools;
    searchInputElement.placeholder = hasSchools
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
  const searchInputElement = document.getElementById("schoolSearchInput");
  const listboxElement = document.getElementById("schoolSearchListbox");
  const comboboxElement = document.getElementById("schoolCombobox");
  const chipsContainer = document.getElementById("selectedSchoolsChips");
  const addAllButton = document.getElementById("addAllSchoolsBtn");
  const clearSelectionButton = document.getElementById("clearSelectedSchoolsBtn");

  if (searchInputElement) {
    searchInputElement.addEventListener("focus", () => {
      if (state.schools.length === 0) return;
      state.schoolPicker.isOpen = true;
      state.schoolPicker.activeIndex = 0;
      renderSchoolSearchListbox();
    });

    searchInputElement.addEventListener("input", (e) => {
      if (state.schools.length === 0) return;
      state.schoolPicker.query = e.target.value;
      state.schoolPicker.isOpen = true;
      state.schoolPicker.activeIndex = 0;
      renderSchoolSearchListbox();
    });

    searchInputElement.addEventListener("keydown", (e) => {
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
          if (typeof searchInputElement.focus === "function") searchInputElement.focus();
        }
      } else if (e.key === "Escape") {
        if (state.schoolPicker.isOpen) {
          e.preventDefault();
          closeSchoolSearchListbox();
        } else if (state.schoolPicker.query) {
          e.preventDefault();
          state.schoolPicker.query = "";
          searchInputElement.value = "";
        }
      }
    });
  }

  if (listboxElement) {
    listboxElement.addEventListener("mousedown", (e) => {
      const optionElement = e.target.closest(".school-listbox-option[data-idx]");
      if (!optionElement) return;
      e.preventDefault();
      const schoolIndex = Number(optionElement.getAttribute("data-idx"));
      addSchoolToBatch(schoolIndex, { focusPreview: true, clearQuery: true });
      if (searchInputElement && typeof searchInputElement.focus === "function") {
        searchInputElement.focus();
      }
    });

    listboxElement.addEventListener("mousemove", (e) => {
      const optionElement = e.target.closest(".school-listbox-option[data-pos]");
      if (!optionElement) return;
      const optionPosition = Number(optionElement.getAttribute("data-pos"));
      if (!Number.isNaN(optionPosition) && optionPosition !== state.schoolPicker.activeIndex) {
        syncListboxActiveHighlight(optionPosition);
      }
    });
  }

  if (typeof document.addEventListener === "function") {
    document.addEventListener("click", (e) => {
      if (!state.schoolPicker.isOpen) return;
      if (
        comboboxElement &&
        typeof comboboxElement.contains === "function" &&
        !comboboxElement.contains(e.target)
      ) {
        closeSchoolSearchListbox();
      }
    });
  }

  if (chipsContainer) {
    chipsContainer.addEventListener("click", (e) => {
      const removeButton = e.target.closest(".school-chip-remove[data-idx]");
      if (removeButton) {
        removeSchoolFromBatch(Number(removeButton.getAttribute("data-idx")));
        return;
      }

      const selectButton = e.target.closest(".school-chip-select[data-idx]");
      if (selectButton) {
        const schoolIndex = Number(selectButton.getAttribute("data-idx"));
        if (state.schools[schoolIndex] && state.schools[schoolIndex]._selected) {
          state.preview.schoolIdx = schoolIndex;
          syncLiveStudioControls({ reloadEditor: true, triggerRender: true });
          renderSchoolPicker();
        }
      }
    });
  }

  if (addAllButton) {
    addAllButton.addEventListener("click", addAllSchoolsToBatch);
  }
  if (clearSelectionButton) {
    clearSelectionButton.addEventListener("click", clearSelectedSchoolsBatch);
  }
}
