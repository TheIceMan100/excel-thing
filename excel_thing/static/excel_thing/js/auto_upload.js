document.querySelectorAll("[data-display-filename]").forEach((input) => {
  input.addEventListener("change", () => {
    const label = document.getElementById(input.dataset.displayFilename);
    if (label) {
      label.textContent = input.files[0]?.name ?? label.dataset.defaultText;
    }
  });
});

document.querySelectorAll("[data-submit-on-change]").forEach((input) => {
  input.addEventListener("change", () => {
    if (input.files.length > 0) {
      input.form.requestSubmit();
    }
  });
});

const demandDataElement = document.getElementById("demand-data");
if (demandDataElement) {
  const records = JSON.parse(demandDataElement.textContent);
  const materialSearch = document.getElementById("materialSearch");
  const sortSelect = document.getElementById("sortSelect");
  const recordTypeFilter = document.getElementById("recordTypeFilter");
  const workCenterFilter = document.getElementById("workCenterFilter");
  const workCenterOptions = document.getElementById("workCenterOptions");
  const startDate = document.getElementById("startDate");
  const endDate = document.getElementById("endDate");
  const dateError = document.getElementById("dateError");
  const viewToggle = document.getElementById("viewToggle");
  const tableWrap = document.getElementById("tableWrap");
  const calendarWrap = document.getElementById("calendarWrap");
  const emptyState = document.getElementById("emptyState");
  const inventoryResults = document.querySelector(".inventory-results");
  const resultsBody = document.getElementById("resultsBody");
  const resultsCount = document.getElementById("resultsCount");
  const statusText = document.getElementById("statusText");
  const viewButtons = [...document.querySelectorAll("#viewToggle .view-btn")];
  const calendarLookupInput = document.getElementById("calendarLookupInput");
  const calendarLookupDate = document.getElementById("calendarLookupDate");
  const calendarLookupButton = document.getElementById("calendarLookupButton");
  const calendarLookupBody = document.getElementById("calendarLookupBody");
  const calendarLookupResults = document.getElementById("calendarLookupResults");
  const calendarLookupError = document.getElementById("calendarLookupError");
  const calendarLookupSummary = document.getElementById("calendarLookupSummary");
  const dateValues = records.map((record) => record.calendar_day).sort();

  const asNumber = (value) => Number(value) || 0;
  const formatQuantity = (value) =>
    value.toLocaleString(undefined, {
      maximumFractionDigits: 3,
    });
  const wipText = (record) =>
    Array.isArray(record.wip) && record.wip.length ? record.wip.join(", ") : "No WIP found";
  const appendRow = (body, values) => {
    const row = document.createElement("tr");
    values.forEach((value) => {
      const cell = document.createElement("td");
      cell.textContent = value == null ? "" : String(value);
      if (cell.textContent === "No WIP found") {
        cell.classList.add("no-wip");
      }
      row.appendChild(cell);
    });
    body.appendChild(row);
  };
  const clearResults = () => {
    resultsBody.replaceChildren();
  };

  if (records.length) {
    const minDate = dateValues[0];
    const maxDate = dateValues[dateValues.length - 1];
    startDate.min = minDate;
    startDate.max = maxDate;
    startDate.value = minDate;
    endDate.min = minDate;
    endDate.max = maxDate;
    endDate.value = maxDate;

    [materialSearch, sortSelect, recordTypeFilter, workCenterFilter, startDate, endDate]
      .forEach((control) => {
        control.disabled = false;
      });

    [...new Set(records.map((record) => record.record_type))]
      .sort((left, right) => left.localeCompare(right))
      .forEach((recordType) => {
        const option = document.createElement("option");
        option.value = recordType;
        option.textContent = recordType;
        recordTypeFilter.appendChild(option);
      });

    [...new Set(records.map((record) => record.work_center || "Unknown"))]
      .sort((left, right) => left.localeCompare(right))
      .forEach((workCenter) => {
        const option = document.createElement("option");
        option.value = workCenter;
        workCenterOptions.appendChild(option);
      });
  } else {
    viewToggle.hidden = true;
  }

  if (emptyState) {
    emptyState.hidden = records.length > 0 || Boolean(inventoryResults && !inventoryResults.hidden);
  }
  if (records.length) {
    viewToggle.hidden = false;
    tableWrap.hidden = false;
    if (statusText) {
      statusText.textContent = `${records.length} demand records loaded`;
    }
  }

  const getRange = () => {
    const from = startDate.value;
    const to = endDate.value;
    const valid = Boolean(from && to && from <= to);
    dateError.hidden = valid;
    dateError.textContent = valid
      ? ""
      : "Enter a valid date range with the start date on or before the end date.";
    return valid ? { from, to } : null;
  };

  const matchesTextFilters = (record) => {
    const materialQuery = materialSearch.value.trim().toLocaleLowerCase();
    const workCenterQuery = workCenterFilter.value.trim().toLocaleLowerCase();
    const material = record.material.toLocaleLowerCase();
    const workCenter = (record.work_center || "Unknown").toLocaleLowerCase();
    return (
      (!materialQuery || material.includes(materialQuery)) &&
      (!workCenterQuery || workCenter.includes(workCenterQuery))
    );
  };

  const getFilteredRecords = (range, includeRecordType = true) => {
    const selectedType = recordTypeFilter.value;
    return records.filter((record) => {
      const inRange =
        record.calendar_day >= range.from && record.calendar_day <= range.to;
      const typeMatches =
        !includeRecordType ||
        selectedType === "all" ||
        record.record_type === selectedType;
      return inRange && typeMatches && matchesTextFilters(record);
    });
  };

  const renderTable = (range) => {
    const filteredRecords = getFilteredRecords(range);
    const sortMode = sortSelect.value;
    filteredRecords.sort((left, right) => {
      if (sortMode === "quantity-desc") {
        return asNumber(right.quantity) - asNumber(left.quantity) ||
          left.material.localeCompare(right.material);
      }
      if (sortMode === "quantity-asc") {
        return asNumber(left.quantity) - asNumber(right.quantity) ||
          left.material.localeCompare(right.material);
      }
      return (
        left.material.localeCompare(right.material) ||
        left.calendar_day.localeCompare(right.calendar_day)
      );
    });
    filteredRecords.forEach((record) => {
      appendRow(resultsBody, [
        record.material,
        wipText(record),
        record.description,
        record.unit,
        record.record_type,
        record.work_center,
        record.calendar_day,
        formatQuantity(asNumber(record.quantity)),
      ]);
    });
    resultsCount.textContent = `${filteredRecords.length} records`;
  };

  const formatCalendarNumber = (value) => {
    if (value === null || value === undefined || value === "") {
      return "—";
    }
    const number = Number(value);
    return Number.isFinite(number)
      ? number.toLocaleString(undefined, { maximumFractionDigits: 3 })
      : String(value);
  };

  const formatCost = (value) => {
    if (value === null || value === undefined || value === "") {
      return "—";
    }
    const number = Number(value);
    return Number.isFinite(number) ? number.toFixed(2) : String(value);
  };

  const formatList = (values) =>
    Array.isArray(values) && values.length ? values.join(", ") : "—";

  const statusClass = (status) => {
    if (status === "Good to go") {
      return "status-good";
    }
    if (status === "Make more") {
      return "status-make-more";
    }
    return "status-unknown";
  };

  const runCalendarLookup = async () => {
    if (
      !calendarLookupInput ||
      !calendarLookupDate ||
      !calendarLookupButton ||
      !calendarLookupBody ||
      !calendarLookupResults
    ) {
      return;
    }
    const raw = calendarLookupInput.value.trim();
    const asOf = calendarLookupDate.value;
    calendarLookupBody.replaceChildren();
    calendarLookupError.hidden = true;
    calendarLookupError.textContent = "";
    if (calendarLookupSummary) {
      calendarLookupSummary.textContent = "";
    }
    if (!raw) {
      calendarLookupResults.hidden = true;
      resultsCount.textContent = "Enter materials to look up";
      return;
    }
    if (!asOf) {
      calendarLookupResults.hidden = true;
      calendarLookupError.hidden = false;
      calendarLookupError.textContent = "Enter a valid as-of date.";
      return;
    }
    if (!window.calendarLookupUrl) {
      calendarLookupResults.hidden = true;
      return;
    }
    calendarLookupButton.disabled = true;
    try {
      const response = await fetch(
        `${window.calendarLookupUrl}?materials=${encodeURIComponent(raw)}` +
          `&date=${encodeURIComponent(asOf)}`,
        { headers: { Accept: "application/json" } }
      );
      const data = await response.json().catch(() => ({}));
      if (!response.ok) {
        throw new Error(data.error || "lookup failed");
      }
      const results = Array.isArray(data.results) ? data.results : [];
      const unmatched = Array.isArray(data.unmatched) ? data.unmatched : [];
      const unmatchedText = unmatched.length
        ? `No WIP mapping found for: ${unmatched.join(", ")}.`
        : "";
      if (!results.length) {
        calendarLookupResults.hidden = true;
        if (unmatchedText && calendarLookupSummary) {
          calendarLookupSummary.textContent = unmatchedText;
          resultsCount.textContent = "No WIP mapping found";
        } else {
          resultsCount.textContent = "No materials found";
        }
        return;
      }

      results.forEach((result) => {
        const row = document.createElement("tr");

        const itemCell = document.createElement("td");
        itemCell.textContent = result.item_number || "";
        row.appendChild(itemCell);

        const fgCell = document.createElement("td");
        fgCell.textContent = formatList(result.associated_fgs);
        row.appendChild(fgCell);

        const descriptionCell = document.createElement("td");
        descriptionCell.textContent = result.description || "";
        row.appendChild(descriptionCell);

        const costCell = document.createElement("td");
        costCell.textContent = formatCost(result.standard_cost);
        row.appendChild(costCell);

        [result.on_hand, result.needs_to_ship].forEach((value) => {
          const cell = document.createElement("td");
          cell.textContent = formatCalendarNumber(value);
          row.appendChild(cell);
        });

        const statusCell = document.createElement("td");
        let statusText = result.status || "—";
        if (result.status === "Make more" && result.shortfall) {
          statusText += ` (${formatCalendarNumber(result.shortfall)} short)`;
        }
        statusCell.textContent = statusText;
        statusCell.classList.add(statusClass(result.status));
        row.appendChild(statusCell);

        const workCenterCell = document.createElement("td");
        workCenterCell.textContent = formatList(result.work_centers);
        row.appendChild(workCenterCell);

        calendarLookupBody.appendChild(row);
      });

      if (calendarLookupSummary) {
        const asOfLabel = data.as_of || asOf;
        calendarLookupSummary.textContent =
          `${results.length} WIP item${results.length === 1 ? "" : "s"} as of ` +
          `${asOfLabel}; Needs to Ship is cumulative WIP demand through that ` +
          "date. OnHand and Standard Cost come from the Inventory Level " +
          `workbook.${unmatchedText ? ` ${unmatchedText}` : ""}`;
      }
      resultsCount.textContent = `${results.length} WIP items`;
      calendarLookupResults.hidden = false;
    } catch (error) {
      calendarLookupResults.hidden = true;
      calendarLookupError.hidden = false;
      calendarLookupError.textContent =
        error.message && error.message !== "lookup failed"
          ? error.message
          : "Unable to look up calendar availability right now.";
    } finally {
      calendarLookupButton.disabled = false;
    }
  };

  const render = () => {
    const activeButton = viewButtons.find((button) =>
      button.classList.contains("is-active")
    );
    const view = activeButton?.dataset.view || "table";

    if (view === "calendar") {
      tableWrap.hidden = true;
      calendarWrap.hidden = false;
      if (!calendarLookupResults || calendarLookupResults.hidden) {
        resultsCount.textContent = "Enter materials to look up";
      }
      return;
    }

    calendarWrap.hidden = true;
    const range = getRange();
    tableWrap.hidden = !range;
    clearResults();
    if (!range) {
      resultsCount.textContent = "Invalid date range";
      return;
    }
    renderTable(range);
  };

  viewButtons.forEach((button) => {
    button.addEventListener("click", () => {
      viewButtons.forEach((item) => item.classList.remove("is-active"));
      button.classList.add("is-active");
      render();
    });
  });
  [materialSearch, sortSelect, recordTypeFilter, workCenterFilter, startDate, endDate]
    .forEach((control) => {
      control.addEventListener("input", render);
      control.addEventListener("change", render);
    });

  if (calendarLookupButton && calendarLookupInput) {
    calendarLookupButton.addEventListener("click", runCalendarLookup);
    calendarLookupInput.addEventListener("keydown", (event) => {
      if (event.key === "Enter" && !event.shiftKey) {
        event.preventDefault();
        runCalendarLookup();
      }
    });
  }

  if (records.length) {
    render();
  }
}
