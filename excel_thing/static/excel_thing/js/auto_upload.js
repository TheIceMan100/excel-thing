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
  const groupedWrap = document.getElementById("groupedWrap");
  const emptyState = document.getElementById("emptyState");
  const inventoryResults = document.querySelector(".inventory-results");
  const resultsBody = document.getElementById("resultsBody");
  const groupedBody = document.getElementById("groupedBody");
  const groupedSummary = document.getElementById("groupedSummary");
  const resultsCount = document.getElementById("resultsCount");
  const statusText = document.getElementById("statusText");
  const viewButtons = [...document.querySelectorAll("#viewToggle .view-btn")];
  const calendarLookupInput = document.getElementById("calendarLookupInput");
  const calendarLookupFrom = document.getElementById("calendarLookupFrom");
  const calendarLookupTo = document.getElementById("calendarLookupTo");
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
    groupedBody.replaceChildren();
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
      if (sortMode === "grouped") {
        return (
          left.work_center.localeCompare(right.work_center) ||
          left.material.localeCompare(right.material) ||
          left.calendar_day.localeCompare(right.calendar_day)
        );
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

  const formatWipDetails = (result) => {
    const wips = Array.isArray(result.wips) ? result.wips : [];
    if (!wips.length) {
      return "No WIP found";
    }
    return wips
      .map((detail) => {
        const parts = [];
        if (
          detail.requirement !== null &&
          detail.requirement !== undefined &&
          detail.requirement !== ""
        ) {
          parts.push(`Req ${formatCalendarNumber(detail.requirement)}`);
        }
        if (
          detail.on_hand !== null &&
          detail.on_hand !== undefined &&
          detail.on_hand !== ""
        ) {
          parts.push(`On hand ${formatCalendarNumber(detail.on_hand)}`);
        }
        let status = detail.status || "";
        if (status === "Make more" && detail.shortfall) {
          status += ` (${formatCalendarNumber(detail.shortfall)} short)`;
        }
        if (status) {
          parts.push(status);
        }
        return `${detail.wip || ""}${parts.length ? ` — ${parts.join("; ")}` : ""}`;
      })
      .join("\n");
  };

  const runCalendarLookup = async () => {
    if (
      !calendarLookupInput ||
      !calendarLookupFrom ||
      !calendarLookupTo ||
      !calendarLookupButton ||
      !calendarLookupBody ||
      !calendarLookupResults
    ) {
      return;
    }
    const raw = calendarLookupInput.value.trim();
    const from = calendarLookupFrom.value;
    const to = calendarLookupTo.value;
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
    if (!from || !to || from > to) {
      calendarLookupResults.hidden = true;
      calendarLookupError.hidden = false;
      calendarLookupError.textContent =
        "Enter a valid date range with the start date on or before the end date.";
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
          `&from=${encodeURIComponent(from)}&to=${encodeURIComponent(to)}`,
        { headers: { Accept: "application/json" } }
      );
      const data = await response.json().catch(() => ({}));
      if (!response.ok) {
        throw new Error(data.error || "lookup failed");
      }
      const results = Array.isArray(data.results) ? data.results : [];
      if (!results.length) {
        calendarLookupResults.hidden = true;
        resultsCount.textContent = "No materials found";
        return;
      }

      results.forEach((result) => {
        const row = document.createElement("tr");
        const wipCell = document.createElement("td");
        wipCell.textContent = formatWipDetails(result);
        wipCell.classList.add("lookup-wip-details");
        if (wipCell.textContent === "No WIP found") {
          wipCell.classList.add("no-wip");
        }

        const materialCell = document.createElement("td");
        materialCell.textContent = result.material || "";
        row.appendChild(materialCell);
        row.appendChild(wipCell);
        [result.description, result.unit].forEach((value) => {
          const cell = document.createElement("td");
          cell.textContent = value || "";
          row.appendChild(cell);
        });

        [result.net_demand, result.on_hand].forEach((value) => {
          const cell = document.createElement("td");
          cell.textContent = formatCalendarNumber(value);
          row.appendChild(cell);
        });

        const differenceCell = document.createElement("td");
        if (result.difference === null || result.difference === undefined) {
          differenceCell.textContent = result.status || "—";
          differenceCell.classList.add("status-unknown");
        } else {
          differenceCell.textContent = formatCalendarNumber(result.difference);
          differenceCell.classList.add(
            Number(result.difference) < 0 ? "status-make-more" : "status-good"
          );
        }
        row.appendChild(differenceCell);

        const rangeCell = document.createElement("td");
        rangeCell.textContent = result.date_range
          ? `${result.date_range.from} to ${result.date_range.to}`
          : "";
        row.appendChild(rangeCell);
        calendarLookupBody.appendChild(row);
      });

      if (calendarLookupSummary) {
        calendarLookupSummary.textContent =
          `${results.length} materials; Net Demand is Actual Requirements and ` +
          "Open Orders in the selected range. OnHand is current inventory from " +
          "the Inventory Level workbook, and WIP details show requirement, " +
          "inventory, and make/good status.";
      }
      resultsCount.textContent = `${results.length} materials`;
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

  const renderGrouped = (range) => {
    const filteredRecords = getFilteredRecords(range);
    const groups = new Map();
    filteredRecords.forEach((record) => {
      const workCenter = record.work_center || "Unknown";
      const group = groups.get(workCenter) || [];
      group.push(record);
      groups.set(workCenter, group);
    });

    const groupedRows = [...groups.entries()].map(([workCenter, groupRecords]) => {
      const materials = new Map();
      groupRecords.forEach((record) => {
        materials.set(
          record.material,
          (materials.get(record.material) || 0) + asNumber(record.quantity)
        );
      });
      const topMaterials = [...materials.entries()]
        .sort(
          (left, right) =>
            Math.abs(right[1]) - Math.abs(left[1]) ||
            left[0].localeCompare(right[0])
        )
        .slice(0, 5)
        .map(([material, quantity]) => `${material} (${formatQuantity(quantity)})`)
        .join(", ");
      const days = [...new Set(groupRecords.map((record) => record.calendar_day))].sort();
      return {
        workCenter,
        groupRecords,
        materialCount: materials.size,
        totalQuantity: groupRecords.reduce(
          (total, record) => total + asNumber(record.quantity),
          0
        ),
        activeDays: days.length,
        dateRange: days.length ? `${days[0]} to ${days[days.length - 1]}` : "",
        topMaterials,
      };
    });

    groupedRows.sort((left, right) => {
      if (sortSelect.value === "quantity-desc") {
        return right.totalQuantity - left.totalQuantity ||
          left.workCenter.localeCompare(right.workCenter);
      }
      if (sortSelect.value === "quantity-asc") {
        return left.totalQuantity - right.totalQuantity ||
          left.workCenter.localeCompare(right.workCenter);
      }
      return left.workCenter.localeCompare(right.workCenter);
    });

    groupedRows.forEach((group) => {
      appendRow(groupedBody, [
        group.workCenter,
        String(group.materialCount),
        formatQuantity(group.totalQuantity),
        String(group.groupRecords.length),
        String(group.activeDays),
        group.dateRange,
        group.topMaterials,
      ]);
    });
    const materialCount = groupedRows.reduce(
      (total, group) => total + group.materialCount,
      0
    );
    groupedSummary.textContent =
      `${groupedRows.length} work centers, ${materialCount} materials, ` +
      `${filteredRecords.length} records; Quantity Sum includes all selected record types, including On-Hand Stock.`;
    resultsCount.textContent = `${groupedRows.length} work centers`;
  };

  const render = () => {
    const activeButton = viewButtons.find((button) =>
      button.classList.contains("is-active")
    );
    const view = activeButton?.dataset.view || "table";

    if (view === "calendar") {
      tableWrap.hidden = true;
      groupedWrap.hidden = true;
      calendarWrap.hidden = false;
      if (!calendarLookupResults || calendarLookupResults.hidden) {
        resultsCount.textContent = "Enter materials to look up";
      }
      return;
    }

    calendarWrap.hidden = true;
    const range = getRange();
    tableWrap.hidden = view !== "table" || !range;
    groupedWrap.hidden = view !== "grouped" || !range;
    clearResults();
    if (!range) {
      groupedSummary.textContent = "";
      resultsCount.textContent = "Invalid date range";
      return;
    }
    if (view === "grouped") {
      renderGrouped(range);
    } else {
      renderTable(range);
    }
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
