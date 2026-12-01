import {
  DAY_LABELS,
  SESSION_LABELS,
  makeSlotKey,
  resolveSubject,
} from './subjectMapper.js';

/**
 * Maps all classes & slots from the school timetable onto the K12 template structure.
 */
export function buildScheduleMapping({
  k12Template,
  schoolData,
  config,
  manualOverrides = {},
}) {
  const { classCols, slots, dropdowns } = k12Template;
  const schoolClasses = schoolData.classes || {};

  const k12ClassSet = new Set(classCols.map((c) => c.normalizedName));
  const matchedClasses = [];
  const missingInSchool = [];
  const extraInSchool = [];

  for (const col of classCols) {
    if (schoolClasses[col.normalizedName]) {
      matchedClasses.push(col);
    } else {
      missingInSchool.push(col);
    }
  }

  for (const [normKey, sc] of Object.entries(schoolClasses)) {
    if (!k12ClassSet.has(normKey)) {
      extraInSchool.push(sc);
    }
  }

  const cells = {};
  const gridValues = {};
  const warnings = [];
  const skippedBreakdown = {};

  let totalSlotsFilled = 0;
  let totalSkipped = 0;
  let totalTnhn2 = 0;
  let totalTnhnNormal = 0;
  let fallbackCount = 0;
  let unmatchedCount = 0;

  for (const slot of slots) {
    for (const col of classCols) {
      const cellKey = `${slot.slotKey}::${col.normalizedName}`;
      const schoolClass = schoolClasses[col.normalizedName];
      const rawSubject = schoolClass ? (schoolClass.slots[slot.slotKey] || '') : '';
      const allowedOptions = dropdowns[col.normalizedName] || null;

      let resolved = resolveSubject({
        rawSubject,
        day: slot.day,
        session: slot.session,
        period: slot.period,
        allowedOptions,
        ignoredSubjects: config.ignoredSubjects,
        customAliases: config.customAliases,
        fallbackTnhn2: config.fallbackTnhn2,
      });

      const hasOverride = Object.prototype.hasOwnProperty.call(manualOverrides, cellKey);
      if (hasOverride) {
        const overrideVal = manualOverrides[cellKey];
        resolved = {
          ...resolved,
          value: overrideVal,
          status: overrideVal ? 'manual' : 'empty',
          reason: 'Đã chỉnh sửa thủ công trong bản xem trước',
          isTnhn2: overrideVal === 'Hoạt động trải nghiệm, hướng nghiệp 2',
          isSkipped: false,
        };
      }

      cells[cellKey] = {
        ...resolved,
        allowedOptions,
        editedByUser: hasOverride,
      };
      gridValues[cellKey] = resolved.value;

      if (resolved.value) {
        totalSlotsFilled++;
        if (resolved.isTnhn2) totalTnhn2++;
        else if (resolved.value === 'Hoạt động trải nghiệm, hướng nghiệp') totalTnhnNormal++;
      }

      if (resolved.isSkipped) {
        totalSkipped++;
        skippedBreakdown[resolved.rawSubject] = (skippedBreakdown[resolved.rawSubject] || 0) + 1;
      }

      if (resolved.status === 'fallback') {
        fallbackCount++;
        warnings.push({
          cellKey,
          className: col.className,
          normalizedClass: col.normalizedName,
          dayLabel: DAY_LABELS[slot.day] || `Thứ ${slot.day}`,
          sessionLabel: SESSION_LABELS[slot.session] || slot.session,
          period: slot.period,
          rawSubject: resolved.rawSubject,
          value: resolved.value,
          status: resolved.status,
          reason: resolved.reason,
        });
      } else if (resolved.status === 'unmatched') {
        unmatchedCount++;
        warnings.push({
          cellKey,
          className: col.className,
          normalizedClass: col.normalizedName,
          dayLabel: DAY_LABELS[slot.day] || `Thứ ${slot.day}`,
          sessionLabel: SESSION_LABELS[slot.session] || slot.session,
          period: slot.period,
          rawSubject: resolved.rawSubject,
          value: resolved.value,
          status: resolved.status,
          reason: resolved.reason,
        });
      }
    }
  }

  return {
    cells,
    gridValues,
    warnings,
    stats: {
      totalK12Classes: classCols.length,
      totalSchoolClasses: Object.keys(schoolClasses).length,
      matchedClassesCount: matchedClasses.length,
      missingInSchool,
      extraInSchool,
      totalSlotsFilled,
      totalSkipped,
      skippedBreakdown,
      totalTnhn2,
      totalTnhnNormal,
      fallbackCount,
      unmatchedCount,
    },
  };
}
