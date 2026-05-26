import ExcelJS from 'exceljs';
import { Teacher, Section, ConstraintType, Proposal } from '../types';

/**
 * Normalizes Arabic/English strings to make lookup robust against typos, spaces, diacritics, and shapes.
 * Specifically converts Eastern Arabic numerals (١، ٢، ٣...) into standard ASCII digits to prevent parsing failures.
 */
export function normalizeStr(str: string): string {
  if (!str) return '';
  return str
    .toString()
    .trim()
    .toLowerCase()
    .replace(/[أإآا]/g, 'ا')
    .replace(/ة/g, 'ه')
    .replace(/ى/g, 'ي')
    .replace(/ئ/g, 'ي')
    .replace(/ؤ/g, 'ؤ')
    .replace(/[١🇮🇶]/g, '1') // eastern arabic digits
    .replace(/[٢]/g, '2')
    .replace(/[٣]/g, '3')
    .replace(/[٤]/g, '4')
    .replace(/[٥]/g, '5')
    .replace(/[٦]/g, '6')
    .replace(/[٧]/g, '7')
    .replace(/[٨]/g, '8')
    .replace(/[٩]/g, '9')
    .replace(/[٠]/g, '0')
    .replace(/ّ/g, '') // remove Shadda
    .replace(/َ/g, '') // remove Fatha
    .replace(/ُ/g, '') // remove Damma
    .replace(/ِ/g, '') // remove Kasra
    .replace(/ْ/g, '') // remove Sukun
    .replace(/ً/g, '') // remove Fathatayn
    .replace(/ٌ/g, '') // remove Dammatayn
    .replace(/ٍ/g, '') // remove Kasratayn
    .replace(/\s+/g, ''); // remove all whitespaces for maximum match stability
}

export function colIdxToLetter(colIdx: number): string {
  let temp = colIdx;
  let letter = '';
  while (temp > 0) {
    const tempMod = (temp - 1) % 26;
    letter = String.fromCharCode(65 + tempMod) + letter;
    temp = Math.floor((temp - tempMod - 1) / 26);
  }
  return letter || 'A';
}

export interface ParserOverrides {
  teachersRowIdx?: number;
  classesColIdx?: number;
  hoursColIdx?: number;
  sheetName?: string;
}

export interface IntelligentParsedModel {
  subjects: string[];
  teachers: Teacher[];
  classes: Section[];
  assignments: { teacherName: string; sectionName: string }[];
  isMatrixLayout?: boolean;
  logs?: string[];
  auditReport?: {
    detectedSubject: string;
    teachersCount: number;
    classesCount: number;
    teachersRowIdx: number;
    classesColLetter: string;
    hoursColLetter: string;
    sheetName: string;
    isMatrixLayout: boolean;
    sampleAssignments: {
      cellRef: string;
      teacherName: string;
      className: string;
      val: string;
    }[];
  };
}

export interface MatrixCoordinates {
  teachersRowIdx: number;
  classesColIdx: number;
  hoursColIdx: number;
  teacherColumns: { name: string; colIdx: number }[];
  sectionRows: { r: number; sName: string; hours: number }[];
}

/**
 * Helper to determine if a string can represent a genuine teacher name.
 * High-precision check to avoid table borders, subject names, or administrative titles.
 */
export function isValidTeacherName(val: string): boolean {
  if (!val) return false;
  const text = val.trim();
  if (text.length < 2) return false;
  if (!isNaN(Number(text))) return false;

  const norm = normalizeStr(text);
  if (
    norm.includes('الرقم') || norm.includes('قسم') || norm.includes('فوج') ||
    norm.includes('ساع') || norm.includes('مجموع') || norm.includes('الحجم') ||
    norm.includes('التوقيت') || norm.includes('المادة') || norm.includes('استاذ') ||
    norm.includes('استاذة') || norm.includes('توقيع') || norm.includes('امضاء') ||
    norm.includes('انصبة') || norm.includes('نصاب') || norm.includes('جدول') ||
    norm.includes('مستوى') || norm.includes('ملاحظ') || norm.includes('توجيه') ||
    norm.includes('شعبة') || norm.includes('حصص') || norm.includes('حصة') ||
    norm.includes('معامل') || norm.includes('اللقب') || norm.includes('الاسم') ||
    norm.includes('السنة') || norm.includes('الدراسية') || norm.includes('اجمالي') ||
    norm.includes('مؤسسة') || norm.includes('ثانوية') || norm.includes('مدير') ||
    norm.includes('مفتش') || norm.includes('ختم') || norm.includes('تاريخ') ||
    norm.includes('الصفحة') || norm.includes('الهاتف')
  ) {
    return false;
  }
  return true;
}

/**
 * Helper to evaluate if a cell holds a high school class name representation (Algerian system)
 */
export function isClassValue(val: string): boolean {
  if (!val) return false;
  const originalTrimmed = val.trim();
  const norm = normalizeStr(originalTrimmed);
  if (!norm || norm.length <= 1) return false;

  // Level & stream checks, e.g. "3 ت ر" (Technique), "2 ع ت" (Science)
  const isAlgerianClass = /^[123][\s\S]*/.test(norm) && (
    norm.includes('تر') || norm.includes('عت') || norm.includes('لغ') || 
    norm.includes('اف') || norm.includes('ادب') || norm.includes('علم') ||
    norm.includes('رياض') || norm.includes('جم') || norm.includes('تس') ||
    norm.includes('جذع') || norm.includes('مشترك') || norm.includes('as')
  );

  if (isAlgerianClass) return true;

  // Direct keywords
  if (
    norm.includes('1as') || norm.includes('2as') || norm.includes('3as') ||
    norm.includes('جذع') || norm.includes('مشترك') || norm.includes('قسم') ||
    norm.includes('فوج') || norm.includes('شعبة') || norm.includes('بكالور')
  ) {
    return true;
  }

  return false;
}

/**
 * 1. detectClassesRows
 * Locates the main classes/sections column and extracts all valid class rows underneath.
 */
export function detectClassesRows(
  sheet: ExcelJS.Worksheet,
  customClassesColIdx?: number,
  customHoursColIdx?: number
): { classesColIdx: number; sectionRows: { r: number; sName: string; hours: number }[] } | null {
  let classesColIdx = customClassesColIdx !== undefined && customClassesColIdx > 0 ? customClassesColIdx : -1;
  
  const rowCount = Math.min(sheet.rowCount, 150);
  const colCount = Math.min(sheet.columnCount, 40);

  if (classesColIdx === -1) {
    let maxClassScore = 0;
    // Scan columns to locate class indicators
    for (let c = 1; c <= colCount; c++) {
      let classScore = 0;
      for (let r = 1; r <= rowCount; r++) {
        const cellVal = sheet.getRow(r).getCell(c).text || '';
        if (isClassValue(cellVal)) {
          classScore += 1;
        }
      }
      
      // Check column headers in rows 1 to 8 for explicit section markers
      for (let r = 1; r <= Math.min(rowCount, 8); r++) {
        const cellText = normalizeStr(sheet.getRow(r).getCell(c).text || '');
        if (
          cellText === 'القسم' || cellText === 'الفوج' || cellText === 'الافواج' || 
          cellText === 'الاقسام' || cellText === 'الشعبة' || cellText.includes('foudj') || 
          cellText.includes('classe') || cellText.includes('section')
        ) {
          classScore += 15;
        }
      }

      if (classScore > maxClassScore) {
        maxClassScore = classScore;
        classesColIdx = c;
      }
    }
  }

  if (classesColIdx === -1) {
    return null;
  }

  // Detect the accompanying weekly hours column
  const hoursColIdx = customHoursColIdx !== undefined && customHoursColIdx > 0
    ? customHoursColIdx
    : detectHoursColumn(sheet, classesColIdx);

  // Gather class rows below the headers
  const sectionRows: { r: number; sName: string; hours: number }[] = [];
  const startCheckingRow = 1;
  const maxSearchRow = Math.min(sheet.rowCount, 250);

  for (let r = startCheckingRow; r <= maxSearchRow; r++) {
    const row = sheet.getRow(r);
    const cellVal = row.getCell(classesColIdx).text?.trim() || '';
    if (!cellVal || isNoiseCell(cellVal) || isFooterOrSignatureRow(row)) {
      continue;
    }

    if (isClassValue(cellVal)) {
      let hours = 4; // safe fallback
      if (hoursColIdx !== -1) {
        const hText = row.getCell(hoursColIdx).text?.trim() || '';
        const parseFloatVal = parseFloat(hText.replace(/[^\d.]/g, ''));
        if (!isNaN(parseFloatVal) && parseFloatVal > 0 && parseFloatVal <= 18) {
          hours = parseFloatVal;
        }
      }
      sectionRows.push({ r, sName: cellVal, hours });
    }
  }

  if (sectionRows.length === 0) {
    return null;
  }

  return {
    classesColIdx,
    sectionRows
  };
}

/**
 * 2. detectTeachersRow
 * Scans top 15 rows horizontally to find the one holding adjacent/aligned teacher names.
 */
export function detectTeachersRow(
  sheet: ExcelJS.Worksheet,
  classesColIdx: number,
  customTeachersRowIdx?: number
): { teachersRowIdx: number; teacherColumns: { name: string; colIdx: number }[] } | null {
  const rowCount = Math.min(sheet.rowCount, 30);
  const colCount = Math.min(sheet.columnCount, 60);
  
  let teachersRowIdx = customTeachersRowIdx !== undefined && customTeachersRowIdx > 0 ? customTeachersRowIdx : -1;
  
  // Teachers are positioned in columns right after the section/class and hours columns
  const startColSearch = classesColIdx + 1;

  if (teachersRowIdx === -1) {
    let maxTeacherCount = 0;
    for (let r = 1; r <= Math.min(rowCount, 15); r++) {
      let teacherCount = 0;
      const row = sheet.getRow(r);
      
      for (let c = startColSearch; c <= colCount; c++) {
        const cellText = row.getCell(c).text?.trim() || '';
        if (cellText && isValidTeacherName(cellText)) {
          teacherCount++;
        }
      }

      if (teacherCount > maxTeacherCount && teacherCount >= 1) {
        maxTeacherCount = teacherCount;
        teachersRowIdx = r;
      }
    }
  }

  if (teachersRowIdx === -1) {
    return null;
  }

  // Compile teacher columns mapped with their index
  const teacherColumns: { name: string; colIdx: number }[] = [];
  const teacherRow = sheet.getRow(teachersRowIdx);
  
  for (let c = startColSearch; c <= colCount; c++) {
    const cellText = teacherRow.getCell(c).text?.trim() || '';
    if (cellText) {
      if (customTeachersRowIdx !== undefined || isValidTeacherName(cellText)) {
        teacherColumns.push({ name: cellText, colIdx: c });
      }
    }
  }

  if (teacherColumns.length === 0) {
    return null;
  }

  return {
    teachersRowIdx,
    teacherColumns
  };
}

/**
 * 3. detectHoursColumn
 * Finds the column which registers teaching hours per class.
 */
export function detectHoursColumn(sheet: ExcelJS.Worksheet, classesColIdx: number): number {
  const rowCount = Math.min(sheet.rowCount, 150);
  const colCount = Math.min(sheet.columnCount, 30);
  
  let hoursColIdx = -1;
  let maxHourHeaderScore = 0;
  
  for (let c = 1; c <= colCount; c++) {
    if (c === classesColIdx) continue;
    let hourScore = 0;
    
    for (let r = 1; r <= Math.min(rowCount, 8); r++) {
      const cellText = normalizeStr(sheet.getRow(r).getCell(c).text || '');
      if (
        cellText.includes('ساع') || cellText.includes('حجم') || cellText.includes('توقيت') ||
        cellText.includes('hour') || cellText.includes('time') || cellText.includes('duration')
      ) {
        hourScore += 20;
      }
    }

    let numericCount = 0;
    for (let r = 1; r <= rowCount; r++) {
      const cellVal = sheet.getRow(r).getCell(c).value;
      const num = typeof cellVal === 'number' ? cellVal : parseFloat(String(cellVal).trim());
      if (!isNaN(num) && num > 0 && num <= 12) {
        numericCount++;
      }
    }
    hourScore += numericCount * 0.8;

    if (hourScore > maxHourHeaderScore) {
      maxHourHeaderScore = hourScore;
      hoursColIdx = c;
    }
  }

  if (hoursColIdx === -1) {
    if (classesColIdx > 1) hoursColIdx = classesColIdx - 1;
    else hoursColIdx = classesColIdx + 1;
  }

  return hoursColIdx;
}

/**
 * 4. buildAssignmentMatrix
 * Builds the complete multi-dimensional representation of teacher, sections, and intersections.
 */
export function buildAssignmentMatrix(
  sheet: ExcelJS.Worksheet,
  overrides?: ParserOverrides,
  logs: string[] = []
): IntelligentParsedModel | null {
  const customClassesIdx = overrides?.classesColIdx;
  const customHoursIdx = overrides?.hoursColIdx;
  const customTeachersIdx = overrides?.teachersRowIdx;

  const classesRes = detectClassesRows(sheet, customClassesIdx, customHoursIdx);
  if (!classesRes) {
    logs.push(`[WARN] لم نكتشف عمود الأقسام تلقائياً في ورقة: ${sheet.name}. (تنبيه: يمكنك استخدام لوحة الدعم والتعافي Recovery لإجباره يدوياً)`);
    return null;
  }

  const teachersRes = detectTeachersRow(sheet, classesRes.classesColIdx, customTeachersIdx);
  if (!teachersRes) {
    logs.push(`[WARN] لم نتمكن من كشف صف مصفوفة الأساتذة في ورقة: ${sheet.name}.`);
    return null;
  }

  const hoursColIdx = customHoursIdx !== undefined && customHoursIdx > 0
    ? customHoursIdx
    : detectHoursColumn(sheet, classesRes.classesColIdx);

  logs.push(`[SUCCESS] تم استيراد هيكلية ورقة العمل "${sheet.name}" بنجاح:`);
  logs.push(` - صف الأساتذة المكتشف: الصف رقم ${teachersRes.teachersRowIdx} (${colIdxToLetter(teachersRes.teacherColumns[0]?.colIdx || 1)} إلى ${colIdxToLetter(teachersRes.teacherColumns[teachersRes.teacherColumns.length - 1]?.colIdx || 1)})`);
  logs.push(` - عمود الأقسام المعتمد: العمود ${colIdxToLetter(classesRes.classesColIdx)}`);
  logs.push(` - عمود الساعات التعليمية: العمود ${colIdxToLetter(hoursColIdx)}`);

  const foundTeachers: Teacher[] = [];
  const normalizedTeachersTracker = new Set<string>();

  // Map teachers with custom protection against duplicate column spellings
  teachersRes.teacherColumns.forEach((tc) => {
    const rawName = tc.name.trim();
    const normalized = normalizeStr(rawName);
    if (!normalized) return;

    if (normalizedTeachersTracker.has(normalized)) {
      logs.push(`[VALIDATION-WARN] تم كشف اسم الأستاذ المكرر "${rawName}" بترميز العمود. تم دمجهما تلقائياً لحفظ وحدة المرجع.`);
      return;
    }
    normalizedTeachersTracker.add(normalized);

    foundTeachers.push({
      id: `matrix_t_${tc.colIdx}_${Math.random().toString(36).substr(2, 5)}`,
      name: rawName,
      constraint: 'none',
      maxSections: 5
    });
  });

  const foundSections: Section[] = [];
  const foundAssignments: { teacherName: string; sectionName: string }[] = [];
  const foundSubjectsSet = new Set<string>();

  detectSubjectFromText(sheet.name, foundSubjectsSet);

  // Map sections & identify cross-join assignments
  classesRes.sectionRows.forEach((sr) => {
    let level: '1AS' | '2AS' | '3AS' = '2AS';
    let stream: Section['stream'] = 'علوم';

    const sName = sr.sName;
    const normName = normalizeStr(sName);
    
    // Safety guard against empty section rows or corrupted layout text
    if (!normName || normName.length < 2) {
      logs.push(`[VALIDATION-WARN] تخطي خلية فارغة أو مشوشة بالسطر ${sr.r}.`);
      return;
    }

    if (sr.hours <= 0) {
      logs.push(`[VALIDATION-ERR] الفوج "${sName}" بالسطر ${sr.r} يحمل حجماً ساعياً غير منطقي (${sr.hours} ساعة). جرى إصلاحه افتراضياً لـ 4 ساعات.`);
      sr.hours = 4;
    }

    if (normName.startsWith('3') || normName.includes('ثالثه') || normName.includes('3as') || normName.includes('بكالور')) {
      level = '3AS';
    } else if (normName.startsWith('1') || normName.includes('اولي') || normName.includes('جذع') || normName.includes('1as')) {
      level = '1AS';
    } else if (normName.startsWith('2') || normName.includes('ثانيه') || normName.includes('2as')) {
      level = '2AS';
    }

    if (normName.includes('ادبا') || normName.includes('ادب') || normName.includes('فلسف') || normName.includes('لغ') || normName.includes('لغات')) {
      stream = 'لغات';
    } else if (normName.includes('فلسف') || normName.includes('آداب') || normName.includes('ادبي')) {
      stream = 'آداب';
    } else if (normName.includes('تقني') || normName.includes('تكنو') || normName.includes('رياضي')) {
      stream = 'تقني رياضى';
    } else if (normName.includes('تسيير') || normName.includes('اقتصاد') || normName.includes('ج م ت') || normName.includes('محاسب')) {
      stream = 'تسيير';
    } else if (normName.includes('رياضيات')) {
      stream = 'رياضيات';
    } else if (normName.includes('ج م ع') || normName.includes('علوم') || normName.includes('تجريبية')) {
      stream = 'علوم';
    } else {
      stream = 'عام';
    }

    foundSections.push({
      id: `matrix_s_${sr.r}_${Math.random().toString(36).substr(2, 5)}`,
      name: sName,
      hours: sr.hours,
      level,
      stream
    });

    // Check intersecting columns for already recorded allocations
    const rowObj = sheet.getRow(sr.r);
    teachersRes.teacherColumns.forEach((tc) => {
      const cellObj = rowObj.getCell(tc.colIdx);
      const valText = cellObj.text?.trim();
      
      if (valText !== null && valText !== undefined && valText !== '') {
        const parsedVal = parseFloat(valText);
        if (valText.length > 0 && (isNaN(parsedVal) || parsedVal > 0)) {
          foundAssignments.push({
            teacherName: tc.name,
            sectionName: sName
          });
        }
      }
    });
  });

  const sampleAssignments: { cellRef: string; teacherName: string; className: string; val: string }[] = [];
  classesRes.sectionRows.forEach((sr) => {
    const rowObj = sheet.getRow(sr.r);
    teachersRes.teacherColumns.forEach((tc) => {
      const cellObj = rowObj.getCell(tc.colIdx);
      const valText = cellObj.text?.trim() || '';
      if (valText && sampleAssignments.length < 5) {
        sampleAssignments.push({
          cellRef: `${colIdxToLetter(tc.colIdx)}${sr.r}`,
          teacherName: tc.name,
          className: sr.sName,
          val: valText
        });
      }
    });
  });

  const subjectList = Array.from(foundSubjectsSet);
  const detectedSubjectName = subjectList[0] || 'الرياضيات';

  logs.push(`[SUCCESS] تم استيراد عدد ${foundTeachers.length} أساتذة و ${foundSections.length} فوج بيداغوجي لـ (${detectedSubjectName}) في مصفوفة الإسناد.`);

  return {
    subjects: subjectList,
    teachers: foundTeachers,
    classes: foundSections,
    assignments: foundAssignments,
    isMatrixLayout: true,
    logs,
    auditReport: {
      detectedSubject: detectedSubjectName,
      teachersCount: foundTeachers.length,
      classesCount: foundSections.length,
      teachersRowIdx: teachersRes.teachersRowIdx,
      classesColLetter: colIdxToLetter(classesRes.classesColIdx),
      hoursColLetter: colIdxToLetter(hoursColIdx),
      sheetName: sheet.name,
      isMatrixLayout: true,
      sampleAssignments
    }
  };
}

/**
 * 5. exportAssignmentsToExcel
 * Custom modifications back layout inside original sheets while perfectly preserving administrative styling.
 */
export async function exportAssignmentsToExcel(
  originalFile: File,
  proposal: Proposal,
  subjectName: string
): Promise<Blob> {
  const arrayBuffer = await originalFile.arrayBuffer();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(arrayBuffer);

  let updatedMatrix = false;

  workbook.eachSheet((sheet) => {
    const classesRes = detectClassesRows(sheet);
    if (!classesRes) return;

    const teachersRes = detectTeachersRow(sheet, classesRes.classesColIdx);
    if (!teachersRes) return;

    updatedMatrix = true;

    // Mutate cell values directly at coordinates
    classesRes.sectionRows.forEach((sr) => {
      const row = sheet.getRow(sr.r);

      // Determine who was assigned
      let assignedTeacherName = '';
      const normSectionName = normalizeStr(sr.sName);
      
      for (const ta of proposal.assignments) {
        if (ta.sections.some(s => normalizeStr(s.name) === normSectionName)) {
          assignedTeacherName = ta.teacherName;
          break;
        }
      }

      teachersRes.teacherColumns.forEach((tc) => {
        const cell = row.getCell(tc.colIdx);
        if (assignedTeacherName && normalizeStr(tc.name) === normalizeStr(assignedTeacherName)) {
          cell.value = sr.hours; // set teaching hours on match
        } else {
          cell.value = null; // empty string for unassigned columns
        }
      });
    });
  });

  const buffer = await workbook.xlsx.writeBuffer();
  return new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

/**
 * Coordinates bridge for compatibility with service callbacks
 */
export function detectMatrixCoordinates(sheet: ExcelJS.Worksheet): MatrixCoordinates | null {
  const classesRes = detectClassesRows(sheet);
  if (!classesRes) return null;
  
  const teachersRes = detectTeachersRow(sheet, classesRes.classesColIdx);
  if (!teachersRes) return null;

  const hoursColIdx = detectHoursColumn(sheet, classesRes.classesColIdx);

  return {
    teachersRowIdx: teachersRes.teachersRowIdx,
    classesColIdx: classesRes.classesColIdx,
    hoursColIdx: hoursColIdx,
    teacherColumns: teachersRes.teacherColumns,
    sectionRows: classesRes.sectionRows
  };
}

/**
 * Unified scanner to intelligently fetch the complete layout with manual overrides and logs
 */
export async function scanAndParseExcelFile(file: File, overrides?: ParserOverrides): Promise<IntelligentParsedModel> {
  const logs: string[] = [];
  logs.push(`[INFO] بدء تحليل وتدقيق الملف: "${file.name}" | الحجم: ${(file.size / 1024).toFixed(1)} KB`);

  let workbook: ExcelJS.Workbook;
  try {
    const arrayBuffer = await file.arrayBuffer();
    workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(arrayBuffer);
    logs.push(`[SUCCESS] تم تحميل هيكل ملف Excel بنجاح. عدد أوراق العمل المكتشفة: ${workbook.worksheets.length}`);
  } catch (error: any) {
    logs.push(`[CRITICAL-ERROR] فشل تحميل الملف البرمجي لـ Excel. سبب محتمل: الملف تالف أو فارغ أو ذو ترميز محمي.`);
    throw new Error('الملف المرفوع تالف أو ذو تنسيق غير مدعوم. يرجى التأكد من حفظه بصيغة .xlsx القياسية.');
  }

  const foundTeachers: Teacher[] = [];
  const foundSections: Section[] = [];
  const foundSubjectsSet = new Set<string>();
  const foundAssignments: { teacherName: string; sectionName: string }[] = [];
  let parsedFromMatrix = false;
  let activeAuditReport: any = null;

  const filename = file.name;
  detectSubjectFromText(filename, foundSubjectsSet);

  // If a custom sheet name is forced, look for it first
  let sheetsToScan = workbook.worksheets;
  if (overrides?.sheetName) {
    const matched = workbook.worksheets.find(s => s.name === overrides.sheetName);
    if (matched) {
      sheetsToScan = [matched];
      logs.push(`[INFO] تم تفعيل "وضع ورقة العمل المخصصة": جرى عزل الفحص في ورقة "${overrides.sheetName}" فقط.`);
    } else {
      logs.push(`[WARN] لم يتم العثور على ورقة العمل المطلوبة "${overrides.sheetName}". جاري الرجوع للمسح التلقائي.`);
    }
  }

  for (const sheet of sheetsToScan) {
    if (sheet.rowCount === 0) {
      logs.push(`[INFO] تخطي ورقة العمل الفارغة: "${sheet.name}"`);
      continue;
    }

    detectSubjectFromText(sheet.name, foundSubjectsSet);

    // Call buildAssignmentMatrix FIRST
    const matrixRes = buildAssignmentMatrix(sheet, overrides, logs);
    if (matrixRes && matrixRes.teachers.length > 0 && matrixRes.classes.length > 0) {
      parsedFromMatrix = true;
      if (!activeAuditReport) {
        activeAuditReport = matrixRes.auditReport;
      }

      // Merge results with de-duplication logs
      matrixRes.teachers.forEach((t) => {
        if (!foundTeachers.some(ex => normalizeStr(ex.name) === normalizeStr(t.name))) {
          foundTeachers.push(t);
        } else {
          logs.push(`[INFO] دمج الأستاذ "${t.name}" عبر أوراق العمل لتفادي تكراره في المخطط.`);
        }
      });

      matrixRes.classes.forEach((s) => {
        if (!foundSections.some(ex => normalizeStr(ex.name) === normalizeStr(s.name))) {
          foundSections.push(s);
        } else {
          logs.push(`[INFO] تم كشف الفوج المشترك "${s.name}". تم توحيد مرجعيته البيداغوجية.`);
        }
      });

      matrixRes.assignments.forEach((as) => {
        foundAssignments.push(as);
      });

      matrixRes.subjects.forEach((subj) => {
        foundSubjectsSet.add(subj);
      });
    } else {
      // Fallback scanning
      logs.push(`[INFO] جاري تجريب المسح الخطي العمودي التقليدي في ورقة "${sheet.name}"...`);
      const rowCount = Math.min(sheet.rowCount, 400);
      for (let r = 1; r <= rowCount; r++) {
        const row = sheet.getRow(r);
        
        let teacherHeaderScore = 0;
        let sectionHeaderScore = 0;

        let nameColIdx = -1;
        let limitColIdx = -1;
        let constraintColIdx = -1;

        let secNameColIdx = -1;
        let secHoursColIdx = -1;
        let secStreamColIdx = -1;
        let secLevelColIdx = -1;

        row.eachCell((cell, colIdx) => {
          const text = cell.text || '';
          const norm = normalizeStr(text);
          if (!norm) return;

          detectSubjectFromText(text, foundSubjectsSet);

          if (norm.includes('استاذ') || norm.includes('معلم') || norm.includes('الاسم') || norm.includes('اللقب') || norm.includes('teacher') || norm.includes('name')) {
            teacherHeaderScore += 1;
            if (nameColIdx === -1) nameColIdx = colIdx;
          }
          if (norm.includes('اقصي') || norm.includes('حد') || norm.includes('فوج') || norm.includes('افواج') || norm.includes('ساع') || norm.includes('max') || norm.includes('limit')) {
            if (limitColIdx === -1) limitColIdx = colIdx;
          }
          if (norm.includes('قيد') || norm.includes('قيود') || norm.includes('ملاحظ') || norm.includes('بيدغوج') || norm.includes('عائق') || norm.includes('constraint')) {
            if (constraintColIdx === -1) constraintColIdx = colIdx;
          }

          if (norm.includes('فوج') || norm.includes('قسم') || norm.includes('القسم') || norm.includes('الفوج') || norm.includes('الأفواج') || norm.includes('الأقسام') || norm.includes('section') || norm.includes('class')) {
            sectionHeaderScore += 1;
            if (secNameColIdx === -1) secNameColIdx = colIdx;
          }
          if (norm.includes('ساعه') || norm.includes('ساعات') || norm.includes('حجم') || norm.includes('توقيت') || norm.includes('ساعي') || norm.includes('time') || norm.includes('hour')) {
            sectionHeaderScore += 0.5;
            if (secHoursColIdx === -1) secHoursColIdx = colIdx;
          }
          if (norm.includes('شعبه') || norm.includes('تخصص') || norm.includes('مجال') || norm.includes('اتجاه') || norm.includes('stream') || norm.includes('track')) {
            if (secStreamColIdx === -1) secStreamColIdx = colIdx;
          }
          if (norm.includes('مستوي') || norm.includes('طور') || norm.includes('سنه') || norm.includes('level') || norm.includes('year') || norm.includes('grade')) {
            if (secLevelColIdx === -1) secLevelColIdx = colIdx;
          }
        });

        if (teacherHeaderScore >= 1 && nameColIdx !== -1 && !isRowHeaderOfSections(row)) {
          let emptyRowCount = 0;
          for (let nextR = r + 1; nextR <= sheet.rowCount; nextR++) {
            const dataRow = sheet.getRow(nextR);
            const tName = dataRow.getCell(nameColIdx).text?.trim();

            if (!tName || isFooterOrSignatureRow(dataRow)) {
              emptyRowCount++;
              if (emptyRowCount >= 5) break; 
              continue;
            }
            emptyRowCount = 0;

            if (isNoiseCell(tName)) continue;
            if (foundTeachers.some(t => t.name === tName)) continue;

            let constraint: ConstraintType = 'none';
            if (constraintColIdx !== -1) {
              const rawConst = dataRow.getCell(constraintColIdx).text || '';
              const normConst = normalizeStr(rawConst);
              if (normConst.includes('ممنوع') || normConst.includes('منع') || normConst.includes('بدونبكالوريا') || normConst.includes('نهائي') || normConst.includes('لايقوم') || normConst.includes('مستبعد')) {
                constraint = 'no_bac';
              } else if (normConst.includes('علمي') || normConst.includes('تجريب') || normConst.includes('تقني')) {
                constraint = 'must_bac_sci';
              } else if (normConst.includes('رياضيات') || normConst.includes('ثقيل') || normConst.includes('صعب')) {
                constraint = 'must_tech_or_heavy';
              } else if (normConst.includes('تسيير') || normConst.includes('اقتصاد') || normConst.includes('ميسر') || normConst.includes('ادبي')) {
                constraint = 'must_bac_mgt';
              }
            }

            let maxSections = 5;
            if (limitColIdx !== -1) {
              const rawLVal = dataRow.getCell(limitColIdx).text || '';
              const rawL = parseInt(rawLVal.replace(/[^\d]/g, ''), 10);
              if (!isNaN(rawL) && rawL > 0) {
                maxSections = rawL;
              }
            }

            foundTeachers.push({
              id: `scan_t_${nextR}_${Math.random().toString(36).substr(2, 5)}`,
              name: tName,
              constraint,
              maxSections
            });
          }
          r += 10;
        }

        if (sectionHeaderScore >= 1.5 && secNameColIdx !== -1) {
          let emptyRowCount = 0;
          for (let nextR = r + 1; nextR <= sheet.rowCount; nextR++) {
            const dataRow = sheet.getRow(nextR);
            const sName = dataRow.getCell(secNameColIdx).text?.trim();

            if (!sName || isFooterOrSignatureRow(dataRow)) {
              emptyRowCount++;
              if (emptyRowCount >= 5) break;
              continue;
            }
            emptyRowCount = 0;

            if (isNoiseCell(sName)) continue;
            if (foundSections.some(s => s.name === sName)) continue;

            let hours = 4;
            if (secHoursColIdx !== -1) {
              const valText = dataRow.getCell(secHoursColIdx).text || '';
              const rawH = parseFloat(valText.replace(/[^\d.]/g, ''));
              if (!isNaN(rawH) && rawH > 0) {
                hours = rawH;
              }
            }

            let level: '1AS' | '2AS' | '3AS' = '2AS';
            if (secLevelColIdx !== -1 && dataRow.getCell(secLevelColIdx).text) {
              const lText = normalizeStr(dataRow.getCell(secLevelColIdx).text || '');
              if (lText.includes('3') || lText.includes('ثالث') || lText.includes('بكالور')) {
                level = '3AS';
               } else if (lText.includes('1') || lText.includes('اول') || lText.includes('جذع')) {
                 level = '1AS';
               } else {
                 level = '2AS';
               }
            } else {
              const normName = normalizeStr(sName);
              if (normName.startsWith('3') || normName.includes('ثالثه') || normName.includes('3as')) {
                level = '3AS';
              } else if (normName.startsWith('1') || normName.includes('اولي') || normName.includes('جذع') || normName.includes('1as')) {
                level = '1AS';
              } else if (normName.startsWith('2') || normName.includes('ثانيه') || normName.includes('2as')) {
                level = '2AS';
              }
            }

            let stream: Section['stream'] = 'علوم';
            if (secStreamColIdx !== -1 && dataRow.getCell(secStreamColIdx).text) {
              const sText = normalizeStr(dataRow.getCell(secStreamColIdx).text || '');
              if (sText.includes('اداب') || sText.includes('فلسف')) {
                stream = 'آداب';
              } else if (sText.includes('تقني') || sText.includes('تكنولوج')) {
                stream = 'تقني رياضى';
              } else if (sText.includes('تسيير') || sText.includes('اقتصاد')) {
                stream = 'تسيير';
              } else if (sText.includes('لغات')) {
                stream = 'لغات';
              } else if (sText.includes('رياضيات') || sText.includes('رياضي')) {
                stream = 'رياضيات';
              } else if (sText.includes('عام') || sText.includes('مشترك')) {
                stream = 'عام';
              } else {
                stream = 'علوم';
              }
            } else {
              const normName = normalizeStr(sName);
              if (normName.includes('ادبا') || normName.includes('ادب') || normName.includes('فلسف') || normName.includes('لغ')) {
                stream = 'آداب';
              } else if (normName.includes('تقني') || normName.includes('تكنو') || normName.includes('رياضي')) {
                stream = 'تقني رياضى';
              } else if (normName.includes('تسيير') || normName.includes('اقتصاد') || normName.includes('ج م ت')) {
                stream = 'تسيير';
              } else if (normName.includes('لغات')) {
                stream = 'لغات';
              } else if (normName.includes('رياضيات')) {
                stream = 'رياضيات';
              } else if (normName.includes('ج م ع') || normName.includes('علوم')) {
                stream = 'علوم';
              } else {
                stream = 'عام';
              }
            }

            foundSections.push({
              id: `scan_s_${nextR}_${Math.random().toString(36).substr(2, 5)}`,
              name: sName,
              hours,
              level,
              stream
            });
          }
          r += 10;
        }
      }
    }
  }

  // Fallbacks seeders if nothing was found
  if (foundTeachers.length === 0) {
    logs.push('[WARN] لم نكتشف أي قائمة للأساتذة عبر تحليل الهيكلية. تفعيل خطة التغطية الاحتياطية Fallback لتغذية البيانات بأساتذة عشوائيين لقراءة القافلة.');
    fallbackTeacherFinder(workbook, foundTeachers);
  }
  if (foundSections.length === 0) {
    logs.push('[WARN] لم يعثر المعالج الذكي على أي أقسام/أفواج دراسية رسمية. جاري التعافي التلقائي بتوليد قائمة افتراضية لتجنب الخلو المرجعي.');
    fallbackSectionFinder(workbook, foundSections);
  }

  const subjectList = Array.from(foundSubjectsSet);
  const finalSubject = subjectList.length > 0 ? subjectList[0] : 'الرياضيات';

  logs.push(`[SUCCESS] اكتمل مسح واستواء البيانات بنجاح: تم التوصل لـ ${foundTeachers.length} أستاذ، و ${foundSections.length} مجمعاً صفياً لمادة "${finalSubject}".`);

  return {
    subjects: subjectList.length > 0 ? subjectList : [finalSubject],
    teachers: foundTeachers,
    classes: foundSections,
    assignments: foundAssignments,
    isMatrixLayout: parsedFromMatrix,
    logs,
    auditReport: activeAuditReport || {
      detectedSubject: finalSubject,
      teachersCount: foundTeachers.length,
      classesCount: foundSections.length,
      teachersRowIdx: 2,
      classesColLetter: 'B',
      hoursColLetter: 'C',
      sheetName: workbook.worksheets[0]?.name || 'Sheet1',
      isMatrixLayout: parsedFromMatrix,
      sampleAssignments: []
    }
  };
}

/**
 * Checks cell texts for educational subject keywords
 */
function detectSubjectFromText(text: string, subjectSet: Set<string>): void {
  if (!text) return;
  const norm = normalizeStr(text);

  if (norm.includes('رياضيات') || norm.includes('رياضي') || norm.includes('math')) {
    subjectSet.add('الرياضيات');
  } else if (norm.includes('فيزياء') || norm.includes('كيمياء') || norm.includes('علومفيزيائيه') || norm.includes('ph')) {
    subjectSet.add('العلوم الفيزيائية');
  } else if (norm.includes('طبيع') || norm.includes('حياه') || norm.includes('علومطبيعيه') || norm.includes('science') || norm.includes('nat')) {
    subjectSet.add('علوم الطبيعة والحياة');
  } else if (norm.includes('عرب') || norm.includes('ادب') || norm.includes('لغهعربيه') || norm.includes('ara')) {
    subjectSet.add('اللغة العربية وآدابها');
  } else if (norm.includes('فرنسي') || norm.includes('fr')) {
    subjectSet.add('اللغة الفرنسية');
  } else if (norm.includes('انجليز') || norm.includes('eng')) {
    subjectSet.add('اللغة الإنجليزية');
  } else if (norm.includes('تاريخ') || norm.includes('جغرافيا') || norm.includes('فلسف') || norm.includes('اسلامي')) {
    subjectSet.add('العلوم الإنسانية والاجتماعية');
  }
}

/**
 * Is this text a noisy row description or footer?
 */
function isFooterOrSignatureRow(row: ExcelJS.Row): boolean {
  let isFooter = false;
  row.eachCell((cell) => {
    const val = normalizeStr(cell.text || '');
    if (
      val.includes('توقيع') ||
      val.includes('عنالمدير') ||
      val.includes('مفتش') ||
      val.includes('مجموع') ||
      val.includes('اجمالي') ||
      val.includes('الهاتف') ||
      val.includes('ملاحظه') ||
      val.includes('ختم') ||
      val.includes('امضاء') ||
      val.includes('التاريخ') ||
      val.includes('الصفحة')
    ) {
      isFooter = true;
    }
  });
  return isFooter;
}

/**
 * Identify sections check to prevent collision
 */
function isRowHeaderOfSections(row: ExcelJS.Row): boolean {
  let textFound = '';
  row.eachCell((cell) => {
    const text = normalizeStr(cell.text || '');
    if (text.includes('قسم') || text.includes('فوج') || text.includes('القسم') || text.includes('الفوج')) {
      textFound = text;
    }
  });
  return textFound !== '';
}

function isNoiseCell(text: string): boolean {
  const norm = normalizeStr(text);
  if (!norm || norm.length <= 1) return true;
  // Header values
  if (
    norm.includes('الاسم') ||
    norm.includes('اللقب') ||
    norm.includes('الرقم') ||
    norm.includes('المادة') ||
    norm.includes('جدول') ||
    norm.includes('إسناد') ||
    norm.includes('ثانوية') ||
    norm.includes('مديرية') ||
    norm.includes('وزارة') ||
    norm.includes('الجمهورية') ||
    norm.includes('ملاحظات') ||
    norm.includes('امضاء')
  ) {
    return true;
  }
  return false;
}

/**
 * Raw Scanning Fallback - scans all text values in worksheet without structural filters
 */
function fallbackTeacherFinder(workbook: ExcelJS.Workbook, list: Teacher[]): void {
  workbook.eachSheet((sheet) => {
    const rowCount = Math.min(sheet.rowCount, 100);
    for (let r = 2; r <= rowCount; r++) {
      const row = sheet.getRow(r);
      const cellVal = row.getCell(1).text?.trim(); // check first col
      if (cellVal && cellVal.length > 2 && !isNoiseCell(cellVal)) {
        if (!list.some(t => t.name === cellVal)) {
          list.push({
            id: `fall_t_${r}_${Math.random().toString(36).substr(2, 4)}`,
            name: cellVal,
            constraint: 'none',
            maxSections: 5
          });
        }
      }
    }
  });
}

/**
 * Raw Scanning Fallback - classes
 */
function fallbackSectionFinder(workbook: ExcelJS.Workbook, list: Section[]): void {
  workbook.eachSheet((sheet) => {
    const rowCount = Math.min(sheet.rowCount, 100);
    for (let r = 2; r <= rowCount; r++) {
      const row = sheet.getRow(r);
      const cellVal = row.getCell(2).text?.trim() || row.getCell(1).text?.trim();
      if (cellVal && (cellVal.includes('AS') || cellVal.includes('أولى') || cellVal.includes('ثانية') || cellVal.includes('جذع') || cellVal.includes('ع'))) {
        if (!isNoiseCell(cellVal) && !list.some(s => s.name === cellVal)) {
          list.push({
            id: `fall_s_${r}_${Math.random().toString(36).substr(2, 4)}`,
            name: cellVal,
            hours: 4,
            level: cellVal.includes('3') ? '3AS' : cellVal.includes('1') ? '1AS' : '2AS',
            stream: cellVal.includes('ع') ? 'علوم' : 'عام'
          });
        }
      }
    }
  });
}
