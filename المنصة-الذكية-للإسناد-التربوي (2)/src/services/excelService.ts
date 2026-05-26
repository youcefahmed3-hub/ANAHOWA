import ExcelJS from 'exceljs';
import { Teacher, Section, Proposal, ConstraintType } from '../types';
import {
  scanAndParseExcelFile,
  detectMatrixCoordinates,
  normalizeStr,
  colIdxToLetter,
  ParserOverrides,
  detectClassesRows,
  detectTeachersRow,
  detectHoursColumn
} from './excelParser';

/**
 * Helper to normalize string for comparisons
 */
function normalizeString(str: string): string {
  if (!str) return '';
  return str
    .trim()
    .toLowerCase()
    .replace(/[أإآا]/g, 'ا')
    .replace(/ة/g, 'ه')
    .replace(/ى/g, 'ي')
    .replace(/\s+/g, '');
}

/**
 * Intelligent excel scanner
 */
export interface ExtractedData {
  teachers: Teacher[];
  sections: Section[];
  materialName: string;
  auditReport?: any;
  logs?: string[];
}

export async function parseExcelFile(file: File, overrides?: ParserOverrides): Promise<ExtractedData> {
  const result = await scanAndParseExcelFile(file, overrides);
  return {
    teachers: result.teachers,
    sections: result.classes,
    materialName: result.subjects[0] || 'الرياضيات',
    auditReport: result.auditReport,
    logs: result.logs
  };
}

/**
 * Modifies and saves Excel file with details of the chosen Proposal
 */
export async function writeProposalToExcel(
  originalFile: File,
  proposal: Proposal,
  subjectName: string,
  overrides?: ParserOverrides
): Promise<Blob> {
  const arrayBuffer = await originalFile.arrayBuffer();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(arrayBuffer);

  let updatedMatrix = false;

  // 1. Scan for and modify Matrix sheets if present
  let sheetsToScan = workbook.worksheets;
  if (overrides?.sheetName) {
    const matched = workbook.worksheets.find(s => s.name === overrides.sheetName);
    if (matched) {
      sheetsToScan = [matched];
    }
  }

  sheetsToScan.forEach((sheet) => {
    const classesRes = detectClassesRows(sheet, overrides?.classesColIdx, overrides?.hoursColIdx);
    if (!classesRes) return;
    const teachersRes = detectTeachersRow(sheet, classesRes.classesColIdx, overrides?.teachersRowIdx);
    if (!teachersRes) return;
    const hoursColIdx = overrides?.hoursColIdx !== undefined && overrides.hoursColIdx > 0
      ? overrides.hoursColIdx
      : detectHoursColumn(sheet, classesRes.classesColIdx);

    const coords = {
      teachersRowIdx: teachersRes.teachersRowIdx,
      classesColIdx: classesRes.classesColIdx,
      hoursColIdx: hoursColIdx,
      teacherColumns: teachersRes.teacherColumns,
      sectionRows: classesRes.sectionRows
    };

    if (coords && coords.teacherColumns.length > 0 && coords.sectionRows.length > 0) {
      updatedMatrix = true;
      coords.sectionRows.forEach((sr) => {
        const row = sheet.getRow(sr.r);
        
        // Find which teacher is assigned to this section in our proposal
        let assignedTeacherName = '';
        const normSectionName = normalizeStr(sr.sName);
        for (const ta of proposal.assignments) {
          if (ta.sections.some(s => normalizeStr(s.name) === normSectionName)) {
            assignedTeacherName = ta.teacherName;
            break;
          }
        }

        // Fill in hours at the correct teacher column intersection, and clear other teacher columns
        coords.teacherColumns.forEach((tc) => {
          const cell = row.getCell(tc.colIdx);
          const cellRef = `${colIdxToLetter(tc.colIdx)}${sr.r}`;

          try {
            // Protection for merged cells (ExcelJS master lookup)
            const actualCell = cell.master || cell;
            
            if (actualCell) {
              if (assignedTeacherName && normalizeStr(tc.name) === normalizeStr(assignedTeacherName)) {
                if (sr.hours !== undefined) {
                  // Write only the value, preserving native borders, styles, widths and alignments
                  actualCell.value = sr.hours;
                  
                  // Debug logging format requested by user
                  console.log(
                    `[EXPORT]\nCell: ${cellRef}\nTeacher: ${tc.name}\nClass: ${sr.sName}\nWritten Value: ${sr.hours}`
                  );
                }
              } else {
                // Clear out of old/inactive teacher cells to prevent double assignment layouts
                actualCell.value = null;
              }
            }
          } catch (innerError) {
            console.error(`[SAFE EXPORT ERROR] Failed to write to cell ${cellRef}`, innerError);
          }
        });
      });
    }
  });

  const buffer = await workbook.xlsx.writeBuffer();
  
  if (!buffer || buffer.byteLength === 0) {
    throw new Error('فشل التصدير: ملف الإخراج تالف أو فارغ.');
  }

  return new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}
