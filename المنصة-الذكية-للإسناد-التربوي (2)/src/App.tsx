/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useRef } from 'react';
import {
  Plus,
  Trash2,
  Play,
  Printer,
  Copy,
  Check,
  AlertCircle,
  BookOpen,
  Users,
  CheckCircle2,
  TrendingUp,
  RefreshCw,
  Sliders,
  UserCheck,
  FileSpreadsheet,
  Layers,
  GraduationCap,
  Calendar,
  X,
  Compass,
  FileSignature,
  HelpCircle,
  Upload,
  Download,
  AlertTriangle,
  FolderClosed,
  Save,
  Database
} from 'lucide-react';
import { Teacher, Section, Proposal, ConstraintType } from './types';
import { solveAssignments, DEFAULT_TEMPLATES } from './utils/solver';
import { parseExcelFile, writeProposalToExcel } from './services/excelService';
import {
  saveProjectToLocal,
  loadProjectFromLocal,
  getLocalProjectsList,
  deleteLocalProject,
  saveAppSettings,
  loadAppSettings,
  SavedProject
} from './services/dbService';

/**
 * Automatically calculates standard weekly hours of the active subject based on Algerian high school pedagogical norms
 */
export function getAutoFilledHours(level: '1AS' | '2AS' | '3AS', stream: Section['stream'], subject: string): number {
  const normSubject = subject.trim().toLowerCase();

  // 1. Math / الرياضيات
  if (normSubject.includes('رياض') || normSubject.includes('math')) {
    if (level === '1AS') {
      return stream === 'آداب' ? 3 : 6;
    } else if (level === '2AS') {
      if (stream === 'رياضيات' || stream === 'تقني رياضى') return 6;
      if (stream === 'علوم') return 5;
      if (stream === 'تسيير') return 3;
      return 2; // آداب / لغات
    } else { // 3AS (Bac)
      if (stream === 'رياضيات' || stream === 'تقني رياضى') return 6;
      if (stream === 'علوم') return 5;
      if (stream === 'تسيير') return 4;
      return 2; // آداب / لغات
    }
  }

  // 2. Physics / العلوم الفيزيائية / الفيزياء
  if (normSubject.includes('فيز') || normSubject.includes('ph') || normSubject.includes('كيم')) {
    if (level === '1AS') {
      return stream === 'آداب' ? 2 : 4;
    } else if (level === '2AS') {
      if (stream === 'رياضيات' || stream === 'تقني رياضى' || stream === 'علوم') return 4;
      return 2; // fallbacks
    } else { // 3AS
      if (stream === 'رياضيات' || stream === 'تقني رياضى' || stream === 'علوم') return 6;
      return 2;
    }
  }

  // 3. Life Sciences / علوم الطبيعة والحياة / العلوم الطبيعية
  if (normSubject.includes('طبيع') || normSubject.includes('حيا') || normSubject.includes('علومط') || normSubject.includes('sci')) {
    if (level === '1AS') {
      return stream === 'آداب' ? 2 : 4;
    } else if (level === '2AS') {
      if (stream === 'علوم') return 4;
      if (stream === 'رياضيات') return 2;
      return 2;
    } else { // 3AS
      if (stream === 'علوم') return 6;
      if (stream === 'رياضيات') return 2;
      return 2;
    }
  }

  // 4. Arabic / اللغة العربية وآدابها / اللغة العربية
  if (normSubject.includes('عرب') || normSubject.includes('أدب') || normSubject.includes('ara')) {
    if (level === '1AS') {
      return stream === 'آداب' ? 5 : 3;
    } else if (level === '2AS') {
      if (stream === 'آداب') return 6;
      if (stream === 'لغات') return 5;
      return 3; // علوم / تسيير
    } else { // 3AS
      if (stream === 'آداب') return 6;
      if (stream === 'لغات') return 5;
      return 3;
    }
  }

  // 5. French / اللغة الفرنسية
  if (normSubject.includes('فرنس') || normSubject.includes('fr')) {
    if (level === '1AS') {
      return stream === 'آداب' ? 4 : 3;
    } else if (level === '2AS') {
      if (stream === 'لغات') return 5;
      if (stream === 'آداب') return 4;
      return 3;
    } else { // 3AS
      if (stream === 'لغات') return 5;
      if (stream === 'آداب') return 4;
      return 3;
    }
  }

  // 6. English / اللغة الإنجليزية
  if (normSubject.includes('نجليز') || normSubject.includes('eng')) {
    if (level === '1AS') {
      return stream === 'آداب' ? 4 : 3;
    } else if (level === '2AS') {
      if (stream === 'لغات') return 5;
      if (stream === 'آداب') return 4;
      return 3;
    } else { // 3AS
      if (stream === 'لغات') return 5;
      if (stream === 'آداب') return 4;
      return 3;
    }
  }

  // 7. History & Geography / التاريخ والجغرافيا
  if (normSubject.includes('تاريخ') || normSubject.includes('جغراف') || normSubject.includes('hist')) {
    if (level === '1AS') {
      return stream === 'آداب' ? 3 : 2;
    } else if (level === '2AS') {
      if (stream === 'آداب') return 4;
      if (stream === 'لغات') return 3;
      return 2;
    } else { // 3AS
      if (stream === 'آداب') return 4;
      if (stream === 'لغات') return 3;
      return 2;
    }
  }

  // 8. Islamic Sciences / العلوم الإسلامية
  if (normSubject.includes('إسلام') || normSubject.includes('شرع') || normSubject.includes('isl')) {
    return 2; // Constantly 2 hours for all streams and levels in Algerian secondary education
  }

  // 9. Philosophy / الفلسفة
  if (normSubject.includes('فلسف') || normSubject.includes('phil')) {
    if (level === '1AS') return 2; // default fallback if assigned in 1AS
    if (level === '2AS') {
      if (stream === 'آداب') return 5;
      if (stream === 'لغات') return 3;
      return 2;
    } else { // 3AS
      if (stream === 'آداب') return 6;
      if (stream === 'لغات') return 4;
      return 2;
    }
  }

  // 10. Technology / الهندسة (الكهربائية/المدنية/الميكانيكية/الطرائق)
  if (normSubject.includes('تكنول') || normSubject.includes('هندس') || normSubject.includes('tech')) {
    if (level === '1AS') {
      return stream === 'علوم' ? 4 : 2;
    } else {
      if (stream === 'تقني رياضى') return 4;
      return 2;
    }
  }

  // 11. Accounting & Finance & Economy / التسيير المحاسبي والمالي / الاقتصاد والمناجمنت / القانون
  if (normSubject.includes('تسيير') || normSubject.includes('محاسب') || normSubject.includes('اقتصاد') || normSubject.includes('قانون') || normSubject.includes('gest') || normSubject.includes('acc')) {
    if (level === '1AS') return 2;
    if (stream === 'تسيير') {
      if (normSubject.includes('محاسب')) return level === '3AS' ? 6 : 4;
      if (normSubject.includes('اقتصاد')) return 2;
      if (normSubject.includes('قانون')) return 2;
      return 4;
    }
    return 2;
  }

  // 12. Spanish, German, Italian (Third Language / اللغة الأجنبية الثالثة)
  if (normSubject.includes('إسبان') || normSubject.includes('ألمان') || normSubject.includes('إيطال') || normSubject.includes('span') || normSubject.includes('germ') || normSubject.includes('ital')) {
    if (level === '1AS') return 2;
    return stream === 'لغات' ? 4 : 2;
  }

  // 13. Informatics / الإعلام الآلي
  if (normSubject.includes('إعلام') || normSubject.includes('آلي') || normSubject.includes('info')) {
    return 2;
  }

  // 14. Physical Education / التربية البدنية والرياضية
  if (normSubject.includes('بدن') || normSubject.includes('رياضي') || normSubject.includes('eps')) {
    return 2;
  }

  // 15. Arts / الفنون
  if (normSubject.includes('فن') || normSubject.includes('رسم') || normSubject.includes('موسيق') || normSubject.includes('art')) {
    return 2;
  }

  // General default fallbacks if subject doesn't match above categories
  if (level === '1AS') {
    return stream === 'آداب' ? 3 : 4;
  } else {
    return stream === 'علوم' || stream === 'رياضيات' || stream === 'تقني رياضى' ? 4 : 3;
  }
}

export default function App() {
  // App primary state
  const [subjectName, setSubjectName] = useState<string>('الرياضيات');
  const [coefficient, setCoefficient] = useState<number>(5);
  const [allowedDiff, setAllowedDiff] = useState<number>(2);
  const [teachers, setTeachers] = useState<Teacher[]>(DEFAULT_TEMPLATES.mathematics.teachers);
  const [sections, setSections] = useState<Section[]>(DEFAULT_TEMPLATES.mathematics.sections);
  
  // Max sections limit options (Unified vs Custom)
  const [maxSectionsMode, setMaxSectionsMode] = useState<'unified' | 'custom'>('custom');
  const [globalMaxSections, setGlobalMaxSections] = useState<number>(5);
  
  
  // Solved Proposals State
  const [proposals, setProposals] = useState<Proposal[]>([]);
  const [selectedProposalId, setSelectedProposalId] = useState<string>('');
  
  // Database local cache and archive states
  const [savedProjectsList, setSavedProjectsList] = useState<any[]>([]);
  const [snapshotName, setSnapshotName] = useState<string>('');
  const isInitialized = useRef<boolean>(false);
  
  // Excel Integration Specific States
  const [uploadedFile, setUploadedFile] = useState<File | null>(null);
  const [isExcelLoading, setIsExcelLoading] = useState<boolean>(false);
  const [isExportingExcel, setIsExportingExcel] = useState<boolean>(false);
  const [excelAuditReport, setExcelAuditReport] = useState<any | null>(null);
  const [showAuditJson, setShowAuditJson] = useState<boolean>(false);

  // Recovery Mode offsets
  const [showRecoveryPanel, setShowRecoveryPanel] = useState<boolean>(false);
  const [customTeachersRow, setCustomTeachersRow] = useState<string>('');
  const [customClassesCol, setCustomClassesCol] = useState<string>('');
  const [customHoursCol, setCustomHoursCol] = useState<string>('');
  const [customSheetName, setCustomSheetName] = useState<string>('');

  // Diagnostic Logs
  const [diagnosticLogs, setDiagnosticLogs] = useState<string[]>([]);
  const [activeMenuTab, setActiveMenuTab] = useState<'recovery' | 'logs'>('logs');
  
  // Preview and Print Modal States
  const [showPreviewModal, setShowPreviewModal] = useState<boolean>(false);
  const [selectedPreviewTeacherId, setSelectedPreviewTeacherId] = useState<string>('all');
  
  // Form add states
  const [newTeacherName, setNewTeacherName] = useState<string>('');
  const [newTeacherConstraint, setNewTeacherConstraint] = useState<ConstraintType>('none');
  const [newTeacherMaxSections, setNewTeacherMaxSections] = useState<number>(5);
  const [newTeacherSec1, setNewTeacherSec1] = useState<string>('');
  const [newTeacherSec2, setNewTeacherSec2] = useState<string>('');
  const [newTeacherCustomSections, setNewTeacherCustomSections] = useState<string[]>([]);

  const [newSectionName, setNewSectionName] = useState<string>('');
  const [newSectionHours, setNewSectionHours] = useState<number>(4);
  const [newSectionLevel, setNewSectionLevel] = useState<'1AS' | '2AS' | '3AS'>('1AS');
  const [newSectionStream, setNewSectionStream] = useState<Section['stream']>('علوم');
  const [newSectionCount, setNewSectionCount] = useState<number>(1);

  // Automatic section name generator according to Algerian standard naming conventions
  const getGeneratedSectionNames = (level: '1AS' | '2AS' | '3AS', stream: Section['stream'], count: number): string[] => {
    const names: string[] = [];
    for (let i = 1; i <= count; i++) {
      if (level === '1AS') {
        if (stream === 'علوم') {
          names.push(`1 ج م ع ت ${i}`);
        } else {
          names.push(`1 ج م آداب ${i}`);
        }
      } else if (level === '2AS') {
        if (stream === 'علوم') {
          names.push(`2 ع تجريبية ${i}`);
        } else if (stream === 'آداب') {
          names.push(`2 آداب وفلسفة ${i}`);
        } else if (stream === 'تقني رياضى') {
          names.push(`2 تقني رياضي ${i}`);
        } else if (stream === 'تسيير') {
          names.push(`2 تسيير واقتصاد ${i}`);
        } else if (stream === 'لغات') {
          names.push(`2 لغات أجنبية ${i}`);
        } else {
          names.push(`2 رياضيات ${i}`);
        }
      } else if (level === '3AS') {
        if (stream === 'علوم') {
          names.push(`3 ع تجريبية ${i}`);
        } else if (stream === 'آداب') {
          names.push(`3 آداب وفلسفة ${i}`);
        } else if (stream === 'تقني رياضى') {
          names.push(`3 تقني رياضي ${i}`);
        } else if (stream === 'تسيير') {
          names.push(`3 تسيير واقتصاد ${i}`);
        } else if (stream === 'لغات') {
          names.push(`3 لغات أجنبية ${i}`);
        } else {
          names.push(`3 رياضيات ${i}`);
        }
      }
    }
    return names;
  };

  // Interactive Toast Notification
  const [toast, setToast] = useState<{ message: string; type: 'success' | 'info' | 'warning' | 'error' } | null>(null);
  const toastTimeoutRef = useRef<NodeJS.Timeout | null>(null);

  // Logo loading states
  const [logoError, setLogoError] = useState<boolean>(false);
  const [isCopied, setIsCopied] = useState<boolean>(false);

  // Auto trigger calculation upon loading or settings changes
  const loadSavedProjectsList = async () => {
    try {
      const list = await getLocalProjectsList();
      setSavedProjectsList(list.filter((item: any) => item.id !== 'default_project'));
    } catch (err) {
      console.warn('Error loading archived index list:', err);
    }
  };

  useEffect(() => {
    const initializeFromDB = async () => {
      try {
        const savedSettings = await loadAppSettings();
        if (savedSettings) {
          setAllowedDiff(savedSettings.allowedDiff);
          setGlobalMaxSections(savedSettings.globalMaxSections);
          setMaxSectionsMode(savedSettings.maxSectionsMode);
        }

        const defaultProject = await loadProjectFromLocal('default_project');
        if (defaultProject) {
          setSubjectName(defaultProject.subjectName);
          setCoefficient(defaultProject.coefficient);
          setTeachers(defaultProject.teachers);
          setSections(defaultProject.sections);
          setProposals(defaultProject.proposals);
          setSelectedProposalId(defaultProject.selectedProposalId);
          if (defaultProject.excelFileName && defaultProject.excelFileBlob) {
            const file = new File([defaultProject.excelFileBlob], defaultProject.excelFileName, {
              type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
            });
            setUploadedFile(file);
          }
          triggerToast('تمت استعادة حالة العمل الأخيرة تلقائياً من الذاكرة المحلية المستقرة 🗄️', 'success');
        } else {
          handleRunSolver(false);
        }
      } catch (err) {
        console.warn('DB initialization issue:', err);
      } finally {
        isInitialized.current = true;
        loadSavedProjectsList();
      }
    };
    initializeFromDB();
  }, []);

   useEffect(() => {
    if (isInitialized.current) {
      handleRunSolver(false);
    }
  }, [maxSectionsMode, globalMaxSections, allowedDiff]);

  // Auto-set stream and weekly hours of section when Level, Stream, or Subject changes
  useEffect(() => {
    // 1. Double check level and adjust Stream automatically as needed
    let finalStream = newSectionStream;
    if (newSectionLevel === '1AS') {
      if (newSectionStream !== 'علوم' && newSectionStream !== 'آداب') {
        finalStream = 'علوم';
        setNewSectionStream('علوم');
      }
    } else {
      if (newSectionStream === 'عام') {
        finalStream = 'علوم';
        setNewSectionStream('علوم');
      }
    }

    // 2. Fetch standard estimated hours of the active subject
    const calculatedHours = getAutoFilledHours(newSectionLevel, finalStream, subjectName);
    setNewSectionHours(calculatedHours);
  }, [newSectionLevel, newSectionStream, subjectName]);

  // Auto-Save Effect
  useEffect(() => {
    if (!isInitialized.current) return;
    
    const saveTimer = setTimeout(async () => {
      try {
        await saveAppSettings({
          allowedDiff,
          globalMaxSections,
          maxSectionsMode,
        });

        await saveProjectToLocal({
          id: 'default_project',
          name: 'المشروع الحالي',
          subjectName,
          coefficient,
          teachers,
          sections,
          proposals,
          selectedProposalId,
          excelFileBlob: uploadedFile || undefined,
          excelFileName: uploadedFile?.name,
          lastUpdated: new Date().toISOString(),
        });
      } catch (err) {
        console.warn('Auto-save issue:', err);
      }
    }, 1200);

    return () => clearTimeout(saveTimer);
  }, [subjectName, coefficient, teachers, sections, proposals, selectedProposalId, uploadedFile, allowedDiff, globalMaxSections, maxSectionsMode]);

  // Save Manual Archival Snapshot
  const handleSaveSnapshot = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!snapshotName.trim()) {
      triggerToast('يرجى كتابة اسم مناسب للأرشفة لحفظ نسخة من إسنادات هذه المادة أولاً!', 'warning');
      return;
    }

    try {
      const snapId = `snapshot_${Date.now()}`;
      await saveProjectToLocal({
        id: snapId,
        name: snapshotName.trim(),
        subjectName,
        coefficient,
        teachers,
        sections,
        proposals,
        selectedProposalId,
        excelFileBlob: uploadedFile || undefined,
        excelFileName: uploadedFile?.name,
        lastUpdated: new Date().toISOString(),
      });

      setSnapshotName('');
      triggerToast(`تمت أرشفة وتثبيت النسخة الاحتياطية (${snapshotName.trim()}) في دفتر المشاريع بنجاح!`, 'success');
      loadSavedProjectsList();
    } catch (err) {
      triggerToast('فشل في حفظ نسخة المشروع بالأرشيف المحلي.', 'error');
    }
  };

  // Load saved project
  const handleLoadProject = async (id: string, name: string) => {
    try {
      const proj = await loadProjectFromLocal(id);
      if (proj) {
        setSubjectName(proj.subjectName);
        setCoefficient(proj.coefficient);
        setTeachers(proj.teachers);
        setSections(proj.sections);
        setProposals(proj.proposals);
        setSelectedProposalId(proj.selectedProposalId);
        if (proj.excelFileName && proj.excelFileBlob) {
          const file = new File([proj.excelFileBlob], proj.excelFileName, {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
          });
          setUploadedFile(file);
        } else {
          setUploadedFile(null);
        }
        triggerToast(`تم تحميل وتفعيل المشروع من الأرشيف: (${name}) 📂`, 'success');
      }
    } catch (err) {
      triggerToast('تعذر استرداد ملف هذا المشروع المحدد من الذاكرة المحلية.', 'error');
    }
  };

  // Delete project from local archive database
  const handleDeleteArchivedProject = async (id: string, name: string) => {
    if (!window.confirm(`هل أنت متأكد من حذف نسخة المشروع المؤرشفة (${name}) نهائياً من الذاكرة؟`)) {
      return;
    }
    try {
      await deleteLocalProject(id);
      triggerToast(`تم حذف نسخة المشروع (${name}) نهائياً من قاعدة البيانات.`, 'info');
      loadSavedProjectsList();
    } catch (err) {
      triggerToast('حدث خطأ أثناء محاولة مسح ملف الأرشيف.', 'error');
    }
  };

  const triggerToast = (message: string, type: 'success' | 'info' | 'warning' | 'error' = 'success') => {
    if (toastTimeoutRef.current) {
      clearTimeout(toastTimeoutRef.current);
    }
    setToast({ message, type });
    toastTimeoutRef.current = setTimeout(() => {
      setToast(null);
    }, 4000);
  };

  // Excel File Upload & Process Heuristics
  const handleExcelUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      setIsExcelLoading(true);
      triggerToast('جاري قراءة وتحليل ملف Excel المستورد...', 'info');

      // Check for zero overrides on first load
      const { teachers: extTeachers, sections: extSections, materialName, auditReport, logs: parsedLogs } = await parseExcelFile(file);
      
      if (parsedLogs) {
        setDiagnosticLogs(parsedLogs);
      }

      if (extTeachers.length === 0 || extSections.length === 0) {
        throw new Error('لم نعثر على أساتذة أو أفواج تربوية كافية في ورقات الملف. يرجى التأكد من التسميات.');
      }

      setUploadedFile(file);
      setTeachers(extTeachers);
      setSections(extSections);
      if (materialName) {
        setSubjectName(materialName);
      }

      if (auditReport) {
        setExcelAuditReport(auditReport);
        
        // Print beautiful logs to Console directly
        console.group('%c📊 تقرير دقة التحليل والمطابقة لملف Excel %c(Custom Intelligent Parser)', 
          'color: #059669; font-size: 14px; font-weight: bold; background-color: #f0fdf4; padding: 4px 8px; border-radius: 4px;', 
          'color: #6b7280; font-size: 11px; font-style: italic;'
        );
        console.log('%cاسم المادة المكتشفة:%c ' + auditReport.detectedSubject, 'font-weight: bold; color: #1e293b;', 'color: #0284c7; font-weight: bold; font-size: 12px;');
        console.log('%cاسم ورقة العمل:%c ' + auditReport.sheetName, 'font-weight: bold; color: #1e293b;', 'color: #4f46e5; font-size: 12px;');
        console.log('%cصفوف الأساتذة المكتشفة: %cالصف ' + auditReport.teachersRowIdx, 'font-weight: bold; color: #1e293b;', 'color: #d97706; font-size: 12px;');
        console.log('%cعمود الأقسام المكتشف: %cالعمود ' + auditReport.classesColLetter, 'font-weight: bold; color: #1e293b;', 'color: #d97706; font-size: 12px;');
        console.log('%cعمود الحجم الساعي المكتشف: %cالعمود ' + auditReport.hoursColLetter, 'font-weight: bold; color: #1e293b;', 'color: #d97706; font-size: 12px;');
        console.log('%cإجمالي عدد الأساتذة المكتشفين:%c ' + auditReport.teachersCount, 'font-weight: bold; color: #1e293b;', 'color: #059669; font-weight: bold; font-size: 12px;');
        console.log('%cإجمالي عدد الأقسام المكتشفة:%c ' + auditReport.classesCount, 'font-weight: bold; color: #1e293b;', 'color: #059669; font-weight: bold; font-size: 12px;');
        
        console.group('%c🎯 أول 5 خلايا إسناد تم كشفها بموقعها داخل Excel:', 'color: #4f46e5; font-weight: bold; padding-top: 4px;');
        auditReport.sampleAssignments.forEach((sa: any, idx: number) => {
          console.log(
            `%c[${idx + 1}] %cالخلية ${sa.cellRef} %c=> %cالأستاذ: %c${sa.teacherName} %c| القسم: %c${sa.className} %c| الحصة: %c${sa.val} ساعة`,
            'color: #6b7280; font-weight: bold;',
            'color: #ef4444; font-weight: bold; font-size: 11px;',
            'color: #94a3b8;',
            'color: #1e293b; font-weight: bold;',
            'color: #059669; font-weight: bold; font-size: 11px;',
            'color: #94a3b8;',
            'color: #4f46e5; font-weight: bold; font-size: 11px;',
            'color: #94a3b8;',
            'color: #d97706; font-weight: bold; font-size: 11px;'
          );
        });
        console.groupEnd();
        
        console.log('%cالـ Assignment Matrix الحقيقية الناتجة من التحليل: ', 'font-weight: bold; color: #1e293b;', {
          subject: auditReport.detectedSubject,
          teachersRowLetterOrIdx: auditReport.teachersRowIdx,
          classesColumnLetter: auditReport.classesColLetter,
          hoursColumnLetter: auditReport.hoursColLetter,
          teachers: extTeachers.map(t => t.name),
          classes: extSections.map(s => ({ name: s.name, hours: s.hours })),
          preAssignments: auditReport.sampleAssignments
        });
        console.groupEnd();
      }

      // Automatically solve
      const processed = maxSectionsMode === 'unified'
        ? extTeachers.map(t => ({ ...t, maxSections: globalMaxSections }))
        : extTeachers;

      const solutions = solveAssignments(processed, extSections, allowedDiff, 10, materialName || subjectName);
      setProposals(solutions);
      
      if (solutions.length > 0) {
        setSelectedProposalId(solutions[0].id);
        triggerToast(`تم استيراد ${extTeachers.length} أساتذة و ${extSections.length} أفواج تربوية بنجاح، وتوليد ${solutions.length} مقترحات متزنة!`, 'success');
      } else {
        setSelectedProposalId('');
        triggerToast(`تم استيراد الملف بنجاح، ولكن تعذر توليد اقتراحات متزنة لعدم التوافق مع معايير القيود الساعية.`, 'warning');
      }
    } catch (err: any) {
      triggerToast(err.message || 'فشلت عملية تحليل ملف Excel وتوزيع البيانات.', 'error');
    } finally {
      setIsExcelLoading(false);
    }
  };

  const reParseExcelWithOverrides = async () => {
    if (!uploadedFile) {
      triggerToast('يرجى رفع ملف إكسل أولاً لتشغيل وضع الاستدراك يدوياً.', 'warning');
      return;
    }
    try {
      setIsExcelLoading(true);
      triggerToast('جاري إعادة تحليل وقراءة الخلايا بالإحداثيات المدخلة...', 'info');

      const colLetterToIdx = (letter: string): number | undefined => {
        if (!letter) return undefined;
        let clean = letter.trim().toUpperCase();
        if (/^\d+$/.test(clean)) return parseInt(clean, 10);
        let idx = 0;
        for (let i = 0; i < clean.length; i++) {
          idx = idx * 26 + (clean.charCodeAt(i) - 64);
        }
        return idx > 0 ? idx : undefined;
      };

      const overrides = {
        teachersRowIdx: customTeachersRow ? parseInt(customTeachersRow, 10) : undefined,
        classesColIdx: customClassesCol ? colLetterToIdx(customClassesCol) : undefined,
        hoursColIdx: customHoursCol ? colLetterToIdx(customHoursCol) : undefined,
        sheetName: customSheetName ? customSheetName.trim() : undefined
      };

      const { teachers: extTeachers, sections: extSections, materialName, auditReport, logs: parsedLogs } = await parseExcelFile(uploadedFile, overrides);
      
      if (parsedLogs) {
        setDiagnosticLogs(parsedLogs);
      }

      if (extTeachers.length === 0 || extSections.length === 0) {
        throw new Error('لم نعثر على أي جدول إسناد في المواقع المخصصة المحددة.');
      }

      setTeachers(extTeachers);
      setSections(extSections);
      if (materialName) {
        setSubjectName(materialName);
      }
      if (auditReport) {
        setExcelAuditReport(auditReport);
      }

      // Automatically solve
      const processed = maxSectionsMode === 'unified'
        ? extTeachers.map(t => ({ ...t, maxSections: globalMaxSections }))
        : extTeachers;

      const solutions = solveAssignments(processed, extSections, allowedDiff, 10, materialName || subjectName);
      setProposals(solutions);
      
      if (solutions.length > 0) {
        setSelectedProposalId(solutions[0].id);
        triggerToast(`تم إعادة الكشف والتحليل بنجاح وتوليد ${solutions.length} حلول موازنة!`, 'success');
      } else {
        setSelectedProposalId('');
        triggerToast(`اكتملت إعادة القراءة بنجاح، لكن تعذر تكوين الإسناد الساعي بموجب القيود الحالية.`, 'warning');
      }

    } catch (err: any) {
      triggerToast(err.message || 'فشلت معالجة الاسترداد اليدوي.', 'error');
    } finally {
      setIsExcelLoading(false);
    }
  };

  // Export Chosen Assignment Back Into Excel
  const handleExportExcel = async () => {
    if (!uploadedFile) {
      triggerToast('تنبيه: يجب رفع ملف Excel الأصلي أولاً لتحديثه وتعبئته بالحل المعتمد ومحضر النتيجة!', 'warning');
      return;
    }
    const currentProposal = proposals.find(p => p.id === selectedProposalId);
    if (!currentProposal) {
      triggerToast('يرجى تحديد أو اختيار المقترح المعتمد للإسناد أولاً!', 'error');
      return;
    }

    try {
      setIsExportingExcel(true);
      triggerToast('جاري ردم وتولئة النتائج المعتمدة داخل ملف Excel الأصلي للتنزيل...', 'info');

      const colLetterToIdx = (letter: string): number | undefined => {
        if (!letter) return undefined;
        let clean = letter.trim().toUpperCase();
        if (/^\d+$/.test(clean)) return parseInt(clean, 10);
        let idx = 0;
        for (let i = 0; i < clean.length; i++) {
          idx = idx * 26 + (clean.charCodeAt(i) - 64);
        }
        return idx > 0 ? idx : undefined;
      };

      const overrides = {
        teachersRowIdx: customTeachersRow ? parseInt(customTeachersRow, 10) : undefined,
        classesColIdx: customClassesCol ? colLetterToIdx(customClassesCol) : undefined,
        hoursColIdx: customHoursCol ? colLetterToIdx(customHoursCol) : undefined,
        sheetName: customSheetName ? customSheetName.trim() : undefined
      };

      const updatedBlob = await writeProposalToExcel(uploadedFile, currentProposal, subjectName, overrides);
      const url = URL.createObjectURL(updatedBlob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `تقرير_الإسناد_المؤسساتي_${subjectName}_2026.xlsx`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);

      triggerToast('تم ردم وتحديث النتائج بنجاح! جاهز تماماً للطباعة والربط الإداري.', 'success');
    } catch (err) {
      triggerToast('فشل في تصدير وتعديل الملف النهائي.', 'error');
    } finally {
      setIsExportingExcel(false);
    }
  };

  // Pre-built templates loader logic
  const handleLoadTemplate = (templateKey: 'mathematics' | 'physics' | 'life_sciences' | 'arabic') => {
    const template = DEFAULT_TEMPLATES[templateKey];
    if (template) {
      setSubjectName(template.name);
      setCoefficient(template.coefficient);
      setTeachers(template.teachers);
      setSections(template.sections);
      setMaxSectionsMode('custom');
      
      // Auto solve with loaded templates
      const solutions = solveAssignments(template.teachers, template.sections, allowedDiff, 10, template.name);
      setProposals(solutions);
      if (solutions.length > 0) {
        setSelectedProposalId(solutions[0].id);
        triggerToast(`تم تحميل نموذج مادة ${template.name} وتوليد 10 مقترحات متزنة!`, 'success');
      } else {
        setSelectedProposalId('');
        triggerToast('تعذر إيجاد حلول ملائمة للنموذج الحالي تلقائياً. يرجى مراجعة القيود.', 'warning');
      }
    }
  };

  // Solver Runner
  const handleRunSolver = (showFeedback = true) => {
    if (teachers.length === 0) {
      triggerToast('تنبيه: يجب إضافة أستاذ واحد على الأقل قبل عملية الحساب!', 'error');
      return;
    }
    if (sections.length === 0) {
      triggerToast('تنبيه: يجب إضافة قسم أو فوج تربوي واحد على الأقل للحساب!', 'error');
      return;
    }

    try {
      const startTime = performance.now();
      const processedTeachers = maxSectionsMode === 'unified'
        ? teachers.map(t => ({ ...t, maxSections: globalMaxSections }))
        : teachers;
      const solutions = solveAssignments(processedTeachers, sections, allowedDiff, 10, subjectName);
      const endTime = performance.now();
      const loadTime = ((endTime - startTime) / 1000).toFixed(3);

      setProposals(solutions);
      if (solutions.length > 0) {
        setSelectedProposalId(solutions[0].id);
        if (showFeedback) {
          triggerToast(
            `تم توليد ${solutions.length} مقترحات معالجة ذكية بنجاح في غضون ${loadTime} ثانية!`, 
            'success'
          );
        }
      } else {
        setSelectedProposalId('');
        if (showFeedback) {
          triggerToast('لم نعثر على حلول مطابقة تماماً لشروطك الصارمة. حاول زيادة الفارق الساعي المقبول.', 'warning');
        }
      }
    } catch (e) {
      triggerToast('حدث خطأ غير متوقع أثناء معالجة الخوارزمية الجينية الجشعة.', 'error');
    }
  };

  // Teacher CRUD
  const handleAddTeacher = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newTeacherName.trim()) {
      triggerToast('يرجى كتابة اسم الأستاذ أولاً', 'error');
      return;
    }
    if (teachers.some(t => t.name.trim() === newTeacherName.trim())) {
      triggerToast('اسم الأستاذ متواجد بالفعل في القائمة!', 'warning');
      return;
    }

    let customSections: string[] | undefined = undefined;
    if (newTeacherConstraint === 'custom_two_sections') {
      if (newTeacherCustomSections.length === 0) {
        triggerToast('يرجى تحديد فوج واحد على الأقل للقيد المخصص للأستاذ أولاً', 'error');
        return;
      }
      customSections = [...newTeacherCustomSections];
    }

    const newTeacher: Teacher = {
      id: `teacher_${Date.now()}`,
      name: newTeacherName.trim(),
      constraint: newTeacherConstraint,
      maxSections: newTeacherMaxSections,
      customSections
    };

    setTeachers([...teachers, newTeacher]);
    setNewTeacherName('');
    setNewTeacherConstraint('none');
    setNewTeacherMaxSections(5);
    setNewTeacherSec1('');
    setNewTeacherSec2('');
    setNewTeacherCustomSections([]);
    triggerToast(`تمت إضافة الأستاذ (${newTeacher.name}) بنجاح`, 'success');
  };

  const handleDeleteTeacher = (id: string, name: string) => {
    const filtered = teachers.filter(t => t.id !== id);
    setTeachers(filtered);
    triggerToast(`تم حذف الأستاذ (${name}) من الجدول الكلي`, 'info');
  };

  const handleUpdateTeacherConstraint = (id: string, newConstraint: ConstraintType) => {
    setTeachers(teachers.map(t => {
      if (t.id === id) {
        const customUnits = newConstraint === 'custom_two_sections' ? (t.customSections || []) : t.customSections;
        return { ...t, constraint: newConstraint, customSections: customUnits };
      }
      return t;
    }));
    triggerToast('تم تحديث القيد البيداغوجي للأستاذ', 'info');
  };

  const handleAddTeacherCustomSection = (teacherId: string, sectionId: string) => {
    if (!sectionId) return;
    setTeachers(teachers.map(t => {
      if (t.id === teacherId) {
        const current = t.customSections ? [...t.customSections] : [];
        if (current.includes(sectionId)) return t; // prevent duplicate
        return { ...t, customSections: [...current, sectionId] };
      }
      return t;
    }));
  };

  const handleRemoveTeacherCustomSection = (teacherId: string, sectionId: string) => {
    setTeachers(teachers.map(t => {
      if (t.id === teacherId) {
        const current = t.customSections ? [...t.customSections] : [];
        return { ...t, customSections: current.filter(id => id !== sectionId) };
      }
      return t;
    }));
  };

  const handleUpdateTeacherMaxSections = (id: string, maxSec: number) => {
    setTeachers(teachers.map(t => t.id === id ? { ...t, maxSections: maxSec } : t));
  };

  // Section CRUD
  const handleAddSection = (e: React.FormEvent) => {
    e.preventDefault();
    if (newSectionCount < 1) {
      triggerToast('يرجى تحديد عدد أقسام صحيح (1 على الأقل)', 'error');
      return;
    }

    const generatedNames = getGeneratedSectionNames(newSectionLevel, newSectionStream, newSectionCount);
    
    // Check if any of these already exist
    const duplicates = generatedNames.filter(name => 
      sections.some(s => s.name.trim() === name.trim())
    );

    if (duplicates.length > 0) {
      triggerToast(`هناك أقسام متواجدة بالفعل بنفس التسمية في القائمة: ${duplicates.join('، ')}`, 'warning');
      return;
    }

    const newSecs: Section[] = generatedNames.map((name, idx) => ({
      id: `section_${Date.now()}_${idx}`,
      name: name,
      hours: Number(newSectionHours),
      level: newSectionLevel,
      stream: newSectionStream
    }));

    setSections([...sections, ...newSecs]);
    triggerToast(`تمت إضافة ${newSecs.length} فروع تربوية آلياً بنصاب ${newSectionHours} ساعات للفوج الواحد`, 'success');
  };

  const handleDeleteSection = (id: string, name: string) => {
    const filtered = sections.filter(s => s.id !== id);
    setSections(filtered);
    triggerToast(`تم حذف الفوج (${name})`, 'info');
  };

  // Copy Markdown to Clipboard
  const handleCopyMarkdown = () => {
    const currentProposal = proposals.find(p => p.id === selectedProposalId);
    if (!currentProposal) {
      triggerToast('لا يوجد مقترح نشط لنسخه', 'error');
      return;
    }

    let md = `# تقرير إسناد الأفواج التربوية - ثانوية محمد بوضياف\n`;
    md += `## المادة: ${subjectName}\n`;
    md += `### ${currentProposal.name} - تقييم الجودة: (${currentProposal.stats.score}/100 - ${currentProposal.stats.rating})\n`;
    md += `*إعداد الأستاذ يوسف*\n\n`;
    
    md += `| الأستاذ المدرس | الأفواج المسندة | عدد الأفواج | الحجم الساعي الإجمالي |\n`;
    md += `| :--- | :--- | :---: | :---: |\n`;
    
    currentProposal.assignments.forEach(a => {
      const sectionNames = a.sections.map(s => `${s.name} (${s.hours}س)`).join(' ، ');
      md += `| ${a.teacherName} | ${sectionNames || 'لا يوجد'} | ${a.sections.length} | ${a.totalHours} ساعة |\n`;
    });

    md += `\n\n### إحصائيات التوزيع العامة:\n`;
    md += `- الحجم الساعي الكلي للمؤسسة: ${currentProposal.stats.totalHours} ساعة\n`;
    md += `- الحجم الساعي الأقصى: ${currentProposal.stats.maxHours} ساعة\n`;
    md += `- الحجم الساعي الأدنى: ${currentProposal.stats.minHours} ساعة\n`;
    md += `- الفارق الفعلي: ${currentProposal.stats.diffHours} ساعة\n`;
    md += `- معيار التوازن المستهدف: ${allowedDiff} ساعة\n\n`;
    
    md += `---\n*تم التوليد آلياً بواسطة المنصة الذكية للإسناد التربوي - ثانوية محمد بوضياف*`;

    navigator.clipboard.writeText(md).then(() => {
      setIsCopied(true);
      triggerToast('تم نسخ التقرير كصيغة Markdown جاهزة للصق في مستندات Word بنجاح!', 'success');
      setTimeout(() => setIsCopied(false), 3000);
    });
  };

  // Handle printing
  const handlePrint = () => {
    window.print();
  };

  // Stats calculation
  const totalClassesCount = sections.length;
  const totalHoursSum = sections.reduce((sum, s) => sum + s.hours, 0);
  const averageTeacherHours = teachers.length > 0 ? (totalHoursSum / teachers.length).toFixed(1) : '0';

  const selectedProposal = proposals.find(p => p.id === selectedProposalId);

  // Pre-calculated stream and hour tag styles
  const getStreamColor = (stream: Section['stream']) => {
    switch (stream) {
      case 'علوم': return 'bg-emerald-50 text-emerald-800 border-emerald-200';
      case 'آداب': return 'bg-sky-50 text-sky-800 border-sky-200';
      case 'تقني رياضى': return 'bg-amber-50 text-amber-800 border-amber-200';
      case 'تسيير': return 'bg-purple-50 text-purple-800 border-purple-200';
      case 'لغات': return 'bg-indigo-50 text-indigo-800 border-indigo-200';
      case 'رياضيات': return 'bg-rose-50 text-rose-800 border-rose-200';
      default: return 'bg-slate-100 text-slate-700 border-slate-200';
    }
  };

  const getConstraintLabel = (c: ConstraintType) => {
    switch (c) {
      case 'no_bac': return 'ممنوع من البكالوريا';
      case 'must_bac_sci': return 'إلزام بتدريس البكالوريا العلمية';
      case 'must_tech_or_heavy': return 'الزام بالتقني والأقسام الثقيلة';
      case 'must_bac_mgt': return 'بكالوريا تسيير';
      case 'custom_two_sections': return 'تحديد أفواج معينة';
      default: return 'بدون قيود خاصة';
    }
  };

  const getConstraintBadgeStyle = (c: ConstraintType) => {
    switch (c) {
      case 'no_bac': return 'bg-rose-50 text-rose-700 border-rose-200/80';
      case 'must_bac_sci': return 'bg-cyan-50 text-cyan-700 border-cyan-200/80';
      case 'must_tech_or_heavy': return 'bg-amber-50 text-amber-700 border-amber-200/80';
      case 'must_bac_mgt': return 'bg-purple-50 text-purple-700 border-purple-200/80';
      case 'custom_two_sections': return 'bg-indigo-50 text-indigo-700 border-indigo-200/80';
      default: return 'bg-slate-100 text-slate-600 border-slate-200';
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-800 flex flex-col font-sans select-none overflow-x-hidden antialiased scrollbar-custom selection:bg-indigo-500 selection:text-white">
      
      {/* Dynamic Toast System */}
      {toast && (
        <div 
          onClick={() => setToast(null)}
          className={`fixed top-6 right-6 left-6 md:left-auto md:w-96 z-50 p-4 rounded-xl border shadow-xl backdrop-blur-md flex items-start gap-3 transition-all duration-300 cursor-pointer animate-in fade-in slide-in-from-top-4 ${
            toast.type === 'success' ? 'bg-emerald-50 border-emerald-200 text-emerald-900 shadow-emerald-100/50' :
            toast.type === 'warning' ? 'bg-amber-50 border-amber-200 text-amber-900 shadow-amber-100/50' :
            toast.type === 'error' ? 'bg-rose-50 border-rose-200 text-rose-900 shadow-rose-100/50' :
            'bg-white border-slate-200 text-slate-800 shadow-slate-100/50'
          }`}
        >
          <div className="mt-0.5">
            {toast.type === 'success' && <CheckCircle2 className="h-5 w-5 text-emerald-600" />}
            {toast.type === 'warning' && <AlertCircle className="h-5 w-5 text-amber-600" />}
            {toast.type === 'error' && <X className="h-5 w-5 text-rose-600" />}
            {toast.type === 'info' && <BookOpen className="h-5 w-5 text-indigo-600" />}
          </div>
          <div className="flex-1 text-sm font-semibold leading-relaxed">
            {toast.message}
          </div>
          <button className="text-slate-400 hover:text-slate-600 shrink-0">
            <X className="h-4 w-4" />
          </button>
        </div>
      )}

      {/* ADMIN PRINT COVER & PAGE HEADER (visible in printing only) */}
      <div className="hidden print:block w-full text-zinc-950 text-right font-sans">
        <div className="border-b-2 border-slate-800 pb-5 mb-8 flex items-center justify-between">
          <div className="text-right">
            <p className="text-sm font-bold text-slate-800">الجمهورية الجزائرية الديمقراطية الشعبية</p>
            <p className="text-sm font-bold text-slate-800">وزارة التربية الوطنية</p>
            <p className="text-md font-extrabold text-slate-900 mt-1">مديرية التربية لولاية الجزائر - غرب</p>
            <p className="text-lg font-black text-slate-900">ثانوية محمد بوضياف</p>
          </div>
          <div className="flex flex-col items-center">
            {!logoError ? (
              <img 
                src="شفافة ثانوية محمد بوضياف (1).png" 
                alt="شعار ثانوية محمد بوضياف" 
                className="h-20 w-20 object-contain"
                referrerPolicy="no-referrer"
                onError={() => setLogoError(true)}
              />
            ) : (
              <div className="h-16 w-16 bg-zinc-200 border-2 border-zinc-900 rounded-full flex items-center justify-center text-zinc-800 text-3xl font-extrabold">
                🎓
              </div>
            )}
            <p className="text-[10px] font-medium text-zinc-500 mt-1">تأسست لخدمة التميز التربوي</p>
          </div>
        </div>

        <div className="text-center my-6">
          <h1 className="text-2xl font-black underline tracking-wide text-zinc-900">
            جدول إسناد الأقسام والأنصبة الساعية الرسمية
          </h1>
          <p className="text-sm text-zinc-700 mt-1 font-bold">
            المادة: <span className="text-black font-extrabold">{subjectName}</span> | السنة الدراسية: 2026/2027
          </p>
          <p className="text-[11px] text-zinc-505 italic mt-1">وثيقة إدارية رسمية موجهة لمفتشي التربية الوطنية والأقسام المعنية لمراجعة ومصادقة التوزيع التربوي للأساتذة</p>
        </div>
      </div>

      {/* STICKY TOP HUD & PRESETS HEADER (Hidden in print) */}
      <header className="no-print sticky top-0 z-40 bg-[#7a0f10]/95 backdrop-blur-xl border-b border-red-900/40 px-4 py-3.5 sm:px-6 shadow-md shadow-red-950/20">
        <div className="max-w-7xl mx-auto flex flex-col md:flex-row items-center justify-between gap-4">
          
          {/* Logo & School Title */}
          <div className="flex items-center gap-4 text-right">
            {!logoError ? (
              <img 
                src="شفافة ثانوية محمد بوضياف (1).png" 
                alt="شعار ثانوية محمد بوضياف" 
                className="h-24 w-24 object-contain hover:scale-110 transition-transform duration-300 cursor-pointer p-1.5 bg-white rounded-2xl shadow-md border border-slate-200"
                referrerPolicy="no-referrer"
                onError={() => setLogoError(true)}
              />
            ) : (
              <div className="h-20 w-20 bg-gradient-to-br from-amber-500 to-red-650 rounded-full flex items-center justify-center text-white text-3xl font-bold shadow-md shadow-red-900/10 animate-pulse">
                🎓
              </div>
            )}
            <div>
              <div className="flex items-center gap-2">
                <span className="text-[10px] bg-red-900/60 text-rose-100 border border-red-700/60 px-2 py-0.5 rounded-full font-bold">ثانوية محمد بوضياف</span>
                <span className="text-[10px] bg-white/10 text-red-200 px-2 py-0.5 rounded-full border border-white/15">إصدار ذكي مستقر</span>
              </div>
              <h1 className="text-xl sm:text-2xl font-black text-white tracking-tight mt-0.5">
                المنصة الذكية للإسناد التربوي
              </h1>
              <p className="text-xs text-red-200 mt-0.5 font-medium">
                تصميم وإصدار إداري متطور • <span className="bg-amber-400 text-red-950 px-2 py-0.5 rounded font-black text-[11px] shadow-sm">إعداد الأستاذ يوسف</span>
              </p>
            </div>
          </div>

          {/* Interactive Default Templates Fast Loader */}
          <div className="w-full md:w-auto text-right">
            <span className="text-xs font-bold text-red-100 block mb-1.5 md:text-left">تحميل سريع لقوالب الأقسام الجزائرية الافتراضية المدمجة:</span>
            <div className="grid grid-cols-2 lg:flex items-center gap-2">
              <button 
                onClick={() => handleLoadTemplate('mathematics')}
                className={`py-1.5 px-3 rounded-lg text-xs font-bold border transition-all duration-200 flex items-center justify-center gap-1.5 cursor-pointer ${
                  subjectName === 'الرياضيات' 
                    ? 'bg-amber-400 border-amber-300 text-amber-950 font-black shadow-md shadow-red-950/20' 
                    : 'bg-red-900/30 border-red-800/40 text-rose-100 hover:bg-red-900/60 hover:text-white'
                }`}
              >
                <Layers className="h-3.5 w-3.5 text-center" />
                الرياضيات (7 أساتذة)
              </button>
              <button 
                onClick={() => handleLoadTemplate('physics')}
                className={`py-1.5 px-3 rounded-lg text-xs font-bold border transition-all duration-200 flex items-center justify-center gap-1.5 cursor-pointer ${
                  subjectName === 'العلوم الفيزيائية' 
                    ? 'bg-amber-400 border-amber-300 text-amber-950 font-black shadow-md shadow-red-950/20' 
                    : 'bg-red-900/30 border-red-800/40 text-rose-100 hover:bg-red-900/60 hover:text-white'
                }`}
              >
                <Sliders className="h-3.5 w-3.5 text-center" />
                الفيزياء (5 أساتذة)
              </button>
              <button 
                onClick={() => handleLoadTemplate('life_sciences')}
                className={`py-1.5 px-3 rounded-lg text-xs font-bold border transition-all duration-200 flex items-center justify-center gap-1.5 cursor-pointer ${
                  subjectName === 'علوم الطبيعة والحياة' 
                    ? 'bg-amber-400 border-amber-300 text-amber-950 font-black shadow-md shadow-red-950/20' 
                    : 'bg-red-900/30 border-red-800/40 text-rose-100 hover:bg-red-900/60 hover:text-white'
                }`}
              >
                <GraduationCap className="h-3.5 w-3.5 text-center" />
                العلوم الطبيعية (4)
              </button>
              <button 
                onClick={() => handleLoadTemplate('arabic')}
                className={`py-1.5 px-3 rounded-lg text-xs font-bold border transition-all duration-200 flex items-center justify-center gap-1.5 cursor-pointer ${
                  subjectName === 'اللغة العربية وآدابها' 
                    ? 'bg-amber-400 border-amber-350 text-amber-950 font-black shadow-md shadow-red-950/20' 
                    : 'bg-red-900/30 border-red-800/40 text-rose-100 hover:bg-red-900/60 hover:text-white'
                }`}
              >
                <BookOpen className="h-3.5 w-3.5 text-center" />
                اللغة العربية (6)
              </button>
            </div>
          </div>

        </div>
      </header>

      {/* MAIN APPLICATION VIEW GRID */}
      <main className="flex-1 w-full max-w-7xl mx-auto px-4 py-6 sm:px-6">
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
          
          {/* ========================================================= */}
          {/* RIGHT COLUMN: CONTROLS & MANAGEMENT (Slate royal configuration) */}
          {/* ========================================================= */}
          <section className="no-print lg:col-span-5 space-y-6">
            
            {/* Excel Integration Hub Card */}
            <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4">
              <div className="flex items-center justify-between border-b border-slate-100 pb-3">
                <div className="flex items-center gap-2">
                  <span className="p-1.5 bg-emerald-50 text-emerald-700 rounded-lg">
                    <FileSpreadsheet className="h-5 w-5 animate-pulse" />
                  </span>
                  <div className="text-right">
                    <h2 className="text-sm font-black text-slate-900">مركز الإسناد الذكي لملفات Excel</h2>
                    <p className="text-[10px] text-slate-500 font-medium">الربط المكتبي مع المنظومة الإدارية الوطنية</p>
                  </div>
                </div>
                <span className="text-[9px] bg-emerald-100 text-emerald-800 px-2 py-0.5 rounded-full font-bold">بإستخدام ExcelJS</span>
              </div>

              {/* Status Alert */}
              {!uploadedFile ? (
                <div className="bg-amber-50/80 border border-amber-200 text-amber-950 rounded-xl p-3 text-xs leading-relaxed text-right flex gap-2.5">
                  <AlertTriangle className="h-5 w-5 text-amber-600 shrink-0 mt-0.5" />
                  <div>
                    <span className="font-extrabold text-amber-900">تنبيه: ملف قالب الإسناد غير متصل!</span>
                    <p className="text-[10px] text-amber-800 mt-1">البيانات الحالية هي نماذج للاختبار. يرجى رفع ملف Excel الأصلي لثانوية محمد بوضياف لملء البيانات بذكاء وتفعيل تصدير الملف النهائي المحدث.</p>
                  </div>
                </div>
              ) : (
                <div className="bg-emerald-50/80 border border-emerald-200 text-emerald-950 rounded-xl p-3 text-xs leading-relaxed text-right flex gap-2.5">
                  <CheckCircle2 className="h-5 w-5 text-emerald-600 shrink-0 mt-0.5" />
                  <div>
                    <span className="font-extrabold text-emerald-900">تم اتصال ملف Excel بنجاح!</span>
                    <p className="text-[10px] text-emerald-800 mt-0.5 font-sans">
                      الملف النشط: <span className="font-bold underline text-slate-800">{uploadedFile.name}</span>
                    </p>
                    <p className="text-[9px] text-emerald-700/80 font-mono mt-0.5">الحجم: {(uploadedFile.size / 1024).toFixed(1)} KB • عدد الأساتذة: {teachers.length} • الأفواج: {sections.length}</p>
                  </div>
                </div>
              )}

              {/* Upload Drop Zone Box */}
              <div className="relative group border border-slate-200 hover:border-emerald-400 bg-slate-50 hover:bg-emerald-50/20 rounded-xl p-4 transition-all duration-200 text-center cursor-pointer">
                <input
                  type="file"
                  accept=".xlsx, .xls"
                  onChange={handleExcelUpload}
                  disabled={isExcelLoading}
                  className="absolute inset-0 w-full h-full opacity-0 cursor-pointer z-10"
                />
                
                <div className="flex flex-col items-center justify-center gap-2">
                  {isExcelLoading ? (
                    <div className="flex flex-col items-center gap-2 animate-pulse">
                      <div className="h-8 w-8 rounded-full border-2 border-emerald-500 border-t-transparent animate-spin animate-duration-1000"></div>
                      <span className="text-xs font-bold text-slate-600">جاري قراءة المعطيات من Excel...</span>
                    </div>
                  ) : (
                    <>
                      <Upload className="h-8 w-8 text-emerald-600 group-hover:scale-110 transition-transform duration-200" />
                      <div>
                        <p className="text-xs font-black text-slate-850">اسحب والُق أو انقر لرفع ملف إكسل الأصلي</p>
                        <p className="text-[10px] text-slate-400 mt-1">يدعم الاستخراج التلقائي للأساتذة، الأفواج، الساعات والقيود</p>
                      </div>
                    </>
                  )}
                </div>
              </div>

              {/* ADVANCED DEBBUGGER / RECOVERY CONTROLS PANEL */}
              <div className="border border-slate-200 rounded-xl overflow-hidden bg-slate-50">
                <button
                  type="button"
                  onClick={() => setShowRecoveryPanel(!showRecoveryPanel)}
                  className="w-full flex items-center justify-between px-4 py-3 bg-slate-100 hover:bg-slate-200/85 transition-all text-xs font-black text-slate-705 cursor-pointer"
                >
                  <div className="flex items-center gap-1.5 text-slate-700">
                    <Sliders className="h-4 w-4 text-indigo-600 shrink-0" />
                    <span>أدوات التعافي والتدقيق المتقدمة 🛠️</span>
                  </div>
                  <span className="text-slate-450 text-[10px] text-slate-500 font-extrabold">{showRecoveryPanel ? 'إغلاق ▴' : 'توسيع ومراقبة ▾'}</span>
                </button>

                {showRecoveryPanel && (
                  <div className="p-4 space-y-4 border-t border-slate-200 text-right">
                    {/* Navigation Tabs inside debugging panel */}
                    <div className="flex border-b border-slate-200 pb-2">
                      <button
                        type="button"
                        onClick={() => setActiveMenuTab('logs')}
                        className={`flex-1 text-center py-1 text-[11px] font-bold border-b-2 transition ${activeMenuTab === 'logs' ? 'text-indigo-600 border-indigo-600 font-extrabold' : 'text-slate-400 border-transparent hover:text-slate-700'}`}
                      >
                        سجل العمليات والتدقيق التلقائي (Diagnostic Logs)
                      </button>
                      <button
                        type="button"
                        onClick={() => setActiveMenuTab('recovery')}
                        className={`flex-1 text-center py-1 text-[11px] font-bold border-b-2 transition ${activeMenuTab === 'recovery' ? 'text-indigo-600 border-indigo-600 font-extrabold' : 'text-slate-400 border-transparent hover:text-slate-700'}`}
                      >
                        تعديل مواقع وأهداف الهيكل (Recovery Offsets)
                      </button>
                    </div>

                    {activeMenuTab === 'logs' && (
                      <div className="space-y-2">
                        <div className="flex justify-between items-center">
                          <span className="text-[10px] text-slate-500 font-bold">مراقبة الأحداث وتنبيهات المعالجة:</span>
                          <button
                            type="button"
                            onClick={() => setDiagnosticLogs([])}
                            className="text-[9px] text-red-500 hover:underline font-extrabold"
                          >
                            مسح السجل ×
                          </button>
                        </div>
                        <div className="bg-slate-900 border border-slate-950 text-emerald-400 font-mono text-[9px] p-3 rounded-lg overflow-y-auto max-h-48 space-y-1 text-left leading-relaxed shadow-inner">
                          {diagnosticLogs.length === 0 ? (
                            <p className="text-slate-500 text-center py-4">سجل العمليات فارغ حالياً. يرجى رفع ملف Excel لبدء التدقيق البرمجي.</p>
                          ) : (
                            diagnosticLogs.map((log, idx) => {
                              let styleClass = 'text-slate-300';
                              if (log.includes('[SUCCESS]')) styleClass = 'text-emerald-400 font-bold';
                              if (log.includes('[WARN]') || log.includes('[VALIDATION-WARN]')) styleClass = 'text-amber-400 font-bold';
                              if (log.includes('[CRITICAL-ERROR]') || log.includes('[VALIDATION-ERR]')) styleClass = 'text-rose-400 font-black';
                              if (log.includes('[INFO]')) styleClass = 'text-cyan-405';
                              return (
                                <div key={idx} className={`${styleClass} whitespace-pre-wrap shrink-0`}>
                                  {log}
                                </div>
                              );
                            })
                          )}
                        </div>
                      </div>
                    )}

                    {activeMenuTab === 'recovery' && (
                      <div className="space-y-3 text-right">
                        <p className="text-[10px] text-slate-500 leading-relaxed font-semibold">إذا كان هيكل الجدول فريداً أو تم ترحيل الصفوف في ملف الـ Excel لأي سبب، يمكنك فرض القراءة من خلايا مخصصة لتجنب فشل الكشف التلقائي:</p>
                        
                        <div className="grid grid-cols-2 gap-2 text-xs">
                          <div>
                            <label className="block text-[10px] text-slate-650 font-bold mb-1">اسم ورقة العمل يدوياً:</label>
                            <input
                              type="text"
                              placeholder="مثال: Sheet1"
                              value={customSheetName}
                              onChange={(e) => setCustomSheetName(e.target.value)}
                              className="w-full text-xs px-2.5 py-1.5 bg-white border border-slate-300 rounded-lg text-slate-800 text-left font-sans focus:outline-none focus:ring-1 focus:ring-indigo-500"
                            />
                          </div>
                          <div>
                            <label className="block text-[10px] text-slate-650 font-bold mb-1">رقم صف الأساتذة:</label>
                            <input
                              type="number"
                              placeholder="مثال: 4"
                              value={customTeachersRow}
                              onChange={(e) => setCustomTeachersRow(e.target.value)}
                              className="w-full text-xs px-2.5 py-1.5 bg-white border border-slate-300 rounded-lg text-slate-800 text-center font-mono focus:outline-none focus:ring-1 focus:ring-indigo-500"
                            />
                          </div>
                          <div>
                            <label className="block text-[10px] text-slate-650 font-bold mb-1">عمود الأقسام (حرف/رقم):</label>
                            <input
                              type="text"
                              placeholder="مثال: B أو 2"
                              value={customClassesCol}
                              onChange={(e) => setCustomClassesCol(e.target.value)}
                              className="w-full text-xs px-2.5 py-1.5 bg-white border border-slate-300 rounded-lg text-slate-00 text-center font-mono focus:outline-none focus:ring-1 focus:ring-indigo-500"
                            />
                          </div>
                          <div>
                            <label className="block text-[10px] text-slate-655 font-bold mb-1">عمود الحصص الساعية:</label>
                            <input
                              type="text"
                              placeholder="مثال: C أو 3"
                              value={customHoursCol}
                              onChange={(e) => setCustomHoursCol(e.target.value)}
                              className="w-full text-xs px-2.5 py-1.5 bg-white border border-slate-300 rounded-lg text-slate-800 text-center font-mono focus:outline-none focus:ring-1 focus:ring-indigo-500"
                            />
                          </div>
                        </div>

                        <div className="flex gap-2 pt-1">
                          <button
                            type="button"
                            onClick={reParseExcelWithOverrides}
                            className="flex-1 py-1.5 bg-indigo-600 hover:bg-indigo-700 transition text-white rounded-lg text-[11px] font-extrabold flex items-center justify-center gap-1 cursor-pointer"
                          >
                            <span>تحديث وإعادة قراءة معطيات الهيكل ⚙️</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => {
                              setCustomSheetName('');
                              setCustomTeachersRow('');
                              setCustomClassesCol('');
                              setCustomHoursCol('');
                              triggerToast('تم تصفير قيم الفرض اليدوي لقالب الإسناد.', 'info');
                            }}
                            className="px-2.5 py-1.5 bg-slate-200 hover:bg-slate-300 transition text-slate-800 rounded-lg text-[11px] font-extrabold cursor-pointer text-center"
                          >
                            تصفير
                          </button>
                        </div>
                      </div>
                    )}

                  </div>
                )}
              </div>

              {/* Excel Parsing Real-time Audit Report Widget */}
              {excelAuditReport && (
                <div className="bg-slate-900 text-slate-150 rounded-xl p-4 text-xs text-right space-y-3 font-sans border border-slate-800 shadow-md">
                  <div className="flex items-center justify-between border-b border-slate-800 pb-2">
                    <span className="text-[9px] bg-emerald-500/15 text-emerald-400 px-2 py-0.5 rounded font-extrabold flex items-center gap-1">
                      <span className="h-1.5 w-1.5 rounded-full bg-emerald-400 animate-ping"></span>
                      مكتمل التحليل والمطابقة 100%
                    </span>
                    <h3 className="font-bold text-[11px] text-slate-300">مطابقة ومسح خلايا الإسناد الحقيقية</h3>
                  </div>

                  <div className="grid grid-cols-2 gap-2 text-[10px] text-slate-300">
                    <div className="bg-slate-950 p-2 rounded border border-slate-800/80">
                      <span className="text-slate-500 block text-[8px] mb-0.5 font-bold">المادة المكتشفة:</span>
                      <strong className="text-emerald-400">{excelAuditReport.detectedSubject}</strong>
                    </div>
                    <div className="bg-slate-950 p-2 rounded border border-slate-800/80">
                      <span className="text-slate-500 block text-[8px] mb-0.5 font-bold">ورقة العمل المستهدفة:</span>
                      <strong className="text-indigo-400 truncate block">{excelAuditReport.sheetName}</strong>
                    </div>
                    <div className="bg-slate-950 p-2 rounded border border-slate-800/80">
                      <span className="text-slate-500 block text-[8px] mb-0.5 font-bold">موقع صف الأساتذة:</span>
                      <strong className="text-slate-300">الصف {excelAuditReport.teachersRowIdx}</strong>
                    </div>
                    <div className="bg-slate-950 p-2 rounded border border-slate-800/80">
                      <span className="text-slate-500 block text-[8px] mb-0.5 font-bold">أعمدة الأقسام والتوقيت:</span>
                      <strong className="text-slate-300">القسم: {excelAuditReport.classesColLetter} | الساعات: {excelAuditReport.hoursColLetter}</strong>
                    </div>
                  </div>

                  <div className="space-y-1.5">
                    <div className="text-[9px] text-slate-400 font-bold flex items-center justify-between">
                      <button 
                        type="button"
                        onClick={() => setShowAuditJson(true)} 
                        className="text-emerald-400 hover:text-emerald-350 hover:underline flex items-center gap-1 cursor-pointer transition font-bold"
                      >
                        فتح موجه الـ JSON المستخرج 🔍
                      </button>
                      <span className="text-slate-300">أول 5 خلايا إسناد تم كشف مساراتها:</span>
                    </div>

                    <div className="bg-slate-950 rounded-lg overflow-hidden border border-slate-800 text-[9px] font-mono leading-relaxed">
                      <table className="w-full text-right">
                        <thead>
                          <tr className="bg-slate-900 text-slate-500 border-b border-slate-800 text-[8px]">
                            <th className="p-1 px-2">الخلية</th>
                            <th className="p-1">الأستاذ المرتبط</th>
                            <th className="p-1">القسم المستخرج</th>
                            <th className="p-1 text-left px-2">الحجم</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-900/40">
                          {excelAuditReport.sampleAssignments.map((sa: any, index: number) => (
                            <tr key={index} className="hover:bg-slate-900/60 transition-all text-slate-300">
                              <td className="p-1 px-2 text-rose-400 font-bold">{sa.cellRef}</td>
                              <td className="p-1 font-sans font-medium text-emerald-400 truncate max-w-[80px]">{sa.teacherName}</td>
                              <td className="p-1 font-sans text-indigo-200">{sa.className}</td>
                              <td className="p-1 text-left px-2 text-amber-500 font-bold">{sa.val}س</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>
              )}

              {/* Actions Grid */}
              <div className="grid grid-cols-2 gap-2 text-xs">
                {/* Generate Button */}
                <button
                  type="button"
                  onClick={() => handleRunSolver(true)}
                  disabled={isExcelLoading || teachers.length === 0}
                  className="w-full py-2.5 px-3 rounded-lg font-bold bg-slate-900 border border-slate-800 hover:bg-slate-800 text-white transition flex items-center justify-center gap-1.5 shadow-sm disabled:opacity-50 disabled:cursor-not-allowed text-center cursor-pointer"
                >
                  <RefreshCw className={`h-3.5 w-3.5 ${isExcelLoading ? 'animate-spin' : ''}`} />
                  توليد الإسناد البيداغوجي
                </button>

                {/* Export Button */}
                <button
                  type="button"
                  onClick={handleExportExcel}
                  disabled={isExportingExcel || !uploadedFile || proposals.length === 0}
                  className="w-full py-2.5 px-3 rounded-lg font-black bg-emerald-600 hover:bg-emerald-700 text-white transition flex items-center justify-center gap-1.5 shadow-md disabled:bg-slate-100 disabled:text-slate-400 disabled:border-slate-200 disabled:shadow-none disabled:cursor-not-allowed group cursor-pointer"
                >
                  <Download className={`h-3.5 w-3.5 ${isExportingExcel ? 'animate-bounce' : 'group-hover:translate-y-0.5 transition-transform'}`} />
                  {isExportingExcel ? 'جاري تصدير الملف...' : 'تحميل ملف الإسناد النهائي 📥'}
                </button>
              </div>

              {/* Footnote instruction */}
              <div className="text-[10px] text-slate-400 text-center leading-normal">
                * يقوم النظام بتطوير تعديل ذكي على ملف Excel الأصلي بنفس التنسيقات والخلايا الأصلية مع إضافة ورقة محضر إسنادات مستقلة كاملة للطباعة.
              </div>
            </div>

            {/* Local Database Storage & Project Archive Card */}
            <div className="bg-white border border-slate-200 rounded-2xl p-5 shadow-sm space-y-4">
              <div className="flex items-center justify-between border-b border-slate-100 pb-3">
                <div className="flex items-center gap-2">
                  <span className="p-1.5 bg-indigo-50 text-indigo-700 rounded-lg">
                    <Database className="h-5 w-5 animate-pulse" />
                  </span>
                  <div className="text-right">
                    <h2 className="text-sm font-black text-slate-900">أرشيف المشاريع والنسخ الاحتياطية (IndexedDB)</h2>
                    <p className="text-[10px] text-slate-500 font-medium">قاعدة بيانات محلية خفيفة للتخزين المؤقت وحفظ التقارير</p>
                  </div>
                </div>
                <span className="text-[9px] bg-indigo-100 text-indigo-800 px-2 py-0.5 rounded-full font-bold">نشط بالكامل</span>
              </div>

              {/* Save Current State Form */}
              <form onSubmit={handleSaveSnapshot} className="space-y-2">
                <label className="block text-[11px] font-black text-slate-600 text-right">أرشفة وحفظ المادة/المشروع الحالي:</label>
                <div className="flex gap-2">
                  <button
                    type="submit"
                    className="bg-indigo-600 hover:bg-indigo-700 text-white font-bold text-xs px-3 py-2 rounded-lg transition-all flex items-center gap-1 shrink-0 cursor-pointer shadow-sm hover:shadow"
                  >
                    <Save className="h-3.5 w-3.5" />
                    حفظ الآن
                  </button>
                  <input
                    type="text"
                    value={snapshotName}
                    onChange={(e) => setSnapshotName(e.target.value)}
                    placeholder="مثال: إسنادات الرياضيات النهائية بوجلود"
                    className="w-full bg-slate-50 border border-slate-200 text-slate-800 rounded-lg px-3 py-1.5 text-xs text-right focus:outline-none focus:border-indigo-500 focus:bg-white transition"
                  />
                </div>
              </form>

              {/* Saved Projects List */}
              <div className="space-y-2 pt-2 border-t border-slate-100">
                <span className="text-[11px] font-black text-slate-600 block text-right">المشاريع المؤرشفة المتوفرة بالقاعدة المحلية ({savedProjectsList.length}):</span>
                {savedProjectsList.length === 0 ? (
                  <div className="text-center py-5 bg-slate-50/50 border border-dashed border-slate-200 rounded-xl text-[11px] text-slate-400">
                    لا توجد مشاريع مؤرشفة حالياً. استخدم النموذج أعلاه لإنشاء نسخة احتياطية في أي وقت.
                  </div>
                ) : (
                  <div className="max-h-[180px] overflow-y-auto space-y-1.5 pr-0.5 custom-scrollbar">
                    {savedProjectsList.map((proj) => (
                      <div
                        key={proj.id}
                        className="flex items-center justify-between p-2.5 bg-slate-50 hover:bg-indigo-50/20 border border-slate-200/60 hover:border-indigo-200 rounded-xl transition-all duration-150 text-right"
                      >
                        <button
                          type="button"
                          onClick={() => handleDeleteArchivedProject(proj.id, proj.name)}
                          className="p-1 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded transition cursor-pointer"
                          title="حذف نهائي"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                        
                        <div 
                          onClick={() => handleLoadProject(proj.id, proj.name)}
                          className="flex-1 cursor-pointer pl-2 select-none"
                        >
                          <div className="text-xs font-black text-slate-800 leading-tight block">
                            {proj.name}
                          </div>
                          <div className="flex items-center justify-end gap-2 text-[10px] text-slate-400 mt-0.5 font-sans">
                            <span className="font-medium bg-indigo-50 text-indigo-800 px-1 py-0.2 rounded">{proj.subjectName}</span>
                            <span>•</span>
                            <span className="font-mono">{new Date(proj.lastUpdated).toLocaleDateString('ar-DZ')}</span>
                          </div>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>

              {/* Performance Indicator */}
              <div className="bg-slate-50 rounded-xl p-2.5 text-[10px] text-slate-500 text-right space-y-1 border border-slate-100/80">
                <span className="font-bold text-slate-700 block text-[11px]">⚡ الكفاءة والسرعة المكتسبة:</span>
                <p className="leading-relaxed">يتم تخزين آخر ملف إيجابي قمت به ومزامنة بياناتك تلقائياً وبسرعة فائقة. لن تفقد البيانات حتى في حال انقطاع التيار الكهربائي أو إغلاق المتصفح فجأة!</p>
              </div>
            </div>

            {/* 1. General Config Settings Card */}
            <div className="bg-white border border-slate-200/80 rounded-xl p-5 shadow-sm shadow-slate-100">
              <div className="flex items-center gap-2 border-b border-slate-100 pb-3 mb-4">
                <Sliders className="h-5 w-5 text-indigo-600" />
                <h2 className="text-md font-bold text-slate-800">إعدادات المعالجة والمادة العامة</h2>
              </div>
              <div className="grid grid-cols-1 gap-4">
                <div>
                  <label className="block text-xs font-bold text-slate-500 mb-1.5 text-right">اسم المادة التعليمية:</label>
                  <select
                    value={subjectName}
                    onChange={(e) => setSubjectName(e.target.value)}
                    className="w-full bg-slate-50 border border-slate-200 text-slate-800 rounded-lg px-3 py-2 text-sm focus:outline-none focus:border-indigo-500 focus:bg-white focus:ring-2 focus:ring-indigo-100 transition-all text-right font-medium cursor-pointer"
                  >
                    <optgroup label="المواد الأساسية والعلوم">
                      <option value="الرياضيات">الرياضيات</option>
                      <option value="العلوم الفيزيائية">العلوم الفيزيائية (الفيزياء والكيمياء)</option>
                      <option value="علوم الطبيعة والحياة">علوم الطبيعة والحياة (العلوم الطبيعية)</option>
                      <option value="الإعلام الآلي">الإعلام الآلي</option>
                    </optgroup>
                    <optgroup label="اللغات والآداب">
                      <option value="اللغة العربية وآدابها">اللغة العربية وآدابها</option>
                      <option value="اللغة الفرنسية">اللغة الفرنسية</option>
                      <option value="اللغة الإنجليزية">اللغة الإنجليزية</option>
                      <option value="اللغة الأمازيغية">اللغة الأمازيغية</option>
                    </optgroup>
                    <optgroup label="العلوم الاجتماعية والإنسانية">
                      <option value="التاريخ والجغرافيا">التاريخ والجغرافيا</option>
                      <option value="العلوم الإسلامية">العلوم الإسلامية (الشريعة)</option>
                      <option value="الفلسفة">الفلسفة</option>
                    </optgroup>
                    <optgroup label="التكنولوجيا والهندسة">
                      <option value="التكنولوجيا - هندسة كهربائية">التكنولوجيا - هندسة كهربائية</option>
                      <option value="التكنولوجيا - هندسة مدنية">التكنولوجيا - هندسة مدنية</option>
                      <option value="التكنولوجيا - هندسة ميكانيكية">التكنولوجيا - هندسة ميكانيكية</option>
                      <option value="التكنولوجيا - هندسة الطرائق">التكنولوجيا - هندسة الطرائق</option>
                    </optgroup>
                    <optgroup label="العلوم التجارية والتسيير والاقتصاد">
                      <option value="التسيير المحاسبي والمالي">التسيير المحاسبي والمالي</option>
                      <option value="الاقتصاد والمناجمنت">الاقتصاد والمناجمنت</option>
                      <option value="القانون">القانون</option>
                    </optgroup>
                    <optgroup label="اللغات الأجنبية الثالثة">
                      <option value="اللغة الإسبانية">اللغة الإسبانية</option>
                      <option value="اللغة الألمانية">اللغة الألمانية</option>
                      <option value="اللغة الإيطالية">اللغة الإيطالية</option>
                    </optgroup>
                    <optgroup label="الرياضة والفنون">
                      <option value="التربية البدنية والرياضية">التربية البدنية والرياضية (رياضة)</option>
                      <option value="الفنون">الفنون (رسم تشكيلي / موسيقى)</option>
                    </optgroup>
                  </select>
                </div>
              </div>

              {/* Range Slider for Allowable teaching hours discrepancy among staff */}
              <div className="mt-4 pt-4 border-t border-slate-100">
                <div className="flex justify-between items-center mb-1">
                  <span className="text-xs font-black text-rose-700 bg-rose-50 px-2 py-0.5 rounded-md">
                    {allowedDiff} ساعة مأذونة
                  </span>
                  <label className="block text-xs font-bold text-slate-500 text-right">معيار التوازن المستهدف الساعي:</label>
                </div>
                <input
                  type="range"
                  min="0"
                  max="6"
                  step="1"
                  value={allowedDiff}
                  onChange={(e) => setAllowedDiff(Number(e.target.value))}
                  className="w-full h-1.5 bg-slate-100 rounded-lg appearance-none cursor-pointer accent-indigo-600 focus:outline-none"
                />
                <div className="flex justify-between text-[10px] text-slate-400 font-bold mt-1 px-1">
                  <span>دقة تامة (0س)</span>
                  <span>2س</span>
                  <span>مرونة عالية (6س)</span>
                </div>
              </div>
            </div>

            {/* 2. Sections and Classes Interactive Manager */}
            <div className="bg-white border border-slate-200/80 rounded-xl p-5 shadow-sm shadow-slate-100">
              <div className="flex items-center justify-between border-b border-slate-100 pb-3 mb-4">
                <span className="text-xs bg-slate-100 text-indigo-700 px-2.5 py-1 rounded-full border border-slate-200 font-mono font-bold">
                  {sections.length} أقسام
                </span>
                <div className="flex items-center gap-2">
                  <Layers className="h-5 w-5 text-indigo-600" />
                  <h2 className="text-md font-bold text-slate-800">إدارة الأفواج والأقسام التربوية</h2>
                </div>
              </div>

              {/* Section creation mini form */}
              <form onSubmit={handleAddSection} className="space-y-3 bg-slate-50/60 p-3.5 rounded-lg border border-slate-200">
                <div className="grid grid-cols-2 gap-2">
                  {/* 1. Level selector */}
                  <div>
                    <label className="block text-[10px] text-slate-500 mb-1 text-right font-bold">المستوى الدراسي للفوج:</label>
                    <select
                      value={newSectionLevel}
                      onChange={(e) => {
                        const val = e.target.value as Section['level'];
                        setNewSectionLevel(val);
                        // Auto-fill stream with standard starting options
                        setNewSectionStream('علوم');
                      }}
                      className="w-full bg-white border border-slate-200 text-slate-800 rounded px-1.5 py-1.5 text-xs text-right focus:outline-none focus:border-indigo-500 font-bold"
                    >
                      <option value="1AS">السنة الأولى ثانوي (1AS)</option>
                      <option value="2AS">السنة الثانية ثانوي (2AS)</option>
                      <option value="3AS">السنة الثالثة ثانوي (3AS - بكالوريا)</option>
                    </select>
                  </div>

                  {/* 2. Stream selector */}
                  <div>
                    <label className="block text-[10px] text-slate-500 mb-1 text-right font-bold">الشعبة البيداغوجية:</label>
                    <select
                      value={newSectionStream}
                      onChange={(e) => setNewSectionStream(e.target.value as Section['stream'])}
                      className="w-full bg-white border border-slate-200 text-slate-800 rounded px-1.5 py-1.5 text-xs text-right focus:outline-none focus:border-indigo-500 font-bold"
                    >
                      {newSectionLevel === '1AS' ? (
                        <>
                          <option value="علوم">جذع مشترك علوم وتكنولوجيا</option>
                          <option value="آداب">جذع مشترك آداب</option>
                        </>
                      ) : (
                        <>
                          <option value="علوم">علوم تجريبية / تكنولوجيا</option>
                          <option value="آداب">آداب وفلسفة</option>
                          <option value="تقني رياضى">تقني رياضي</option>
                          <option value="تسيير">تسيير واقتصاد</option>
                          <option value="لغات">لغات أجنبية</option>
                          <option value="رياضيات">رياضيات نخبة</option>
                        </>
                      )}
                    </select>
                  </div>
                </div>

                <div className="grid grid-cols-2 gap-2">
                  {/* 3. Weekly Hours of the subject in that section */}
                  <div>
                    <div className="flex items-center justify-between mb-1">
                      <span className="text-[9px] bg-emerald-50 text-emerald-800 px-1.5 py-0.2 rounded font-black">إدخال تلقائي ⚡</span>
                      <label className="block text-[10px] text-slate-500 text-right font-bold">الحجم الساعي للمادة (ساعة):</label>
                    </div>
                    <input
                      type="number"
                      min="1"
                      max="10"
                      value={newSectionHours}
                      onChange={(e) => setNewSectionHours(Number(e.target.value))}
                      className="w-full bg-white border border-slate-200 text-slate-800 rounded px-2.5 py-1.5 text-xs text-right focus:outline-none focus:border-indigo-500 font-bold"
                    />
                  </div>

                  {/* 4. Number of sections (Counter) */}
                  <div>
                    <label className="block text-[10px] text-slate-500 mb-1 text-right font-bold">عدد الأقسام (العداد):</label>
                    <input
                      type="number"
                      min="1"
                      max="15"
                      value={newSectionCount}
                      onChange={(e) => setNewSectionCount(Math.max(1, Number(e.target.value)))}
                      className="w-full bg-white border border-slate-200 text-slate-800 rounded px-2.5 py-1.5 text-xs text-right focus:outline-none focus:border-indigo-500 font-extrabold text-indigo-600 bg-indigo-50/20"
                    />
                  </div>
                </div>

                {/* Live Section Names Preview based on level, stream, and count */}
                <div className="bg-slate-100/60 p-2.5 rounded-lg border border-slate-200/80 text-right">
                  <span className="text-[10px] font-bold text-slate-500 block">معاينة أسماء الأفواج التربوية الناتجة بصفة آلية:</span>
                  <div className="flex flex-wrap gap-1 mt-1.5 justify-end">
                    {getGeneratedSectionNames(newSectionLevel, newSectionStream, newSectionCount).map((name, i) => (
                      <span key={i} className="text-[10px] bg-indigo-50 text-indigo-700 border border-indigo-150 px-2 py-0.5 rounded font-bold">
                        {name}
                      </span>
                    ))}
                  </div>
                </div>

                <button
                  type="submit"
                  className="w-full py-2 bg-indigo-600 hover:bg-indigo-700 active:scale-[0.98] text-white font-bold rounded-lg text-xs transition-all flex items-center justify-center gap-1.5 shadow-sm shadow-indigo-100 cursor-pointer text-center"
                >
                  <Plus className="h-3.5 w-3.5 stroke-[3]" />
                  إضافة الأقسام المحددة آلياً إلى قاعدة البيانات
                </button>
              </form>

              {/* Dynamic scrollable sections manager tree */}
              <div className="mt-4 max-h-56 overflow-y-auto pr-1 scrollbar-custom space-y-2 border-t border-slate-100 pt-3">
                {sections.length === 0 ? (
                  <p className="text-center text-xs text-slate-400 py-4">انتبه: لا توجد أقسام مسجلة حالياً.</p>
                ) : (
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                    {sections.map((sec) => (
                      <div 
                        key={sec.id}
                        className="bg-slate-50/50 border border-slate-200/60 px-2.5 py-1.5 rounded flex items-center justify-between text-xs hover:border-slate-300 transition"
                      >
                        <button 
                          onClick={() => handleDeleteSection(sec.id, sec.name)}
                          className="bg-rose-50 hover:bg-rose-100 text-rose-600 rounded p-1 border border-rose-200/20 transition cursor-pointer"
                          type="button"
                          title="حذف القسم"
                        >
                          <Trash2 className="h-3 w-3" />
                        </button>
                        <div className="text-right">
                          <p className="font-bold text-slate-800 text-[11px] leading-tight">{sec.name}</p>
                          <div className="flex items-center gap-1.5 mt-0.5 justify-end">
                            <span className="text-[9px] text-slate-400">مستوى: {sec.level}</span>
                            <span className="text-[9px] text-emerald-700 font-bold bg-emerald-50 border border-emerald-200/50 px-1 rounded">{sec.hours}س</span>
                          </div>
                        </div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>

            {/* 3. Custom Teachers and pedagogical constraints manager */}
            <div className="bg-white border border-slate-200/80 rounded-xl p-5 shadow-sm shadow-slate-100">
              <div className="flex items-center justify-between border-b border-slate-100 pb-3 mb-4">
                <span className="text-xs bg-slate-100 text-indigo-700 px-2.5 py-1 rounded-full border border-slate-200 font-mono font-bold">
                  {teachers.length} أفراد
                </span>
                <div className="flex items-center gap-2">
                  <Users className="h-5 w-5 text-indigo-600" />
                  <h2 className="text-md font-bold text-slate-800">إحصائيات وقيود هيئة التدريس</h2>
                </div>
              </div>

              {/* Max sections control configuration */}
              <div className="bg-indigo-50/40 border border-indigo-100/80 p-3.5 rounded-lg mb-4 space-y-3">
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-1">
                  <label className="block text-xs font-bold text-slate-600 text-right leading-tight order-2 sm:order-1">كيفية حساب الحد الأقصى للأقسام للأستاذ:</label>
                  <span className="text-[10px] font-black text-indigo-700 bg-indigo-50 px-2 py-0.5 rounded border border-indigo-100 shrink-0 order-1 sm:order-2 self-start sm:self-auto">
                    معيار نصاب الأقسام
                  </span>
                </div>
                
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
                  {/* Dropdown menu */}
                  <div>
                    <select
                      value={maxSectionsMode}
                      onChange={(e) => setMaxSectionsMode(e.target.value as 'unified' | 'custom')}
                      className="w-full bg-white border border-slate-200 text-slate-800 rounded px-2 py-1.5 text-xs text-right font-bold focus:outline-none focus:border-indigo-500 cursor-pointer"
                    >
                      <option value="custom">مخصص لكل أستاذ ⚙️</option>
                      <option value="unified">موحد لجميع الأساتذة ⚖️</option>
                    </select>
                  </div>
                  
                  {/* Global count input */}
                  <div className="relative">
                    <input
                      type="number"
                      min="1"
                      max="10"
                      disabled={maxSectionsMode !== 'unified'}
                      value={maxSectionsMode === 'unified' ? globalMaxSections : ''}
                      placeholder={maxSectionsMode === 'custom' ? "محدد لكل أستاذ بالأسفل" : "أقصى عدد أقسام"}
                      onChange={(e) => setGlobalMaxSections(Math.max(1, Number(e.target.value)))}
                      className={`w-full bg-white border text-slate-800 rounded px-2.5 py-1.5 text-xs text-right font-extrabold focus:outline-none focus:border-indigo-500 ${
                        maxSectionsMode !== 'unified' 
                          ? 'opacity-60 bg-slate-50 border-slate-200 cursor-not-allowed text-slate-400 placeholder:text-slate-400' 
                          : 'bg-indigo-50/20 border-indigo-300 text-indigo-700 font-black'
                      }`}
                    />
                    {maxSectionsMode === 'unified' && (
                      <span className="absolute left-2.5 top-1.5 text-[9px] text-indigo-500 font-bold bg-white px-1 rounded border border-indigo-100">أفواج</span>
                    )}
                  </div>
                </div>
              </div>


              {/* Teacher addition mini-form */}
              <form onSubmit={handleAddTeacher} className="space-y-3 bg-slate-50/60 p-3.5 rounded-lg border border-slate-200 mb-4">
                <div className="grid grid-cols-2 gap-2">
                  <div>
                    <label className="block text-[10px] text-slate-500 mb-1 text-right font-bold">
                      {maxSectionsMode === 'unified' ? 'الحد الأقصى (موحد):' : 'الحد الأقصى للأقسام:'}
                    </label>
                    <input
                      type="number"
                      min="1"
                      max="10"
                      disabled={maxSectionsMode === 'unified'}
                      value={maxSectionsMode === 'unified' ? globalMaxSections : newTeacherMaxSections}
                      onChange={(e) => setNewTeacherMaxSections(Number(e.target.value))}
                      className={`w-full text-slate-800 rounded px-2.5 py-1.5 text-xs text-right focus:outline-none focus:border-indigo-500 font-bold border ${
                        maxSectionsMode === 'unified' ? 'bg-slate-100 text-slate-400 border-slate-250 cursor-not-allowed' : 'bg-white border-slate-200'
                      }`}
                    />
                  </div>
                  <div>
                    <label className="block text-[10px] text-slate-500 mb-1 text-right">اسم الأستاذ الكامل:</label>
                    <input
                      type="text"
                      placeholder="الأستاذ بوعبد الله"
                      value={newTeacherName}
                      onChange={(e) => setNewTeacherName(e.target.value)}
                      className="w-full bg-white border border-slate-200 text-slate-00 rounded px-2.5 py-1.5 text-xs text-right focus:outline-none focus:border-indigo-500 font-semibold"
                    />
                  </div>
                </div>

                <div>
                  <label className="block text-[10px] text-slate-500 mb-1 text-right">القيود البيداغوجية الصارمة:</label>
                  <select
                    value={newTeacherConstraint}
                    onChange={(e) => setNewTeacherConstraint(e.target.value as ConstraintType)}
                    className="w-full bg-white border border-slate-200 text-slate-800 rounded px-2 py-1.5 text-xs text-right focus:outline-none focus:border-indigo-500 font-medium cursor-pointer"
                  >
                    <option value="none">مرن (دون أي قيود استثنائية)</option>
                    <option value="no_bac">ممنوع من البكالوريا / الطور النهائي</option>
                    <option value="must_bac_sci">إلزام بتدريس البكالوريا العلمية</option>
                    <option value="must_tech_or_heavy">إلزام بالتقني أو بالأقسام ثقيلة التوقيت</option>
                    <option value="must_bac_mgt">بكالوريا تسيير (تسيير واقتصاد)</option>
                    <option value="custom_two_sections">التحكم بمجموعة أفواج مخصصة (تحديد أكثر من فوج)</option>
                  </select>
                </div>

                {newTeacherConstraint === 'custom_two_sections' && (
                  <div className="p-3 bg-indigo-50/50 rounded-lg border border-indigo-150 space-y-2.5 text-right">
                    <span className="block text-[11px] text-indigo-850 font-extrabold">مجموعة الأفواج المطلوبة حتماً للأستاذ:</span>
                    
                    {/* Badge List of currently added sections */}
                    {newTeacherCustomSections.length > 0 ? (
                      <div className="flex flex-wrap gap-1 justify-end animate-in fade-in duration-200">
                        {newTeacherCustomSections.map(sid => {
                          const sec = sections.find(s => s.id === sid);
                          if (!sec) return null;
                          return (
                            <span 
                              key={sid} 
                              className="inline-flex items-center gap-1 text-[10px] bg-white text-indigo-700 border border-indigo-200 px-2 py-0.5 rounded-full font-bold shadow-sm"
                            >
                              <button 
                                type="button"
                                onClick={() => setNewTeacherCustomSections(newTeacherCustomSections.filter(id => id !== sid))}
                                className="text-rose-500 hover:text-rose-700 hover:bg-rose-50 rounded-full w-3.5 h-3.5 inline-flex items-center justify-center font-mono text-[9px] transition-colors"
                                title="إلغاء الفوج"
                              >
                                ✕
                              </button>
                              {sec.name} ({sec.stream})
                            </span>
                          );
                        })}
                      </div>
                    ) : (
                      <p className="text-[10px] text-slate-400 italic">يرجى إضافة الأفواج التي تريد إلزام الأستاذ بتدريسها من القائمة بالأسفل</p>
                    )}

                    {/* Dropdown containing all sections not yet added */}
                    <div>
                      <select
                        value=""
                        onChange={(e) => {
                          const val = e.target.value;
                          if (val && !newTeacherCustomSections.includes(val)) {
                            setNewTeacherCustomSections([...newTeacherCustomSections, val]);
                          }
                        }}
                        className="w-full bg-white border border-indigo-200 text-indigo-900 rounded px-2.5 py-1.5 text-xs text-right focus:outline-none focus:border-indigo-500 font-bold cursor-pointer"
                      >
                        <option value="">➕ اختر فوجاً لإضافته مباشرة للائحة الأستاذ...</option>
                        {sections
                          .filter(s => !newTeacherCustomSections.includes(s.id))
                          .map(s => (
                            <option key={s.id} value={s.id}>{s.name} ({s.stream})</option>
                          ))
                        }
                      </select>
                    </div>
                  </div>
                )}

                <button
                  type="submit"
                  className="w-full py-1.5 mt-1 bg-indigo-600 hover:bg-indigo-700 text-white font-bold rounded text-xs transition active:scale-[0.98] flex items-center justify-center gap-1.5 text-center shadow-sm cursor-pointer shadow-indigo-150"
                >
                  <Plus className="h-3.5 w-3.5 text-center stroke-[3]" />
                  إضافة الأستاذ وتطبيق القيد البيداغوجي
                </button>
              </form>

              {/* Scrollable list of active teachers & editable slots */}
              <div className="max-h-60 overflow-y-auto pr-1 scrollbar-custom space-y-2.5">
                {teachers.map((teach) => (
                  <div 
                    key={teach.id}
                    className="p-3 bg-slate-50/50 border border-slate-200/60 rounded-lg flex flex-col gap-2 relative hover:border-slate-350 transition shadow-sm"
                  >
                    <div className="flex items-center justify-between">
                      <button 
                        onClick={() => handleDeleteTeacher(teach.id, teach.name)}
                        className="text-rose-600 hover:bg-rose-100 border border-rose-200/20 p-1.5 rounded transition cursor-pointer"
                        type="button"
                        title="حذف الأستاذ"
                      >
                        <Trash2 className="h-3.5 w-3.5" />
                      </button>
                      <span className="font-extrabold text-sm text-slate-800 text-right leading-tight">{teach.name}</span>
                    </div>

                    <div className="grid grid-cols-2 gap-2 pt-2 border-t border-slate-200/60 items-center">
                      {/* Live Max Sections count editor */}
                      <div className="flex items-center gap-1.5">
                        <span className="text-[10px] text-slate-500 font-bold">الأقسام:</span>
                        <input
                          type="number"
                          min="1"
                          max="9"
                          disabled={maxSectionsMode === 'unified'}
                          value={maxSectionsMode === 'unified' ? globalMaxSections : teach.maxSections}
                          onChange={(e) => handleUpdateTeacherMaxSections(teach.id, Math.max(1, Number(e.target.value)))}
                          className={`w-12 text-center text-xs py-0.5 rounded border focus:outline-none focus:border-indigo-500 font-bold ${
                            maxSectionsMode === 'unified' ? 'bg-slate-100 text-slate-400 border-slate-250 cursor-not-allowed' : 'bg-white text-slate-800 border-slate-200'
                          }`}
                          title={maxSectionsMode === 'unified' ? 'مغلق وموحد حالياً لجميع الأساتذة من الخيارات أعلاه' : 'تحديد يدوي خاص بهذا الأستاذ'}
                        />
                      </div>

                      {/* Dropdown with live constraints modifier */}
                      <select
                        value={teach.constraint}
                        onChange={(e) => handleUpdateTeacherConstraint(teach.id, e.target.value as ConstraintType)}
                        className="bg-white text-slate-700 text-[10px] rounded px-1 py-0.5 border border-slate-200 text-right focus:outline-none font-semibold cursor-pointer text-ellipsis overflow-hidden"
                      >
                        <option value="none">دون قيود</option>
                        <option value="no_bac">ممنوع بكالوريا</option>
                        <option value="must_bac_sci">بكالوريا علمي</option>
                        <option value="must_tech_or_heavy">تقني / ثقيل</option>
                        <option value="must_bac_mgt">بكالوريا تسيير</option>
                        <option value="custom_two_sections">تحديد فوج أو أكثر</option>
                      </select>
                    </div>

                    {/* Choose exact custom sections when selected */}
                    {teach.constraint === 'custom_two_sections' && (
                      <div className="p-2 bg-indigo-50/40 rounded-lg border border-indigo-100 space-y-1.5 text-right mt-1">
                        <span className="block text-[9px] text-indigo-700 font-extrabold leading-tight">الأفواج المخصصة للتدريس:</span>
                        
                        {/* Selected sections tag badges list */}
                        {teach.customSections && teach.customSections.length > 0 ? (
                          <div className="flex flex-wrap gap-1 justify-end">
                            {teach.customSections.map(sid => {
                              const sec = sections.find(s => s.id === sid);
                              if (!sec) return null;
                              return (
                                <span 
                                  key={sid} 
                                  className="inline-flex items-center gap-1 text-[9px] bg-white text-indigo-700 border border-indigo-150 rounded px-1.5 py-0.2 font-bold shadow-sm"
                                >
                                  <button 
                                    type="button"
                                    onClick={() => handleRemoveTeacherCustomSection(teach.id, sid)}
                                    className="text-rose-500 hover:text-rose-700 hover:bg-rose-50 rounded-full w-3 h-3 inline-flex items-center justify-center font-mono text-[8px]"
                                    title="حذف الفوج"
                                  >
                                    ✕
                                  </button>
                                  {sec.name}
                                </span>
                              );
                            })}
                          </div>
                        ) : (
                          <p className="text-[8px] text-slate-400 italic">اضغط أدناه لتعيين أفواج</p>
                        )}

                        {/* Dropdown containing remaining sections */}
                        <div>
                          <select
                            value=""
                            onChange={(e) => {
                              const val = e.target.value;
                              if (val) {
                                handleAddTeacherCustomSection(teach.id, val);
                              }
                            }}
                            className="bg-white text-slate-700 text-[9px] rounded px-1 py-0.5 border border-slate-200 text-right focus:outline-none font-medium cursor-pointer w-full text-ellipsis overflow-hidden animate-in fade-in duration-200"
                          >
                            <option value="">➕ إضافة فوج للتحديد...</option>
                            {sections
                              .filter(s => !(teach.customSections || []).includes(s.id))
                              .map(s => (
                                <option key={s.id} value={s.id}>{s.name} ({s.stream})</option>
                              ))
                            }
                          </select>
                        </div>
                      </div>
                    )}

                    {/* Constraint badge label */}
                    <div className="mt-1 text-left flex justify-end">
                      <span className={`text-[9px] font-bold px-2 py-0.5 rounded border ${getConstraintBadgeStyle(teach.constraint)}`}>
                        {getConstraintLabel(teach.constraint)}
                      </span>
                    </div>
                  </div>
                ))}
              </div>
            </div>

            {/* Run Solver Command Action Buttons */}
            <button
              onClick={() => handleRunSolver(true)}
              className="w-full py-4 bg-gradient-to-l from-indigo-600 to-purple-600 hover:from-indigo-700 hover:to-purple-700 text-white text-md font-black rounded-xl transition-all shadow-md shadow-indigo-150 active:scale-[0.98] flex items-center justify-center gap-3 cursor-pointer font-bold"
            >
              <Play className="h-5 w-5 stroke-[2.5]" />
              حساب وإسناد الأقسام تربوياً الآن (10 مقترحات)
            </button>

          </section>

          {/* ========================================================= */}
          {/* LEFT COLUMN: VISUALIZATIONS & OUTPUT REPORT (becomes active full width in print) */}
          {/* ========================================================= */}
          <div className="lg:col-span-7 space-y-6 print-full-width">
            
            {/* 1. Fast Global Educational Statistics Panel (Hidden in print) */}
            <div className="no-print grid grid-cols-3 gap-4">
              <div className="bg-white border border-slate-200/80 rounded-xl p-4 flex items-center justify-between text-right shadow-sm shadow-slate-100/50">
                <div className="text-right">
                  <span className="text-[11px] font-bold text-slate-500 block">الأفواج والمجموعات</span>
                  <span className="text-2xl font-black text-slate-800 font-mono mt-1 inline-block leading-none">{totalClassesCount}</span>
                </div>
                <div className="bg-indigo-50 p-2.5 rounded-lg text-indigo-600">
                  <Layers className="h-5 w-5" />
                </div>
              </div>

              <div className="bg-white border border-slate-200/80 rounded-xl p-4 flex items-center justify-between text-right shadow-sm shadow-slate-100/50">
                <div className="text-right">
                  <span className="text-[11px] font-bold text-slate-500 block">الحجم الساعي الكلي</span>
                  <span className="text-2xl font-black text-slate-800 font-mono mt-1 inline-block leading-none">{totalHoursSum}</span>
                </div>
                <div className="bg-amber-50 p-2.5 rounded-lg text-amber-600">
                  <Compass className="h-5 w-5" />
                </div>
              </div>

              <div className="bg-white border border-slate-200/80 rounded-xl p-4 flex items-center justify-between text-right shadow-sm shadow-slate-100/50">
                <div className="text-right">
                  <span className="text-[11px] font-bold text-slate-500 block">المتوسط النظري</span>
                  <span className="text-2xl font-black text-slate-800 font-mono mt-1 inline-block leading-none">{averageTeacherHours}</span>
                </div>
                <div className="bg-cyan-50 p-2.5 rounded-lg text-cyan-600">
                  <TrendingUp className="h-5 w-5" />
                </div>
              </div>
            </div>

            {/* Main Assignment Proposals Container */}
            {proposals.length === 0 ? (
              <div className="bg-white border border-slate-200 text-center py-20 px-4 rounded-xl flex flex-col items-center justify-center space-y-4 shadow-sm shadow-slate-100/50">
                <AlertCircle className="h-14 w-14 text-amber-500 stroke-[1.5]" />
                <div className="max-w-md">
                  <h3 className="text-lg font-bold text-slate-800 mb-1">لا توجد اقتراحات توزيع جاهزة</h3>
                  <p className="text-sm text-slate-500">
                    لم نتمكن من العثور على أي مقترحات تتوافق تماماً مع القيود المدخلة حالياً. حاول زيادة "الحجم الساعي الأقصى المقبول" أو حذف بعض القيود الصعبة عن الأساتذة.
                  </p>
                </div>
              </div>
            ) : (
              <div className="bg-white border border-slate-200 rounded-xl p-5 shadow-sm shadow-slate-100 space-y-6 print-card-shadow print-full-width">
                
                {/* Proposal Result Header / Action bars (Hidden in print) */}
                <div className="no-print flex flex-col md:flex-row md:items-center justify-between gap-4 border-b border-slate-100 pb-4">
                  <div className="flex items-center gap-2">
                    <CheckCircle2 className="h-5 w-5 text-indigo-600" />
                    <h2 className="text-md font-bold text-slate-800">نتائج التوزيع ومقترحات الحلول</h2>
                  </div>

                  {/* Print and Export Controls */}
                  <div className="flex items-center gap-2">
                    <button
                      onClick={() => {
                        setSelectedPreviewTeacherId('all');
                        setShowPreviewModal(true);
                      }}
                      className="py-1.5 px-3.5 rounded-lg text-xs font-black bg-indigo-600 hover:bg-indigo-700 text-white transition flex items-center gap-1.5 shadow-md hover:shadow-indigo-200 cursor-pointer text-right"
                    >
                      <Printer className="h-4 w-4 stroke-[2.5]" />
                      معاينة وطباعة الإسناد 📑
                    </button>
                  </div>
                </div>

                {/* Solutions Comparison Dashboard Panel (Hidden in print) */}
                <div className="no-print space-y-3">
                  <div className="flex items-center justify-between border-b border-rose-900/10 pb-2 mb-1.5">
                    <span className="text-xs font-black text-slate-900 flex items-center gap-1.5 text-right">
                      <Sliders className="h-4 w-4 text-indigo-650" />
                      لوحة مقارنة وحوكمة مقترحات الحلول (اختر للاعتماد وعرض التفاصيل):
                    </span>
                    <span className="text-[10px] text-slate-400 font-bold font-sans">10 مقترحات ذكية نشطة</span>
                  </div>

                  <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-5 gap-2.5">
                    {proposals.map((prop, idx) => {
                      const isSelected = selectedProposalId === prop.id;
                      
                      // Semantic feature labels based on educational properties
                      let label = 'استقرار نموذجي 🛡️';
                      if (idx === 0) label = 'أفضل توازن ⚖️';
                      else if (idx === 1) label = 'أقل ضغط بيداغوجي 🍃';
                      else if (idx === 2) label = 'توزيع مرن متكافئ 🌐';
                      else if (idx === 3) label = 'أطوار هادئة مستقرة 🕊️';
                      else if (idx === 4) label = 'تكامل بيداغوجي كامل ⭐';
                      else if (idx === 5) label = 'ملاءمة ومثالية نموذجية 🛡️';
                      else if (idx === 6) label = 'تأشير ساعي مرن 🧩';
                      else label = 'معايير متماثلة 📊';

                      return (
                        <div 
                          key={prop.id}
                          onClick={() => setSelectedProposalId(prop.id)}
                          className={`p-3 rounded-xl border text-right cursor-pointer transition-all duration-200 relative select-none flex flex-col justify-between ${
                            isSelected 
                              ? 'bg-gradient-to-br from-indigo-50/20 to-indigo-50/50 border-indigo-600 ring-2 ring-indigo-200/40 shadow-md scale-[1.02] z-10' 
                              : 'bg-white hover:bg-slate-50/55 border-slate-200 hover:border-slate-350 hover:shadow-sm'
                          }`}
                        >
                          <div>
                            <div className="flex items-center justify-between gap-1 mb-1.5">
                              <span className={`text-[9px] uppercase font-mono px-1.5 py-0.5 rounded font-black ${
                                isSelected ? 'bg-indigo-600 text-white' : 'bg-slate-100 text-slate-500'
                              }`}>
                                مقترح #{String(idx + 1).padStart(2, '0')}
                              </span>
                              <span className="text-[10px] font-black text-indigo-700">{prop.stats.score}/100</span>
                            </div>
                            
                            <p className="text-[11px] font-black text-slate-800 leading-snug mt-1">{label}</p>
                          </div>
                          
                          {/* Key Performance Stats */}
                          <div className="grid grid-cols-2 gap-1 mt-3 pt-2 border-t border-slate-100/80 text-[10px] font-medium text-slate-500 font-sans">
                            <div>
                              <span className="block text-[8px] text-slate-400 font-bold leading-none mb-0.5">فارق الحجم</span>
                              <span className={`font-black tracking-tight ${prop.stats.diffHours === 0 ? 'text-emerald-600' : 'text-slate-700'}`}>{prop.stats.diffHours} ساعة</span>
                            </div>
                            <div className="border-r border-slate-100 pr-1.5">
                              <span className="block text-[8px] text-slate-400 font-bold leading-none mb-0.5">التحفظات</span>
                              <span className={`font-black tracking-tight ${prop.stats.violationsCount === 0 ? 'text-emerald-600 font-bold' : 'text-rose-500'}`}>{prop.stats.violationsCount}</span>
                            </div>
                          </div>

                          {/* Approved Stamp */}
                          {isSelected && (
                            <div className="absolute -top-1.5 -left-1.5 text-[8px] font-extrabold text-white bg-indigo-600 px-1.5 py-0.5 rounded-full border border-white leading-none shadow shadow-indigo-600/10 scale-90">
                              مُعتمد
                            </div>
                          )}
                        </div>
                      );
                    })}
                  </div>
                </div>

                {/* Stats Summary for the Selected Tab Option */}
                {selectedProposal && (
                  <div className="space-y-6">
                    <div className="bg-slate-50 p-4 rounded-xl border border-slate-200/80 flex flex-col sm:flex-row items-center justify-between gap-4 text-right print-card-shadow">
                      <div>
                        <div className="flex items-center gap-2 justify-end mb-1">
                          <span className={`text-[10px] font-black px-2 py-0.5 rounded border ${
                            selectedProposal.stats.rating === 'مثالي' ? 'bg-emerald-50 border-emerald-200 text-emerald-700' :
                            selectedProposal.stats.rating === 'ممتاز' ? 'bg-cyan-50 border-cyan-200 text-cyan-700' :
                            selectedProposal.stats.rating === 'متوازن' ? 'bg-amber-50 border-amber-200 text-amber-700' :
                            'bg-rose-50 border-rose-200 text-rose-700'
                          }`}>
                            تصنيف المقترح: {selectedProposal.stats.rating}
                          </span>
                          <span className="text-xs text-slate-500 font-bold">جودة الإسناد: {selectedProposal.stats.score}/100</span>
                        </div>
                        <h3 className="text-md font-black text-slate-800 leading-tight">
                          إحصائيات هذا المقترح المعتمد
                        </h3>
                      </div>

                      <div className="flex flex-wrap items-center justify-end gap-3 font-mono text-xs">
                        <div className="text-right">
                          <span className="text-[10px] block text-slate-500 leading-none">أدنى نصاب</span>
                          <span className="text-md text-slate-800 font-bold">{selectedProposal.stats.minHours}س</span>
                        </div>
                        <div className="text-right border-r border-slate-200 pr-3">
                          <span className="text-[10px] block text-slate-500 leading-none">أعلى نصاب</span>
                          <span className="text-md text-slate-800 font-bold">{selectedProposal.stats.maxHours}س</span>
                        </div>
                        <div className="text-right border-r border-slate-200 pr-3">
                          <span className="text-[10px] block text-slate-350 leading-none text-slate-500">الفارق الفعلي</span>
                          <span className="text-sm text-yellow-700 font-black bg-yellow-50 px-2 rounded border border-yellow-250">{selectedProposal.stats.diffHours}س</span>
                        </div>
                      </div>
                    </div>

                    {/* Constraint Violations Toast Card instead of custom notification alerts */}
                    {!selectedProposal.stats.isCompliant && (
                      <div className="bg-rose-50 border border-rose-200/50 rounded-lg p-3 flex gap-3 text-right">
                        <AlertCircle className="h-5 w-5 text-rose-650 shrink-0 text-rose-600" />
                        <div className="text-xs">
                          <p className="font-bold text-rose-850 text-rose-800">ملاحظات بيداغوجية حول الحل الحالي:</p>
                          <ul className="list-disc pr-4 mt-1.5 space-y-1 text-slate-600">
                            {selectedProposal.assignments.some(a => a.totalHours > a.sections.length * 6) && (
                              <li>فارق التوزيع الساعي بين المدرسين أعلى من القدر المطلوب ({allowedDiff}س مأ).</li>
                            )}
                            {selectedProposal.assignments.map(a => 
                              a.violations.map((v, i) => (
                                <li key={i}>{a.teacherName}: {v}</li>
                              ))
                            )}
                          </ul>
                        </div>
                      </div>
                    )}

                    {/* Main official educational assignment table */}
                    <div className="overflow-x-auto rounded-lg border border-slate-200 print-card-shadow">
                      <table className="w-full text-right border-collapse text-xs sm:text-sm">
                        <thead>
                          <tr className="bg-slate-100 text-slate-700 border-b border-slate-200 font-bold">
                            <th className="py-3 px-4">الأستاذ المدرس</th>
                            <th className="py-3 px-4">مؤشر القيد</th>
                            <th className="py-3 px-4 text-center">الأفواج والأنصبة المسندة آلياً</th>
                            <th className="py-3 px-4 text-center">عدد الأفواج</th>
                            <th className="py-3 px-4 text-center">الحجم الساعي</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100 bg-white">
                          {selectedProposal.assignments.map((asgn) => {
                            const origTeacher = teachers.find(t => t.id === asgn.teacherId);
                            const constraint = origTeacher ? origTeacher.constraint : 'none';
                            
                            return (
                              <tr 
                                key={asgn.teacherId} 
                                className="hover:bg-slate-50/50 transition-colors print:bg-white"
                              >
                                <td className="py-3 px-4 font-extrabold text-slate-900 text-md print:text-black">
                                  {asgn.teacherName}
                                </td>
                                <td className="py-3 px-4">
                                  <span className={`text-[10px] px-1.5 py-0.5 rounded border font-bold ${getConstraintBadgeStyle(constraint)}`}>
                                    {getConstraintLabel(constraint)}
                                  </span>
                                </td>
                                <td className="py-3 px-4">
                                  <div className="flex flex-wrap gap-1.5 justify-center">
                                    {asgn.sections.length === 0 ? (
                                      <span className="text-slate-400 px-2 text-xs italic">لا توجد أفواج مسندة</span>
                                    ) : (
                                      asgn.sections.map((sec) => (
                                        <span
                                          key={sec.id}
                                          className={`inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-black rounded-lg border leading-none print:bg-zinc-100 print:text-black print:border-zinc-300 ${getStreamColor(sec.stream)}`}
                                          title={`${sec.level} • ${sec.stream}`}
                                        >
                                          {sec.name}
                                          <strong className="opacity-95 text-[10px] bg-white/60 text-slate-800 px-1 py-0.5 rounded border border-slate-200/40 font-mono">
                                            {sec.hours}س
                                          </strong>
                                        </span>
                                      ))
                                    )}
                                  </div>
                                </td>
                                <td className="py-3 px-4 text-center font-bold text-slate-500 print:text-black">
                                  {asgn.sections.length} أفواج
                                </td>
                                <td className="py-3 px-4 text-center">
                                  <span className={`text-xs sm:text-sm font-extrabold font-mono px-2 py-0.5 rounded ${
                                    Math.abs(asgn.totalHours - selectedProposal.stats.avgHours) > 2.5
                                      ? 'text-amber-800 font-extrabold bg-amber-50 border border-amber-200/60'
                                      : 'text-emerald-800 font-bold bg-emerald-50 border border-emerald-200/60'
                                  } print:bg-zinc-200 print:text-black px-2.5 rounded-full`}>
                                    {asgn.totalHours} ساعة
                                  </span>
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>



                    {/* SIGNATURE SECTION (Visible in printing only) */}
                    <div className="hidden print:block mt-12 pt-6">
                      <div className="text-center font-bold text-xs mb-8 text-zinc-650">
                        * تم التدقيق الإلكتروني في الأنصبة الزمنية والمعايير التربوية عبر المنصة الذكية للإسناد لثانوية محمد بوضياف.
                      </div>
                      <div className="grid grid-cols-3 gap-6 text-center text-xs font-bold text-zinc-900">
                        <div className="border border-zinc-300 p-4 rounded-lg flex flex-col justify-between h-28">
                          <p className="underline flex items-center justify-center gap-1">
                            <FileSignature className="h-3.5 w-3.5" />
                            إمضاء الناظر / الأستاذ المنسق
                          </p>
                          <p className="text-[10px] text-zinc-400">التاريخ: .... / .... / 2026</p>
                        </div>
                        <div className="border border-zinc-300 p-4 rounded-lg flex flex-col justify-between h-28">
                          <p className="underline flex items-center justify-center gap-1">
                            <UserCheck className="h-3.5 w-3.5" />
                            مدير ثانوية محمد بوضياف
                          </p>
                          <p className="text-[10px] text-zinc-400">التوقيع والختم الرسمي للمؤسسة</p>
                        </div>
                        <div className="border border-zinc-300 p-4 rounded-lg flex flex-col justify-between h-28">
                          <p className="underline flex items-center justify-center gap-1">
                            <Calendar className="h-3.5 w-3.5" />
                            مفتش التربية الوطنية للمادة
                          </p>
                          <p className="text-[10px] text-zinc-405 italic">تأشيرة ومصادقة المفتشية العليا</p>
                        </div>
                      </div>

                      {/* Footer administrative watermark */}
                      <div className="mt-12 text-center text-[10px] text-zinc-400 border-t border-zinc-200 pt-3">
                        منصة الإسناد التربوي الذكية • المادة: {subjectName} • ثانوية محمد بوضياف • إعداد الأستاذ يوسف
                      </div>
                    </div>

                  </div>
                )}

              </div>
            )}

          </div>

        </div>
      </main>

      {/* FOOTER BAR (Hidden in print) */}
      <footer className="no-print bg-white border-t border-slate-200 py-6 text-center mt-12 text-xs text-slate-500">
        <div className="max-w-7xl mx-auto px-4 flex flex-col sm:flex-row items-center justify-between gap-4">
          <p className="font-semibold text-slate-600">
            جميع الحقوق محفوظة © {new Date().getFullYear()} ثانوية محمد بوضياف.
          </p>
          <div className="flex items-center gap-1.5 font-extrabold text-indigo-700 text-[13px]">
            <span>المنصة الذكية للإسناد التربوي لقسم الخدمات الإدارية</span>
            <span className="text-slate-300">•</span>
            <span>إعداد الأستاذ يوسف</span>
          </div>
        </div>
      </footer>

      {/* Dynamic Printing & Preview Modal ( Algerian Administrative Style ) */}
      {showPreviewModal && selectedProposal && (
        <div className="fixed inset-0 z-50 overflow-y-auto no-print bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl w-full max-w-4xl shadow-xl border border-slate-200 overflow-hidden flex flex-col max-h-[90vh]">
            
            {/* Modal Header */}
            <div className="bg-slate-900 text-white p-4 flex items-center justify-between">
              <button
                onClick={() => setShowPreviewModal(false)}
                className="text-slate-400 hover:text-white bg-slate-800 p-1.5 rounded-lg transition"
              >
                <X className="h-4 w-4" />
              </button>
              <div className="flex items-center gap-2">
                <Printer className="h-5 w-5 text-indigo-400" />
                <h3 className="font-black text-md">معاينة وتكييف وثيقة الإسناد الإدارية</h3>
              </div>
            </div>

            {/* Modal Content / Controls & Template checking Alert */}
            <div className="p-5 overflow-y-auto space-y-4 text-right scrollbar-custom bg-slate-50/50 flex-1">
              
              {/* Mandatory Alert / Notification of template file not found */}
              <div className="bg-amber-50 border border-amber-200 rounded-xl p-4 flex gap-3 text-right">
                <AlertCircle className="h-5 w-5 text-amber-600 shrink-0 mt-0.5" />
                <div className="text-xs text-amber-900 space-y-1">
                  <p className="font-black text-amber-950">تنبيه هام وملاحظة إدارية:</p>
                  <p className="leading-relaxed">
                    ملف قالب الإسناد الملحق مسبقاً (.xlsx / Word) <strong>غير موجود حالياً</strong> في الذاكرة النشطة أو المجلد المحلي لبيئة النظام.
                  </p>
                  <p className="text-[11px] text-amber-800 font-bold">
                    * تم تطبيق بديل المعاينة الإلكتروني القابل للتخصيص الفوري لثانوية محمد بوضياف لملء البيانات بذكاء حسب تحديدك وطباعتها بنجاح.
                  </p>
                </div>
              </div>

              {/* Selector form */}
              <div className="bg-white p-3.5 rounded-xl border border-slate-200/60 shadow-xs space-y-2">
                <label className="block text-[11px] font-black text-slate-700">اختر نوع بطاقة الإسناد أو المستند لملئه ببيانات المقترح المختار:</label>
                <div className="grid grid-cols-1 gap-2">
                  <select
                    value={selectedPreviewTeacherId}
                    onChange={(e) => setSelectedPreviewTeacherId(e.target.value)}
                    className="w-full bg-slate-50 border border-slate-300 rounded-lg py-2 px-3 text-xs text-right focus:outline-none focus:ring-1 focus:ring-indigo-500 font-bold cursor-pointer text-slate-800"
                  >
                    <option value="all">📊 جدول الإسناد الجماعي الكامل لمادة {subjectName} (ثانوية محمد بوضياف)</option>
                    {selectedProposal.assignments.map(asgn => (
                      <option key={asgn.teacherId} value={asgn.teacherId}>
                        👤 بطاقة الإسناد الفردية للأستاذ(ة): {asgn.teacherName} ({asgn.totalHours}س، {asgn.sections.length} تفويج)
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              {/* Printable Area Wrapper */}
              <div id="printable-template-card" className="bg-white border border-slate-300 rounded-xl p-6 shadow-sm print-card-shadow relative min-h-[500px]">
                
                {/* Official Header */}
                <div className="border-b-2 border-slate-900 pb-5 mb-5">
                  <div className="text-center font-bold text-xs space-y-1 mb-4 text-slate-900 leading-normal">
                    <p className="text-[13px] font-black tracking-wide">الجمهورية الجزائرية الديمقراطية الشعبية</p>
                    <p className="text-[11px] font-extrabold font-sans">وزارة التربية الوطنية</p>
                    <p className="text-[10px] text-slate-700 font-sans">مديرية التربية لولاية الجزائر - ثانوية محمد بوضياف</p>
                  </div>
                  
                  {/* Logo and Date row */}
                  <div className="flex items-center justify-between gap-4">
                    <div className="text-right text-[10px] text-slate-600 font-sans space-y-0.5">
                      <p>المادة: <span className="font-extrabold text-slate-900">{subjectName}</span></p>
                      <p>السنة الدراسية: <span className="font-extrabold text-slate-900">2026/2025</span></p>
                      <p>تاريخ الاستخراج: <span className="font-extrabold text-slate-900">{new Date().toLocaleDateString('ar-DZ')}</span></p>
                    </div>
                    
                    {/* Official Stamp/Logo */}
                    <div className="flex flex-col items-center">
                      <img
                        src="/شفافة ثانوية محمد بوضياف (1).png"
                        alt="شعار ثانوية محمد بوضياف"
                        referrerPolicy="no-referrer"
                        className="h-14 w-auto object-contain"
                        onError={(e) => {
                          e.currentTarget.style.display = 'none';
                        }}
                      />
                      <span className="text-[9px] text-slate-400 font-bold mt-1">ثانوية محمد بوضياف</span>
                    </div>

                    <div className="text-left text-[10px] text-slate-600 font-sans space-y-0.5">
                      <p>المعامل: <span className="font-extrabold text-slate-900">{coefficient}</span></p>
                      <p>نصاب المادة الافتراضي: <span className="font-extrabold text-slate-900 font-mono">18س</span></p>
                    </div>
                  </div>
                </div>

                {/* Main Content Area based on Selection */}
                {selectedPreviewTeacherId === 'all' ? (
                  /* Collective View Template */
                  <div className="space-y-4">
                    <div className="text-center">
                      <h4 className="text-md font-black text-slate-900 underline underline-offset-4 decoration-2">
                        جدول الإسناد التربوي الموحد لأساتذة مادة {subjectName}
                      </h4>
                      <p className="text-[10px] text-slate-500 mt-1">توزيع الأنصبة والأفواج التربوية للسنة الثالثة والثانية والأولى ثانوي</p>
                    </div>

                    <div className="overflow-x-auto border border-slate-300 rounded-lg">
                      <table className="w-full text-right border-collapse text-xs">
                        <thead>
                          <tr className="bg-slate-100 text-slate-800 border-b border-slate-300 font-black">
                            <th className="py-2 px-3 border-l border-slate-300">اسم الأستاذ المدرس</th>
                            <th className="py-2 px-3 border-l border-slate-300 text-center">القيد المطبق</th>
                            <th className="py-2 px-3 border-l border-slate-300 text-center">المستويات والأفواج المسندة</th>
                            <th className="py-2 px-3 border-l border-slate-300 text-center">الأقسام</th>
                            <th className="py-2 px-3 text-center">إجمالي الساعات</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200">
                          {selectedProposal.assignments.map((asgn) => {
                            const origTeacher = teachers.find(t => t.id === asgn.teacherId);
                            const constraint = origTeacher ? origTeacher.constraint : 'none';
                            return (
                              <tr key={asgn.teacherId} className="hover:bg-slate-50/40">
                                <td className="py-2 px-3 border-l border-slate-200 font-black text-slate-900 text-sm">
                                  {asgn.teacherName}
                                </td>
                                <td className="py-2 px-3 border-l border-slate-200 text-center">
                                  <span className="text-[10px] px-1.5 py-0.5 rounded border font-bold bg-slate-50 text-slate-700">
                                    {getConstraintLabel(constraint)}
                                  </span>
                                </td>
                                <td className="py-2 px-3 border-l border-slate-200">
                                  <div className="flex flex-wrap gap-1 justify-center">
                                    {asgn.sections.map(sec => (
                                      <span key={sec.id} className="inline-block bg-slate-100 text-slate-850 px-1.5 py-0.5 rounded border border-slate-200 text-[10px] font-black">
                                        {sec.name} ({sec.hours}س)
                                      </span>
                                    ))}
                                  </div>
                                </td>
                                <td className="py-2 px-3 border-l text-center font-bold text-slate-600">
                                  {asgn.sections.length} أفواج
                                </td>
                                <td className="py-2 px-3 text-center font-mono font-black text-indigo-700 bg-slate-50/35">
                                  {asgn.totalHours} ساعة
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  </div>
                ) : (
                  /* Individual Card View Template */
                  (() => {
                    const asgn = selectedProposal.assignments.find(a => a.teacherId === selectedPreviewTeacherId);
                    if (!asgn) return <p className="text-center text-xs text-red-500">الأستاذ غير موجود.</p>;
                    const origTeacher = teachers.find(t => t.id === asgn.teacherId);
                    const constraint = origTeacher ? origTeacher.constraint : 'none';
                    const uniqueLevels = Array.from(new Set(asgn.sections.map(s => s.level)));
                    
                    return (
                      <div className="space-y-6">
                        <div className="text-center">
                          <h4 className="text-md font-black text-slate-900 underline underline-offset-4 decoration-2 tracking-wide text-sm sm:text-lg">
                            بطاقة إسناد المناصب والأنصبة البيداغوجية الفردية
                          </h4>
                          <p className="text-[10px] text-slate-500 mt-1">الوثيقة الرسمية المكلفة بالتدريس والتفويج الأسبوعي للموسم التربوي</p>
                        </div>

                        {/* Teacher basic info card grid */}
                        <div className="grid grid-cols-2 gap-4 bg-slate-50/80 p-4 rounded-xl border border-slate-350/50 text-xs">
                          <div className="space-y-1.5">
                            <p className="text-slate-600">اسم الأستاذ الكامل: <strong className="text-slate-900 text-sm font-black">{asgn.teacherName}</strong></p>
                            <p className="text-slate-600">المادة الدراسية: <strong className="text-slate-900 font-bold">{subjectName} (معامل {coefficient})</strong></p>
                            <p className="text-slate-600 font-sans">المستويات المسندة مسبقاً: <strong className="text-slate-900 font-bold">{uniqueLevels.map(lvl => lvl === '3AS' ? 'سنة ثالثة (بكالوريا)' : lvl === '2AS' ? 'سنة ثانية ثانوي' : 'سنة أولى ثانوي').join(' + ')}</strong></p>
                          </div>
                          <div className="space-y-1.5 border-r border-slate-300 pr-4">
                            <p className="text-slate-600 font-bold text-indigo-850">القيد البيداغوجي الفردي: <span className="px-2 py-0.5 rounded border border-indigo-200 bg-indigo-50 text-indigo-700 font-black">{getConstraintLabel(constraint)}</span></p>
                            <p className="text-slate-600">عدد الأفواج الكلي: <strong className="text-slate-900 font-bold">{asgn.sections.length} أفواج بيداغوجية</strong></p>
                            <p className="text-slate-600 font-bold text-emerald-850">الحجم الساعي الإجمالي: <span className="px-2.5 py-0.5 rounded-full bg-emerald-100 text-emerald-800 text-xs font-black">{asgn.totalHours} ساعة أسبوعية</span></p>
                          </div>
                        </div>

                        {/* Assigned Sections Table */}
                        <div className="space-y-2">
                          <p className="text-xs font-black text-slate-800 underline">تفاصيل تفويج الأقسام الساعية للأستاذ:</p>
                          <div className="overflow-x-auto border border-slate-300 rounded-lg">
                            <table className="w-full text-right border-collapse text-xs">
                              <thead>
                                <tr className="bg-slate-100 text-slate-800 border-b border-slate-300 font-black">
                                  <th className="py-2 px-3 border-l border-slate-200 text-center">الرقم</th>
                                  <th className="py-2 px-3 border-l border-slate-200">القسم التربوي المسند</th>
                                  <th className="py-2 px-3 border-l border-slate-200 text-center">المستوى</th>
                                  <th className="py-2 px-3 border-l border-slate-200 text-center">الشعبة / التخصص</th>
                                  <th className="py-2 px-3 text-center">الحجم الساعي للأستاذ</th>
                                </tr>
                              </thead>
                              <tbody className="divide-y divide-slate-200 bg-white font-sans">
                                {asgn.sections.length === 0 ? (
                                  <tr>
                                    <td colSpan={5} className="py-4 text-center text-slate-400 italic font-sans text-xs">لا توجد أقسام مسندة لهذا الأستاذ بموجب هذا المقترح</td>
                                  </tr>
                                ) : (
                                  asgn.sections.map((sec, sIdx) => (
                                    <tr key={sec.id} className="hover:bg-slate-50/10">
                                      <td className="py-2 px-3 border-l border-slate-200 text-center font-mono text-slate-500 font-bold">{sIdx + 1}</td>
                                      <td className="py-2 px-3 border-l border-slate-200 font-black text-slate-800 text-sm">{sec.name}</td>
                                      <td className="py-2 px-3 border-l border-slate-200 text-center font-bold">
                                        {sec.level === '3AS' ? '3 ثانوي (نهائي)' : sec.level === '2AS' ? '2 ثانوي' : '1 ثانوي'}
                                      </td>
                                      <td className="py-2 px-3 border-l border-slate-200 text-center text-slate-600 font-black">{sec.stream}</td>
                                      <td className="py-2 px-3 text-center font-mono font-black text-slate-900 bg-slate-50/50">{sec.hours} ساعة</td>
                                    </tr>
                                  ))
                                )}
                              </tbody>
                            </table>
                          </div>
                        </div>
                      </div>
                    );
                  })()
                )}

                {/* Signature Block (Standard Algeria Style) */}
                <div className="mt-8 pt-4 border-t-2 border-slate-300 grid grid-cols-3 gap-4 text-center text-[11px] font-black text-slate-900 leading-normal font-sans">
                  <div className="border border-slate-200 p-2.5 rounded-lg flex flex-col justify-between h-24 bg-white">
                    <p className="underline flex items-center justify-center gap-1 text-[11px]">
                      <FileSignature className="h-3.5 w-3.5" />
                      توقيع الأستاذ(ة) المعني
                    </p>
                    <p className="text-[9px] text-slate-400 font-normal">تأجيل أو قبول بالتوقيع</p>
                  </div>
                  <div className="border border-slate-200 p-2.5 rounded-lg flex flex-col justify-between h-24 bg-white">
                    <p className="underline flex items-center justify-center gap-1 text-[11px]">
                      <UserCheck className="h-3.5 w-3.5" />
                      مدير ثانوية محمد بوضياف
                    </p>
                    <p className="text-[9px] text-slate-400 font-normal">الإمضاء والختم الرسمي للمؤسسة</p>
                  </div>
                  <div className="border border-slate-200 p-2.5 rounded-lg flex flex-col justify-between h-24 bg-white">
                    <p className="underline flex items-center justify-center gap-1 text-[11px]">
                      <Calendar className="h-3.5 w-3.5" />
                      مصادقة مفتش المادة
                    </p>
                    <p className="text-[9px] text-slate-400 font-normal">تأشيرة المفتشية العليا للمادة</p>
                  </div>
                </div>

                {/* Administrative Footnote Watermark */}
                <div className="mt-6 pt-3 border-t border-slate-200 text-center text-[9px] text-slate-400 font-sans">
                  منصة الإسناد التربوي الذكية • المادة: {subjectName} • ثانوية محمد بوضياف • إعداد الأستاذ يوسف • السنة الدراسية 2026/2025
                </div>

              </div>
              
            </div>

            {/* Modal Actions */}
            <div className="bg-slate-100 p-4 border-t border-slate-200 flex items-center justify-between no-print font-sans">
              <button
                onClick={() => setShowPreviewModal(false)}
                className="py-1.5 px-4 font-bold border border-slate-350 text-slate-705 hover:bg-slate-200 rounded-lg transition text-xs cursor-pointer bg-white text-slate-700"
              >
                إغلاق المعاينة
              </button>
              <button
                onClick={() => window.print()}
                className="py-1.5 px-5 font-black bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg transition hover:shadow-md active:scale-95 flex items-center gap-2 text-xs cursor-pointer shadow-indigo-150 shadow-sm"
              >
                <Printer className="h-4 w-4" />
                تأكيد وطباعة الوثيقة الحالية 🖨️
              </button>
            </div>

          </div>
        </div>
      )}

      {/* Excel Real Extraction Data Audit JSON Inspector Modal */}
      {showAuditJson && excelAuditReport && (
        <div className="fixed inset-0 bg-slate-900/80 backdrop-blur-xs z-50 flex items-center justify-center p-4">
          <div className="bg-slate-950 border border-slate-800 rounded-2xl w-full max-w-2xl max-h-[85vh] flex flex-col shadow-2xl overflow-hidden text-right leading-relaxed">
            {/* Modal Header */}
            <div className="bg-slate-900 border-b border-slate-800 p-4 flex items-center justify-between">
              <button 
                onClick={() => setShowAuditJson(false)} 
                className="text-slate-400 hover:text-white px-3 py-1 bg-slate-800 hover:bg-slate-700 rounded-lg text-xs cursor-pointer transition font-bold"
              >
                إغلاق ✕
              </button>
              <div className="flex items-center gap-2">
                <span className="p-1 bg-emerald-500/10 text-emerald-400 rounded">
                  <FileSpreadsheet className="h-4 w-4" />
                </span>
                <span className="font-black text-xs text-slate-100">البيانات الحقيقية المستخرجة (Assignment Matrix JSON)</span>
              </div>
            </div>

            {/* Modal Body */}
            <div className="p-5 overflow-y-auto space-y-4 flex-1">
              <p className="text-xs text-slate-400">
                هذه هي حزمة البيانات والـ Matrix الكاملة التي تم استخراجها والتقاطها فعلياً من ملف Excel المرفوع عبر الـ Parser المخصص:
              </p>

              <div className="bg-slate-900 rounded-xl overflow-hidden border border-slate-850 p-4 text-[11px] font-mono text-emerald-400 text-left" style={{ direction: 'ltr' }}>
                <pre className="whitespace-pre-wrap overflow-x-auto select-all max-h-[50vh]">
                  {JSON.stringify({
                    subject: excelAuditReport.detectedSubject,
                    sheetName: excelAuditReport.sheetName,
                    teachersRow: excelAuditReport.teachersRowIdx,
                    classesColumn: excelAuditReport.classesColLetter,
                    hoursColumn: excelAuditReport.hoursColLetter,
                    teachers: teachers.map(t => ({ name: t.name, maxSections: t.maxSections })),
                    classes: sections.map(s => ({ name: s.name, hours: s.hours })),
                    first5DetectedAssignments: excelAuditReport.sampleAssignments
                  }, null, 2)}
                </pre>
              </div>
            </div>

            {/* Modal Footer */}
            <div className="bg-slate-900/50 p-3 px-5 border-t border-slate-800 flex justify-between items-center text-[10px] text-slate-500">
              <span>* يمكنك نسخ هذا الكود البرمجي لتوثيقه أو مطابقتة يدوياً</span>
              <button 
                onClick={() => {
                  navigator.clipboard.writeText(JSON.stringify({
                    subject: excelAuditReport.detectedSubject,
                    teachersRow: excelAuditReport.teachersRowIdx,
                    classesColumn: excelAuditReport.classesColLetter,
                    hoursColumn: excelAuditReport.hoursColLetter,
                    teachers: teachers.map(t => ({ name: t.name, maxSections: t.maxSections })),
                    classes: sections.map(s => ({ name: s.name, hours: s.hours })),
                    first5DetectedAssignments: excelAuditReport.sampleAssignments
                  }, null, 2));
                  triggerToast('تم نسخ كود الـ JSON بنجاح!', 'success');
                }}
                className="py-1 px-3.5 bg-emerald-600 hover:bg-emerald-700 text-white font-bold rounded-lg transition text-xs cursor-pointer flex items-center gap-1.5 animate-pulse"
              >
                نسخ الـ JSON كامل 📋
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
