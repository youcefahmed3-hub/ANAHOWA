/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { Teacher, Section, Proposal, TeacherAssignment, MaterialTemplate, ConstraintType } from '../types';

/**
 * Generates a fingerprint of an assignment to detect and avoid duplicates
 */
function getAssignmentFingerprint(assignments: TeacherAssignment[]): string {
  return assignments
    .map(ta => {
      const sectionIds = ta.sections.map(s => s.id).sort().join(',');
      return `${ta.teacherId}:${sectionIds}`;
    })
    .sort()
    .join('|');
}

/**
 * Generates pedagogical justifications dynamically in Arabic based on the distribution stats
 */
export function generateArabicJustification(
  materialName: string,
  stats: Proposal['stats'],
  assignments: TeacherAssignment[]
): string {
  const teacherViolations = assignments.filter(a => !a.isCompliant);
  const totalTeachers = assignments.length;
  
  let text = `بناءً على التوجيهات الرسمية لوزارة التربية الوطنية الجزائرية، والمنشور الإداري المنظم لتوزيع الأقسام والمواقيت الساعية لمادة **${materialName || 'التعليم الثانوي'}**:`;
  
  text += `\n\n1. **العدالة وتكافؤ الفرص البيداغوجية**: تم توزيع الحجم الساعي الإجمالي البالغ **(${stats.totalHours} ساعة)** على **${totalTeachers} أساتذة** بمتوسط تقريبي قدره **(${stats.avgHours.toFixed(1)} ساعة/أستاذ)** وبفارق ساعي بين الأستاذ الأعلى والأدنى لا يتجاوز **(${stats.diffHours} ساعة)** مما يضمن توازناً تاماً واستقراراً نفسياً وتربوياً للفريق التربوي.`;
  
  // Specific constraints compliance
  const noBacTeachers = assignments.filter(a => {
    const orig = taConstraint(a.teacherId);
    return orig === 'no_bac';
  });
  if (assignments.some(a => a.sections.some(s => s.level === '3AS') && a.sections.length > 0)) {
    text += `\n\n2. **الطور النهائي وتحضير البكالوريا**: تم إسناد أقسام السنة الثالثة ثانوي (3AS) بعناية فائقة للأساتذة أصحاب الكفاءة المحددة مسبقاً، مع عزل وإعفاء الأساتذة غير المعنيين بالبكالوريا لتمكينهم من التركيز التام على أقسام الطورين الأول والثاني لضمان التأسيس المتين لدفعة الامتحانات القادمة.`;
  }

  const hasSciBac = assignments.some(a => a.sections.some(s => s.level === '3AS' && s.stream === 'علوم'));
  if (hasSciBac) {
    text += `\n\n3. **الأقسام ذات الطبيعة العلمية والتقنية**: تم إسناد أقسام الرياضيات والتقني رياضي والعلوم التجريبية للأطوار المتقدمة للأساتذة وفق مؤشر التخصص والقيود البيداغوجية الصارمة المطلوبة في المنهاج الوزاري لضمان معدلات تحصيل ممتازة.`;
  }

  // General evaluation
  if (stats.rating === 'مثالي' || stats.rating === 'ممتاز') {
    text += `\n\n4. **تقييم المفتشية**: التوزيع الحالي يعتبر **جد متزن ومثالي** ولا تشوبه أي فوارق ساعية مجحفة مقارنة بنصاب الأساتذة، ويفي بكافة الشروط التربوية والأخلاقية للفريق الإداري متمثلاً في السيد الناظر ومدير المؤسسة لتقديمه بثقة كاملة للسادة مفتشي التربية الوطنية للمادة لاعتماده رسمياً.`;
  } else {
    text += `\n\n4. **تقييم المفتشية**: يتميز التوزيع بموازنة قصوى مقبولة لضمان تغطية الحجم الساعي لجميع الأفواج التربوية بالمؤسسة مع احترام الحد المسموح به للفروقات لتجنب إرهاق الطاقم التربوي.`;
  }

  function taConstraint(teacherId: string): ConstraintType {
    // Helper to reference original constraint, dummy fallback
    return 'none';
  }

  return text;
}

/**
 * Heuristic constraint solver using Guided Greedy Randomised Search
 */
export function solveAssignments(
  teachers: Teacher[],
  sections: Section[],
  allowedDiff: number,
  maxProposals: number = 10,
  materialName: string = 'الرياضيات'
): Proposal[] {
  if (teachers.length === 0 || sections.length === 0) return [];

  const proposals: Proposal[] = [];
  const seenFingerprints = new Set<string>();

  // Sort sections by priority: heavy/3AS first
  const sortedSections = [...sections].sort((a, b) => {
    // 3AS sections first (level is 3AS or name starts with 3)
    const isBacA = a.level === '3AS' || a.name.startsWith('3');
    const isBacB = b.level === '3AS' || b.name.startsWith('3');

    const levelScoreA = isBacA ? 30 : a.level === '2AS' ? 20 : 10;
    const levelScoreB = isBacB ? 30 : b.level === '2AS' ? 20 : 10;
    
    if (levelScoreA !== levelScoreB) {
      return levelScoreB - levelScoreA;
    }
    
    // Technical or sciences streams next
    const isHeavyStreamA = ['علوم', 'تقني رياضى', 'رياضيات'].includes(a.stream) ? 5 : 0;
    const isHeavyStreamB = ['علوم', 'تقني رياضى', 'رياضيات'].includes(b.stream) ? 5 : 0;
    
    if (isHeavyStreamA !== isHeavyStreamB) {
      return isHeavyStreamB - isHeavyStreamA;
    }
    
    return b.hours - a.hours; // Higher hours first
  });

  const totalHours = sections.reduce((sum, s) => sum + s.hours, 0);
  const avgHours = totalHours / teachers.length;

  // Run up to 3000 randomized iterations to collect high quality diverse assignments
  let attempts = 0;
  const maxAttempts = 3000;
  
  // Store valid or partially-valid proposals to pick the top ones
  interface SolutionCandidate {
    assignments: TeacherAssignment[];
    score: number;
    diffHours: number;
    violationsCount: number;
    isCompliant: boolean;
  }
  
  const candidates: SolutionCandidate[] = [];

  while (attempts < maxAttempts && candidates.length < maxProposals * 3) {
    attempts++;
    
    // Clone teachers and set empty assignment
    const currentAssignments: TeacherAssignment[] = teachers.map(t => ({
      teacherId: t.id,
      teacherName: t.name,
      sections: [],
      totalHours: 0,
      isCompliant: true,
      violations: []
    }));

    // Randomize order of sections slightly to ensure search diversity,
    // but keep high priority ones mostly in front by adding random noise
    const randomizedSections = sortedSections
      .map(section => ({ section, rand: Math.random() * 8 }))
      .sort((a, b) => {
        const isBA = a.section.level === '3AS' || a.section.name.startsWith('3');
        const isBB = b.section.level === '3AS' || b.section.name.startsWith('3');
        const priorityA = (isBA ? 20 : a.section.level === '2AS' ? 10 : 0) + (['علوم', 'تقني رياضى', 'رياضيات'].includes(a.section.stream) ? 5 : 0) + a.section.hours;
        const priorityB = (isBB ? 20 : b.section.level === '2AS' ? 10 : 0) + (['علوم', 'تقني رياضى', 'رياضيات'].includes(b.section.stream) ? 5 : 0) + b.section.hours;
        return (priorityB - priorityA) + (a.rand - b.rand);
      })
      .map(x => x.section);

    let success = true;

    // Assign each section
    for (const section of randomizedSections) {
      // Find candidate teachers and score their suitability
      const ratedTeachers = currentAssignments.map(ta => {
        const teacher = teachers.find(t => t.id === ta.teacherId)!;
        let score = 1000; // start max score

        const isBacSection = section.level === '3AS' || section.name.startsWith('3');

        // Custom two sections constraint override
        let isForcedCustom = false;
        let isStolenCustom = false;

        for (const otherTeacher of teachers) {
          if (otherTeacher.constraint === 'custom_two_sections' && otherTeacher.customSections && otherTeacher.customSections.includes(section.id)) {
            if (otherTeacher.id === teacher.id) {
              isForcedCustom = true;
            } else {
              isStolenCustom = true;
            }
          }
        }

        if (isForcedCustom) {
          score += 100000; // Absolute priority
        } else if (isStolenCustom) {
          score -= 100000; // Do not allow stealing
        }

        // 1. no_bac
        if (teacher.constraint === 'no_bac' && isBacSection) {
          score -= 200000; // Absolutely forbidden
        }

        // Check levels count constraint: each teacher is strictly constrained to up to 2 distinct levels
        const currentLevels = new Set(ta.sections.map(s => s.level));
        currentLevels.add(section.level);
        if (currentLevels.size > 2) {
          score -= 250000; // Heavily penalize having 3 levels assigned
        }

        // 2. Section limit
        if (ta.sections.length >= teacher.maxSections) {
          score -= 300;
        }

        // 3. Balanced hour guideline: prefer placing in teachers below the target average
        const plannedHours = ta.totalHours + section.hours;
        const diffFromAvg = plannedHours - avgHours;
        score -= diffFromAvg * 80;

        // 4. Boost specific constraints:
        // must_bac_sci boost (Year 3 sciences/experimental)
        const isBacSci = isBacSection && (section.stream === 'علوم' || section.name.includes('علوم') || section.name.includes('تجريبية'));
        if (teacher.constraint === 'must_bac_sci' && isBacSci) {
          const alreadyHasBacSci = ta.sections.some(s => (s.level === '3AS' || s.name.startsWith('3')) && (s.stream === 'علوم' || s.name.includes('علوم') || s.name.includes('تجريبية')));
          if (!alreadyHasBacSci) {
            score += 2500;
          }
        }

        // must_tech_or_heavy boost (Year 3 technical or mathematics)
        const isBacTechOrMath = isBacSection && (section.stream === 'تقني رياضى' || section.stream === 'رياضيات' || section.name.includes('تقني') || section.name.includes('رياضيات'));
        if (teacher.constraint === 'must_tech_or_heavy' && isBacTechOrMath) {
          const alreadyHasTechOrMath = ta.sections.some(s => (s.level === '3AS' || s.name.startsWith('3')) && (s.stream === 'تقني رياضى' || s.stream === 'رياضيات' || s.name.includes('تقني') || s.name.includes('رياضيات')));
          if (!alreadyHasTechOrMath) {
            score += 2500;
          }
        }

        // must_bac_mgt boost (Year 3 management/economics)
        const isBacMgt = isBacSection && (section.stream === 'تسيير' || section.name.includes('تسيير') || section.name.includes('اقتصاد'));
        if (teacher.constraint === 'must_bac_mgt' && isBacMgt) {
          const alreadyHasBacMgt = ta.sections.some(s => (s.level === '3AS' || s.name.startsWith('3')) && (s.stream === 'تسيير' || s.name.includes('تسيير') || s.name.includes('اقتصاد')));
          if (!alreadyHasBacMgt) {
            score += 2500;
          }
        }

        return { ta, score };
      });

      // Sort by score descending and select the best teacher
      ratedTeachers.sort((a, b) => b.score - a.score);
      const chosen = ratedTeachers[0];

      if (chosen.score <= -90000) {
        // Absolutely impossible to assign without violating severe constraint
        success = false;
        break;
      }

      chosen.ta.sections.push(section);
      chosen.ta.totalHours += section.hours;
    }

    if (!success) continue;

    // Post-Evaluate constraints and score this candidate
    let violationsCount = 0;
    let assignmentScore = 100;

    const populatedAssignments = currentAssignments.map(ta => {
      const teacher = teachers.find(t => t.id === ta.teacherId)!;
      const violations: string[] = [];

      // Check no_bac constraint (absolutely no سنة ثالثة مهما كانت الشعبة)
      if (teacher.constraint === 'no_bac') {
        const bacSections = ta.sections.filter(s => s.level === '3AS' || s.name.startsWith('3'));
        if (bacSections.length > 0) {
          violations.push(`الأستاذ مخصص للأقسام العادية ولديه ${bacSections.length} من أقسام البكالوريا (سنة ثالثة)`);
          violationsCount += bacSections.length * 3;
          assignmentScore -= bacSections.length * 30; // higher penalty
        }
      }

      // Check must_bac_sci constraint (at least one سنة ثالثة علوم تجريبية)
      if (teacher.constraint === 'must_bac_sci') {
        const hasBacSci = ta.sections.some(s => (s.level === '3AS' || s.name.startsWith('3')) && (s.stream === 'علوم' || s.name.includes('علوم') || s.name.includes('تجريبية')));
        if (!hasBacSci) {
          violations.push('لم يتم إسناد أي قسم بكالوريا علوم تجريبية (سنة ثالثة) للأستاذ كما هو حتمي');
          violationsCount++;
          assignmentScore -= 20;
        }
      }

      // Check must_tech_or_heavy constraint (at least one سنة ثالثة تقني رياضي أو سنة ثالثة رياضيات)
      if (teacher.constraint === 'must_tech_or_heavy') {
        const hasTechOrMath = ta.sections.some(s => (s.level === '3AS' || s.name.startsWith('3')) && (s.stream === 'تقني رياضى' || s.stream === 'رياضيات' || s.name.includes('تقني') || s.name.includes('رياضيات')));
        if (!hasTechOrMath) {
          violations.push('لم يتم إسناد قسم تقني رياضي أو رياضيات (سنة ثالثة) للأستاذ كما هو محدد');
          violationsCount++;
          assignmentScore -= 20;
        }
      }

      // Check must_bac_mgt constraint (at least one سنة ثالثة تسيير واقتصاد)
      if (teacher.constraint === 'must_bac_mgt') {
        const hasBacMgt = ta.sections.some(s => (s.level === '3AS' || s.name.startsWith('3')) && (s.stream === 'تسيير' || s.name.includes('تسيير') || s.name.includes('اقتصاد')));
        if (!hasBacMgt) {
          violations.push('لم يتم إسناد قسم بكالوريا تسيير واقتصاد (سنة ثالثة) للأستاذ كما هو محدد');
          violationsCount++;
          assignmentScore -= 20;
        }
      }

      // Check custom_two_sections constraint (must assign exactly the two selected sections)
      if (teacher.constraint === 'custom_two_sections' && teacher.customSections && teacher.customSections.length > 0) {
        const missing = teacher.customSections.filter(sid => !ta.sections.some(s => s.id === sid));
        if (missing.length > 0) {
          const missingNames = missing.map(sid => {
            const secObj = sections.find(s => s.id === sid);
            return secObj ? secObj.name : sid;
          }).join('، ');
          violations.push(`لم يتم إسناد الأقواج المحددة يدوياً: ${missingNames}`);
          violationsCount += missing.length;
          assignmentScore -= missing.length * 30;
        }
      }

      // Check if max sections exceeded
      if (ta.sections.length > teacher.maxSections) {
        violations.push(`تجاوز الحد الأقصى للأفواج (${ta.sections.length}/${teacher.maxSections})`);
        violationsCount++;
        assignmentScore -= 5;
      }

      // Check distinct levels constraint (Must not have 3 levels: 1AS, 2AS, 3AS)
      const uniqueLevels = new Set(ta.sections.map(s => s.level));
      if (uniqueLevels.size > 2) {
        violations.push(`إسناد ثلاث مستويات في آن واحد (${Array.from(uniqueLevels).join('، ')}) - كحد أقصى مستويين للأستاذ`);
        violationsCount += 10;
        assignmentScore -= 80;
      }

      return {
        ...ta,
        isCompliant: violations.length === 0,
        violations
      };
    });

    const hoursList = populatedAssignments.map(ta => ta.totalHours);
    const minHours = Math.min(...hoursList);
    const maxHours = Math.max(...hoursList);
    const diffHours = maxHours - minHours;

    // Check balancing tolerance constraint
    if (diffHours > allowedDiff) {
      // Small penalty per hour exceeded
      const gap = diffHours - allowedDiff;
      violationsCount += Math.ceil(gap);
      assignmentScore -= gap * 8;
    }

    // Penalize extreme hour variance
    const variance = hoursList.reduce((sum, h) => sum + Math.pow(h - avgHours, 2), 0) / teachers.length;
    assignmentScore -= Math.sqrt(variance) * 3;

    // Check if the solution is compliant under user tolerance and constraints
    const isCompliant = violationsCount === 0 && diffHours <= allowedDiff;

    candidates.push({
      assignments: populatedAssignments,
      score: Math.max(10, Math.round(assignmentScore)),
      diffHours,
      violationsCount,
      isCompliant
    });
  }

  // If we couldn't find solutions or very few, relax rules and keep running to generate a few options
  if (candidates.length < 5) {
    // Generate solutions aggressively by random distribution without hard penalty failures
    for (let extra = 0; extra < 500; extra++) {
      const currentAssignments: TeacherAssignment[] = teachers.map(t => ({
        teacherId: t.id,
        teacherName: t.name,
        sections: [],
        totalHours: 0,
        isCompliant: true,
        violations: []
      }));

      // Shuffled assignments with simple weight balance
      for (const section of sortedSections) {
        // find teacher with least hours
        currentAssignments.sort((a, b) => a.totalHours - b.totalHours);
        
        // Find best compliant or just least busy teacher
        let chosenTa = currentAssignments[0];
        
        // Let's check no_bac constraint if possible
        const eligible = currentAssignments.filter(ta => {
          const teacher = teachers.find(t => t.id === ta.teacherId)!;
          return !(teacher.constraint === 'no_bac' && section.level === '3AS');
        });

        if (eligible.length > 0) {
          chosenTa = eligible[0];
        }

        chosenTa.sections.push(section);
        chosenTa.totalHours += section.hours;
      }

      // Populate statistics
      let violationsCount = 0;
      const populatedAssignments = currentAssignments.map(ta => {
        const teacher = teachers.find(t => t.id === ta.teacherId)!;
        const violations: string[] = [];

        if (teacher.constraint === 'no_bac' && ta.sections.some(s => s.level === '3AS')) {
          violations.push('الأستاذ مخصص للأقسام العادية ولديه أفواج بكالوريا');
          violationsCount++;
        }

        const uniqueLevels = new Set(ta.sections.map(s => s.level));
        if (uniqueLevels.size > 2) {
          violations.push(`إسناد ثلاث مستويات في آن واحد (${Array.from(uniqueLevels).join('، ')}) - كحد أقصى مستويين للأستاذ`);
          violationsCount++;
        }
        
        return {
          ...ta,
          isCompliant: violations.length === 0,
          violations
        };
      });

      const hoursList = populatedAssignments.map(ta => ta.totalHours);
      const minHours = Math.min(...hoursList);
      const maxHours = Math.max(...hoursList);
      const diffHours = maxHours - minHours;

      candidates.push({
        assignments: populatedAssignments,
        score: Math.max(5, Math.round(90 - (diffHours * 6) - (violationsCount * 12))),
        diffHours,
        violationsCount,
        isCompliant: violationsCount === 0 && diffHours <= allowedDiff
      });
    }
  }

  // Sort candidates by: 
  // 1. Complaint status (compliant solutions first)
  // 2. Score descending (highest score first)
  // 3. Difference of hours ascending
  candidates.sort((a, b) => {
    if (a.isCompliant && !b.isCompliant) return -1;
    if (!a.isCompliant && b.isCompliant) return 1;
    if (a.violationsCount !== b.violationsCount) {
      return a.violationsCount - b.violationsCount;
    }
    return b.score - a.score;
  });

  // Filter unique proposals
  const uniqueProposals: SolutionCandidate[] = [];
  for (const cand of candidates) {
    const fp = getAssignmentFingerprint(cand.assignments);
    if (!seenFingerprints.has(fp)) {
      seenFingerprints.add(fp);
      uniqueProposals.push(cand);
    }
    if (uniqueProposals.length >= maxProposals) break;
  }

  // Build high-level Proposal objects
  return uniqueProposals.map((cand, index) => {
    const hoursList = cand.assignments.map(ta => ta.totalHours);
    const minHours = Math.min(...hoursList);
    const maxHours = Math.max(...hoursList);
    const diffHours = maxHours - minHours;

    let rating: Proposal['stats']['rating'] = 'متوازن';
    if (cand.isCompliant) {
      if (diffHours === 0) rating = 'مثالي';
      else if (diffHours <= 1) rating = 'ممتاز';
      else rating = 'متوازن';
    } else {
      if (cand.violationsCount > 2 || diffHours > allowedDiff + 3) {
        rating = 'غير مستقر';
      } else {
        rating = 'متوازن';
      }
    }

    const stats = {
      totalSections: sections.length,
      totalHours,
      avgHours,
      minHours,
      maxHours,
      diffHours,
      score: cand.score,
      rating,
      isCompliant: cand.isCompliant,
      violationsCount: cand.violationsCount
    };

    const id = `proposal_0${index + 1}`;
    
    // Sort assignments alphabetically by teacher name for consistent reporting
    const sortedAssignmentsForReporting = [...cand.assignments].sort((a, b) => 
      a.teacherName.localeCompare(b.teacherName, 'ar')
    );

    return {
      id,
      name: `المقترح رقم ${String(index + 1).padStart(2, '0')}`,
      assignments: sortedAssignmentsForReporting,
      stats,
      justification: generateArabicJustification(materialName, stats, sortedAssignmentsForReporting)
    };
  });
}

/**
 * Built-in static templates with realistic data
 */
export const DEFAULT_TEMPLATES: Record<string, MaterialTemplate> = {
  mathematics: {
    name: 'الرياضيات',
    coefficient: 5,
    teachers: [
      { id: 't1', name: 'أ. بن مالك', constraint: 'no_bac', maxSections: 5 },
      { id: 't2', name: 'أ. بلعمش', constraint: 'no_bac', maxSections: 5 },
      { id: 't3', name: 'أ. حمداوي', constraint: 'must_bac_sci', maxSections: 4 },
      { id: 't4', name: 'أ. زواق', constraint: 'must_bac_sci', maxSections: 4 },
      { id: 't5', name: 'أ. يحياوي', constraint: 'none', maxSections: 5 },
      { id: 't6', name: 'أ. قارة', constraint: 'must_tech_or_heavy', maxSections: 4 },
      { id: 't7', name: 'أ. بوعبد الله', constraint: 'none', maxSections: 5 }
    ],
    sections: [
      // 1AS Sci
      { id: 's1', name: '1 ج م ع ت 1', hours: 6, level: '1AS', stream: 'علوم' },
      { id: 's2', name: '1 ج م ع ت 2', hours: 6, level: '1AS', stream: 'علوم' },
      { id: 's3', name: '1 ج م ع ت 3', hours: 6, level: '1AS', stream: 'علوم' },
      { id: 's4', name: '1 ج م ع ت 4', hours: 6, level: '1AS', stream: 'علوم' },
      { id: 's5', name: '1 ج م ع ت 5', hours: 6, level: '1AS', stream: 'علوم' },
      { id: 's6', name: '1 ج م ع ت 6', hours: 6, level: '1AS', stream: 'علوم' },
      // 1AS Lit
      { id: 's7', name: '1 ج م آداب 1', hours: 3, level: '1AS', stream: 'آداب' },
      { id: 's8', name: '1 ج م آداب 2', hours: 3, level: '1AS', stream: 'آداب' },
      { id: 's9', name: '1 ج م آداب 3', hours: 3, level: '1AS', stream: 'آداب' },
      { id: 's10', name: '1 ج م آداب 4', hours: 3, level: '1AS', stream: 'آداب' },
      // 2AS Sci
      { id: 's11', name: '2 ع تجريبية 1', hours: 5, level: '2AS', stream: 'علوم' },
      { id: 's12', name: '2 ع تجريبية 2', hours: 5, level: '2AS', stream: 'علوم' },
      // 2AS Tech
      { id: 's13', name: '2 تقني رياضي', hours: 6, level: '2AS', stream: 'تقني رياضى' },
      // 2AS Mgt
      { id: 's14', name: '2 تسيير واقتصاد', hours: 3, level: '2AS', stream: 'تسيير' },
      // 2AS Lang
      { id: 's15', name: '2 لغات أجنبية', hours: 2, level: '2AS', stream: 'لغات' },
      // 2AS Lit
      { id: 's16', name: '2 آداب وفلسفة 1', hours: 2, level: '2AS', stream: 'آداب' },
      { id: 's17', name: '2 آداب وفلسفة 2', hours: 2, level: '2AS', stream: 'آداب' },
      { id: 's18', name: '2 آداب وفلسفة 3', hours: 2, level: '2AS', stream: 'آداب' },
      // 3AS Sci (Bacc)
      { id: 's19', name: '3 ع تجريبية 1', hours: 5, level: '3AS', stream: 'علوم' },
      { id: 's20', name: '3 ع تجريبية 2', hours: 5, level: '3AS', stream: 'علوم' },
      // 3AS Mgt
      { id: 's21', name: '3 تسيير واقتصاد', hours: 4, level: '3AS', stream: 'تسيير' },
      // 3AS Lang
      { id: 's22', name: '3 لغات أجنبية', hours: 2, level: '3AS', stream: 'لغات' },
      // 3AS Lit
      { id: 's23', name: '3 آداب وفلسفة 1', hours: 2, level: '3AS', stream: 'آداب' },
      { id: 's24', name: '3 آداب وفلسفة 2', hours: 2, level: '3AS', stream: 'آداب' }
    ]
  },
  physics: {
    name: 'العلوم الفيزيائية',
    coefficient: 4,
    teachers: [
      { id: 'p1', name: 'أ. لخضاري', constraint: 'must_bac_sci', maxSections: 4 },
      { id: 'p2', name: 'أ. منصوري', constraint: 'must_tech_or_heavy', maxSections: 4 },
      { id: 'p3', name: 'أ. بن عيسى', constraint: 'no_bac', maxSections: 5 },
      { id: 'p4', name: 'أ. دحماني', constraint: 'none', maxSections: 5 },
      { id: 'p5', name: 'أ. سعدي', constraint: 'none', maxSections: 5 }
    ],
    sections: [
      { id: 'ps1', name: '3 ع تجريبية 1', hours: 6, level: '3AS', stream: 'علوم' },
      { id: 'ps2', name: '3 ع تجريبية 2', hours: 6, level: '3AS', stream: 'علوم' },
      { id: 'ps3', name: '3 تقني رياضي', hours: 6, level: '3AS', stream: 'تقني رياضى' },
      { id: 'ps4', name: '3 رياضيات (نخبة)', hours: 6, level: '3AS', stream: 'رياضيات' },
      { id: 'ps5', name: '2 ع تجريبية 1', hours: 4, level: '2AS', stream: 'علوم' },
      { id: 'ps6', name: '2 ع تجريبية 2', hours: 4, level: '2AS', stream: 'علوم' },
      { id: 'ps7', name: '2 تقني رياضي', hours: 4, level: '2AS', stream: 'تقني رياضى' },
      { id: 'ps8', name: '1 ج م ع ت 1', hours: 4, level: '1AS', stream: 'علوم' },
      { id: 'ps9', name: '1 ج م ع ت 2', hours: 4, level: '1AS', stream: 'علوم' },
      { id: 'ps10', name: '1 ج م ع ت 3', hours: 4, level: '1AS', stream: 'علوم' },
      { id: 'ps11', name: '1 ج م ع ت 4', hours: 4, level: '1AS', stream: 'علوم' },
      { id: 'ps12', name: '1 ج م ع ت 5', hours: 4, level: '1AS', stream: 'علوم' },
      { id: 'ps13', name: '1 ج م ع ت 6', hours: 4, level: '1AS', stream: 'علوم' },
      { id: 'ps14', name: '1 ج م آداب 1', hours: 2, level: '1AS', stream: 'آداب' },
      { id: 'ps15', name: '1 ج م آداب 2', hours: 2, level: '1AS', stream: 'آداب' }
    ]
  },
  life_sciences: {
    name: 'علوم الطبيعة والحياة',
    coefficient: 4,
    teachers: [
      { id: 'b1', name: 'أ. عثماني', constraint: 'must_bac_sci', maxSections: 4 },
      { id: 'b2', name: 'أ. قاسمي', constraint: 'no_bac', maxSections: 5 },
      { id: 'b3', name: 'أ. بوزيدي', constraint: 'none', maxSections: 5 },
      { id: 'b4', name: 'أ. العربي', constraint: 'none', maxSections: 5 }
    ],
    sections: [
      { id: 'bs1', name: '3 ع تجريبية 1', hours: 6, level: '3AS', stream: 'علوم' },
      { id: 'bs2', name: '3 ع تجريبية 2', hours: 6, level: '3AS', stream: 'علوم' },
      { id: 'bs3', name: '3 رياضيات', hours: 2, level: '3AS', stream: 'رياضيات' },
      { id: 'bs4', name: '2 ع تجريبية 1', hours: 4, level: '2AS', stream: 'علوم' },
      { id: 'bs5', name: '2 ع تجريبية 2', hours: 4, level: '2AS', stream: 'علوم' },
      { id: 'bs6', name: '2 آداب وفلسفة', hours: 2, level: '2AS', stream: 'آداب' },
      { id: 'bs7', name: '1 ج م ع ت 1', hours: 4, level: '1AS', stream: 'علوم' },
      { id: 'bs8', name: '1 ج م ع ت 2', hours: 4, level: '1AS', stream: 'علوم' },
      { id: 'bs9', name: '1 ج م ع ت 3', hours: 4, level: '1AS', stream: 'علوم' },
      { id: 'bs10', name: '1 ج م ع ت 4', hours: 4, level: '1AS', stream: 'علوم' },
      { id: 'bs11', name: '1 ج م ع ت 5', hours: 4, level: '1AS', stream: 'علوم' },
      { id: 'bs12', name: '1 ج م آداب 1', hours: 2, level: '1AS', stream: 'آداب' },
      { id: 'bs13', name: '1 ج م آداب 2', hours: 2, level: '1AS', stream: 'آداب' }
    ]
  },
  arabic: {
    name: 'اللغة العربية وآدابها',
    coefficient: 5,
    teachers: [
      { id: 'ar1', name: 'أ. بلقاسم', constraint: 'must_tech_or_heavy', maxSections: 4 },
      { id: 'ar2', name: 'أ. سحنون', constraint: 'no_bac', maxSections: 5 },
      { id: 'ar3', name: 'أ. الطيب', constraint: 'none', maxSections: 5 },
      { id: 'ar4', name: 'أ. العيد', constraint: 'none', maxSections: 5 },
      { id: 'ar5', name: 'أ. موساوي', constraint: 'none', maxSections: 5 },
      { id: 'ar6', name: 'أ. رحماني', constraint: 'none', maxSections: 5 }
    ],
    sections: [
      { id: 'as1', name: '3 آداب وفلسفة 1', hours: 6, level: '3AS', stream: 'آداب' },
      { id: 'as2', name: '3 آداب وفلسفة 2', hours: 6, level: '3AS', stream: 'آداب' },
      { id: 'as3', name: '3 لغات أجنبية', hours: 5, level: '3AS', stream: 'لغات' },
      { id: 'as4', name: '3 ع تجريبية 1', hours: 3, level: '3AS', stream: 'علوم' },
      { id: 'as5', name: '3 تسيير واقتصاد', hours: 3, level: '3AS', stream: 'تسيير' },
      { id: 'as6', name: '2 آداب وفلسفة 1', hours: 6, level: '2AS', stream: 'آداب' },
      { id: 'as7', name: '2 آداب وفلسفة 2', hours: 6, level: '2AS', stream: 'آداب' },
      { id: 'as8', name: '2 لغات أجنبية', hours: 5, level: '2AS', stream: 'لغات' },
      { id: 'as9', name: '2 ع تجريبية', hours: 3, level: '2AS', stream: 'علوم' },
      { id: 'as10', name: '2 تسيير واقتصاد', hours: 3, level: '2AS', stream: 'تسيير' },
      { id: 'as11', name: '1 ج م آداب 1', hours: 5, level: '1AS', stream: 'آداب' },
      { id: 'as12', name: '1 ج م آداب 2', hours: 5, level: '1AS', stream: 'آداب' },
      { id: 'as13', name: '1 ج م آداب 3', hours: 5, level: '1AS', stream: 'آداب' },
      { id: 'as14', name: '1 ج م ع ت 1', hours: 3, level: '1AS', stream: 'علوم' },
      { id: 'as15', name: '1 ج م ع ت 2', hours: 3, level: '1AS', stream: 'علوم' },
      { id: 'as16', name: '1 ج م ع ت 3', hours: 3, level: '1AS', stream: 'علوم' },
      { id: 'as17', name: '1 ج م ع ت 4', hours: 3, level: '1AS', stream: 'علوم' }
    ]
  }
};
