/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

export type ConstraintType = 'none' | 'no_bac' | 'must_bac_sci' | 'must_tech_or_heavy' | 'must_bac_mgt' | 'custom_two_sections';

export interface Teacher {
  id: string;
  name: string;
  constraint: ConstraintType;
  maxSections: number;
  customSections?: string[];
}

export interface Section {
  id: string;
  name: string;
  hours: number;
  level: '1AS' | '2AS' | '3AS';
  stream: 'علوم' | 'آداب' | 'تقني رياضى' | 'تسيير' | 'لغات' | 'رياضيات' | 'عام';
}

export interface TeacherAssignment {
  teacherId: string;
  teacherName: string;
  sections: Section[];
  totalHours: number;
  isCompliant: boolean;
  violations: string[];
}

export interface Proposal {
  id: string;
  name: string;
  assignments: TeacherAssignment[];
  stats: {
    totalSections: number;
    totalHours: number;
    avgHours: number;
    minHours: number;
    maxHours: number;
    diffHours: number;
    score: number; // Quality score out of 100
    rating: 'مثالي' | 'ممتاز' | 'متوازن' | 'غير مستقر';
    isCompliant: boolean;
    violationsCount: number;
  };
  justification: string;
}

export interface MaterialTemplate {
  name: string;
  coefficient: number;
  teachers: Teacher[];
  sections: Section[];
}
