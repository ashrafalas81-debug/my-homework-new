/**
 * Saves the student's (or group's) cover details and university logo locally on this device
 * so every new Research Paper or PowerPoint prefills them automatically.
 */
export type StudentProfile = {
  student: string;
  university: string;
  faculty: string;
  course: string;
  professor: string;
  logo?: string;
};

const KEY = 'mia-student-profile-v1';

export const EMPTY_PROFILE: StudentProfile = {
  student: '',
  university: '',
  faculty: '',
  course: '',
  professor: '',
};

export function loadProfile(): StudentProfile {
  try {
    if (typeof localStorage === 'undefined') return { ...EMPTY_PROFILE };
    const raw = localStorage.getItem(KEY);
    if (!raw) return { ...EMPTY_PROFILE };
    const parsed = JSON.parse(raw);
    return {
      student: String(parsed?.student || '').slice(0, 300),
      university: String(parsed?.university || '').slice(0, 140),
      faculty: String(parsed?.faculty || '').slice(0, 140),
      course: String(parsed?.course || '').slice(0, 100),
      professor: String(parsed?.professor || '').slice(0, 140),
      logo: typeof parsed?.logo === 'string' && /^data:image\/(jpeg|png|webp);base64,/.test(parsed.logo) ? parsed.logo : undefined,
    };
  } catch {
    return { ...EMPTY_PROFILE };
  }
}

export function saveProfile(p: Partial<StudentProfile>) {
  try {
    if (typeof localStorage === 'undefined') return;
    const next: StudentProfile = {
      ...loadProfile(),
      ...p,
    };
    localStorage.setItem(KEY, JSON.stringify(next));
  } catch { /* ignore storage quota errors */ }
}

export function clearProfile() {
  try {
    if (typeof localStorage !== 'undefined') localStorage.removeItem(KEY);
  } catch { /* ignore */ }
}
