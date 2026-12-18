import fs from 'node:fs';
import path from 'node:path';
import type { UserMailProfile } from '../src/types/mail.ts';

const DATA_DIR = path.resolve(process.cwd(), '.data');
const MEMORY_FILE = path.join(DATA_DIR, 'ai-memory.json');

type MemoryStoreData = Record<string, UserMailProfile>;

function normalizeEmailKey(email: string): string {
  return (email || 'default').trim().toLowerCase();
}

function createEmptyProfile(userEmail: string): UserMailProfile {
  return {
    userEmail: normalizeEmailKey(userEmail),
    preferredName: '',
    roleSummary: '',
    orientationText: '',
    vipSenders: [],
    priorityTopics: [],
    mutedTopicsOrSenders: [],
    notes: [],
    learningSignalsCount: 0,
    updatedAt: new Date().toISOString(),
  };
}

function readAllProfiles(): MemoryStoreData {
  try {
    if (!fs.existsSync(MEMORY_FILE)) return {};
    const raw = fs.readFileSync(MEMORY_FILE, 'utf8');
    if (!raw.trim()) return {};
    const parsed = JSON.parse(raw) as MemoryStoreData;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

function writeAllProfiles(data: MemoryStoreData): void {
  try {
    if (!fs.existsSync(DATA_DIR)) {
      fs.mkdirSync(DATA_DIR, { recursive: true });
    }
    const tmpFile = `${MEMORY_FILE}.tmp`;
    fs.writeFileSync(tmpFile, JSON.stringify(data, null, 2), 'utf8');
    fs.renameSync(tmpFile, MEMORY_FILE);
  } catch (err) {
    console.error('Failed to persist AI memory store:', err);
  }
}

function mergeUniqueStrings(existing: string[], incoming: string[], maxItems: number): string[] {
  const seen = new Set(existing.map((item) => item.trim().toLowerCase()).filter(Boolean));
  const result = [...existing];
  for (const raw of incoming) {
    const cleaned = raw.trim().slice(0, 140);
    if (!cleaned) continue;
    const key = cleaned.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      result.push(cleaned);
    }
  }
  return result.slice(-maxItems);
}

export function getUserMailProfile(userEmail: string): UserMailProfile {
  const key = normalizeEmailKey(userEmail);
  const all = readAllProfiles();
  const stored = all[key];
  if (!stored) return createEmptyProfile(key);
  return {
    ...createEmptyProfile(key),
    ...stored,
    orientationText: stored.orientationText || '',
  };
}

export function saveUserMailProfile(profile: UserMailProfile): UserMailProfile {
  const key = normalizeEmailKey(profile.userEmail);
  const all = readAllProfiles();
  const next: UserMailProfile = {
    ...profile,
    orientationText: profile.orientationText || '',
    userEmail: key,
    updatedAt: new Date().toISOString(),
  };
  all[key] = next;
  writeAllProfiles(all);
  return next;
}

export interface ProfileLearningDelta {
  preferredName?: string;
  roleSummary?: string;
  orientationText?: string;
  addVipSenders?: string[];
  addPriorityTopics?: string[];
  addMuted?: string[];
  addNotes?: string[];
  removeVipSender?: string;
  removePriorityTopic?: string;
  removeMuted?: string;
  removeNote?: string;
  clearAll?: boolean;
}

export function applyProfileLearning(
  userEmail: string,
  delta: ProfileLearningDelta
): { profile: UserMailProfile; learnedChanges: string[] } {
  const key = normalizeEmailKey(userEmail);
  if (delta.clearAll) {
    const reset = createEmptyProfile(key);
    return { profile: saveUserMailProfile(reset), learnedChanges: ['Öğrenilen tercihler sıfırlandı.'] };
  }

  const current = getUserMailProfile(key);
  const learnedChanges: string[] = [];

  let preferredName = current.preferredName;
  if (delta.preferredName && delta.preferredName.trim() && delta.preferredName.trim() !== preferredName) {
    preferredName = delta.preferredName.trim().slice(0, 60);
    learnedChanges.push(`Hitap adı: ${preferredName}`);
  }

  let roleSummary = current.roleSummary;
  if (delta.roleSummary && delta.roleSummary.trim() && delta.roleSummary.trim() !== roleSummary) {
    roleSummary = delta.roleSummary.trim().slice(0, 220);
    learnedChanges.push(`Rol/Bağlam güncellendi`);
  }

  let orientationText = current.orientationText || '';
  if (
    typeof delta.orientationText === 'string' &&
    delta.orientationText.trim() &&
    delta.orientationText.trim() !== orientationText
  ) {
    orientationText = delta.orientationText.trim().slice(0, 2000);
    learnedChanges.push(`Oryantasyon metni kaydedildi`);
  }

  let vipSenders = current.vipSenders;
  if (Array.isArray(delta.addVipSenders) && delta.addVipSenders.length > 0) {
    const before = vipSenders.length;
    vipSenders = mergeUniqueStrings(vipSenders, delta.addVipSenders, 25);
    if (vipSenders.length > before) {
      learnedChanges.push(`Önemli kişi/kurum eklendi (${delta.addVipSenders.slice(0, 2).join(', ')})`);
    }
  }
  if (delta.removeVipSender) {
    const target = delta.removeVipSender.trim().toLowerCase();
    vipSenders = vipSenders.filter((v) => v.toLowerCase() !== target);
  }

  let priorityTopics = current.priorityTopics;
  if (Array.isArray(delta.addPriorityTopics) && delta.addPriorityTopics.length > 0) {
    const before = priorityTopics.length;
    priorityTopics = mergeUniqueStrings(priorityTopics, delta.addPriorityTopics, 25);
    if (priorityTopics.length > before) {
      learnedChanges.push(`Öncelikli konu eklendi (${delta.addPriorityTopics.slice(0, 2).join(', ')})`);
    }
  }
  if (delta.removePriorityTopic) {
    const target = delta.removePriorityTopic.trim().toLowerCase();
    priorityTopics = priorityTopics.filter((v) => v.toLowerCase() !== target);
  }

  let mutedTopicsOrSenders = current.mutedTopicsOrSenders;
  if (Array.isArray(delta.addMuted) && delta.addMuted.length > 0) {
    const before = mutedTopicsOrSenders.length;
    mutedTopicsOrSenders = mergeUniqueStrings(mutedTopicsOrSenders, delta.addMuted, 25);
    if (mutedTopicsOrSenders.length > before) {
      learnedChanges.push(`Düşük öncelikli kaynak öğrenildi`);
    }
  }
  if (delta.removeMuted) {
    const target = delta.removeMuted.trim().toLowerCase();
    mutedTopicsOrSenders = mutedTopicsOrSenders.filter((v) => v.toLowerCase() !== target);
  }

  let notes = current.notes;
  if (Array.isArray(delta.addNotes) && delta.addNotes.length > 0) {
    const before = notes.length;
    notes = mergeUniqueStrings(notes, delta.addNotes, 15);
    if (notes.length > before) {
      learnedChanges.push(`Yeni tercih notu kaydedildi`);
    }
  }
  if (delta.removeNote) {
    const target = delta.removeNote.trim().toLowerCase();
    notes = notes.filter((v) => v.toLowerCase() !== target);
  }

  const next = saveUserMailProfile({
    userEmail: key,
    preferredName,
    roleSummary,
    orientationText,
    vipSenders,
    priorityTopics,
    mutedTopicsOrSenders,
    notes,
    learningSignalsCount:
      current.learningSignalsCount + (learnedChanges.length > 0 ? 1 : 0),
    updatedAt: new Date().toISOString(),
  });

  return { profile: next, learnedChanges };
}
