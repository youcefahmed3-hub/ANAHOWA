import { Teacher, Section, Proposal } from '../types';

/**
 * Clean & ultra-robust IndexedDB Manager for local caching, auto-save, and performance boosting
 */
const DB_NAME = 'SchoolAssignmentDB';
const DB_VERSION = 1;

export interface SavedProject {
  id: string;
  name: string;
  subjectName: string;
  coefficient: number;
  teachers: Teacher[];
  sections: Section[];
  proposals: Proposal[];
  selectedProposalId: string;
  lastUpdated: string;
  excelFileBlob?: Blob;
  excelFileName?: string;
}

export interface AppSettings {
  allowedDiff: number;
  globalMaxSections: number;
  maxSectionsMode: 'individual' | 'unified';
}

function getDB(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);

    request.onupgradeneeded = (event: IDBVersionChangeEvent) => {
      const db = (event.target as IDBOpenDBRequest).result;
      
      // Store for projects / assignment drafts
      if (!db.objectStoreNames.contains('projects')) {
        db.createObjectStore('projects', { keyPath: 'id' });
      }
      
      // Store for heavy binary blobs (last uploaded Excel files)
      if (!db.objectStoreNames.contains('excelFiles')) {
        db.createObjectStore('excelFiles', { keyPath: 'projectId' });
      }

      // Store for application parameters/configs
      if (!db.objectStoreNames.contains('settings')) {
        db.createObjectStore('settings', { keyPath: 'key' });
      }
    };

    request.onsuccess = (event) => {
      resolve((event.target as IDBOpenDBRequest).result);
    };

    request.onerror = (event) => {
      reject(new Error('IndexedDB initialization failed: ' + (event.target as IDBOpenDBRequest).error?.message));
    };
  });
}

/**
 * Save current workspace to IndexedDB
 */
export async function saveProjectToLocal(project: SavedProject): Promise<void> {
  const db = await getDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(['projects', 'excelFiles'], 'readwrite');
    
    // Separate the blob to avoid freezing on light operations if needed, but we can store together
    const excelData = project.excelFileBlob ? {
      projectId: project.id,
      blob: project.excelFileBlob,
      name: project.excelFileName
    } : null;

    // Save project without the actual Blob to keep the JSON footprint snappy
    const projectToSave = { ...project };
    delete projectToSave.excelFileBlob;

    const projectStore = transaction.objectStore('projects');
    const projectReq = projectStore.put(projectToSave);

    projectReq.onerror = () => reject(new Error('Could not save draft project settings'));

    if (excelData) {
      const excelStore = transaction.objectStore('excelFiles');
      const excelReq = excelStore.put(excelData);
      excelReq.onerror = () => reject(new Error('Could not save Excel binary blob data'));
    }

    transaction.oncomplete = () => {
      resolve();
    };
  });
}

/**
 * Retrieve a saved project workspace and reconstruct the original Excel file state if present
 */
export async function loadProjectFromLocal(id: string): Promise<SavedProject | null> {
  const db = await getDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(['projects', 'excelFiles'], 'readonly');
    const projectStore = transaction.objectStore('projects');
    const excelStore = transaction.objectStore('excelFiles');

    let project: SavedProject | null = null;
    let excelRecord: { blob: Blob; name: string } | null = null;

    const projReq = projectStore.get(id);
    projReq.onsuccess = (e) => {
      project = (e.target as IDBRequest).result || null;
    };

    const excelReq = excelStore.get(id);
    excelReq.onsuccess = (e) => {
      excelRecord = (e.target as IDBRequest).result || null;
    };

    transaction.oncomplete = () => {
      if (project) {
        if (excelRecord) {
          project.excelFileBlob = excelRecord.blob;
          project.excelFileName = excelRecord.name;
        }
        resolve(project);
      } else {
        resolve(null);
      }
    };

    transaction.onerror = () => {
      reject(new Error('Transaction reading project failed'));
    };
  });
}

/**
 * Get all saved historical projects in the local IndexedDB archive
 */
export async function getLocalProjectsList(): Promise<{ id: string; name: string; subjectName: string; lastUpdated: string }[]> {
  const db = await getDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction('projects', 'readonly');
    const store = transaction.objectStore('projects');
    const request = store.getAll();

    request.onsuccess = () => {
      const results = request.result || [];
      const list = results.map((item: any) => ({
        id: item.id,
        name: item.name,
        subjectName: item.subjectName,
        lastUpdated: item.lastUpdated
      }));
      // Sort newest first
      list.sort((a, b) => new Date(b.lastUpdated).getTime() - new Date(a.lastUpdated).getTime());
      resolve(list);
    };

    request.onerror = () => reject(new Error('Failed to retrieve project index list'));
  });
}

/**
 * Delete a draft project from IndexedDB
 */
export async function deleteLocalProject(id: string): Promise<void> {
  const db = await getDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(['projects', 'excelFiles'], 'readwrite');
    transaction.objectStore('projects').delete(id);
    transaction.objectStore('excelFiles').delete(id);

    transaction.oncomplete = () => resolve();
    transaction.onerror = () => reject(new Error('Could not delete project from database'));
  });
}

/**
 * Save customized utility parameters / global configurations
 */
export async function saveAppSettings(settings: AppSettings): Promise<void> {
  const db = await getDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction('settings', 'readwrite');
    const store = transaction.objectStore('settings');
    store.put({ key: 'configs', ...settings });

    transaction.oncomplete = () => resolve();
    transaction.onerror = () => reject(new Error('Failed to save settings to IndexedDB'));
  });
}

/**
 * Fetch cached settings
 */
export async function loadAppSettings(): Promise<AppSettings | null> {
  try {
    const db = await getDB();
    return new Promise((resolve) => {
      const transaction = db.transaction('settings', 'readonly');
      const store = transaction.objectStore('settings');
      const req = store.get('configs');

      req.onsuccess = () => {
        resolve(req.result || null);
      };
      req.onerror = () => {
        resolve(null);
      };
    });
  } catch (err) {
    return null;
  }
}
