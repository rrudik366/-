import { initializeApp, getApp, getApps } from 'firebase/app';
import { getAuth, signInWithPopup, GoogleAuthProvider, onAuthStateChanged, User, signOut } from 'firebase/auth';
// @ts-ignore
import firebaseConfig from '../../firebase-applet-config.json';

// Initialize Firebase App uniquely
const app = getApps().length === 0 ? initializeApp(firebaseConfig) : getApp();
export const auth = getAuth(app);

const provider = new GoogleAuthProvider();
// Request Workspace scopes
provider.addScope('https://www.googleapis.com/auth/drive');
provider.addScope('https://www.googleapis.com/auth/drive.file');

// Cache the access token in memory
let cachedAccessToken: string | null = null;
let isSigningIn = false;

export const initGoogleDriveAuth = (
  onAuthSuccess?: (user: User, token: string) => void,
  onAuthFailure?: () => void
) => {
  return onAuthStateChanged(auth, async (user: User | null) => {
    if (user) {
      if (cachedAccessToken) {
        if (onAuthSuccess) onAuthSuccess(user, cachedAccessToken);
      } else if (!isSigningIn) {
        // Token was cleared or expired, require login
        cachedAccessToken = null;
        if (onAuthFailure) onAuthFailure();
      }
    } else {
      cachedAccessToken = null;
      if (onAuthFailure) onAuthFailure();
    }
  });
};

export const googleDriveSignIn = async (): Promise<{ user: User; accessToken: string } | null> => {
  try {
    isSigningIn = true;
    const result = await signInWithPopup(auth, provider);
    const credential = GoogleAuthProvider.credentialFromResult(result);
    if (!credential?.accessToken) {
      throw new Error('Не удалось получить токен доступа Google Auth');
    }

    cachedAccessToken = credential.accessToken;
    return { user: result.user, accessToken: cachedAccessToken };
  } catch (error) {
    console.error('Ошибка входа Google:', error);
    throw error;
  } finally {
    isSigningIn = false;
  }
};

export const googleDriveSignOut = async () => {
  await signOut(auth);
  cachedAccessToken = null;
};

export const getGoogleAccessToken = (): string | null => {
  return cachedAccessToken;
};

/**
 * Creates or retrieves a folder named "ИИ Помощник Учителя" on Google Drive.
 */
export const getOrCreateAppFolder = async (token: string): Promise<string> => {
  const folderName = "ИИ Помощник Учителя";
  
  // Search for an existing folder with this name
  const searchUrl = `https://www.googleapis.com/drive/v3/files?q=name='${encodeURIComponent(folderName)}' and mimeType='application/vnd.google-apps.folder' and trashed=false&fields=files(id)`;
  const res = await fetch(searchUrl, {
    headers: { Authorization: `Bearer ${token}` }
  });
  
  if (!res.ok) {
    throw new Error('Не удалось выполнить поиск папки на Google Drive');
  }
  
  const data = await res.json();
  if (data.files && data.files.length > 0) {
    return data.files[0].id; // Return existing folder ID
  }
  
  // Create folder if it doesn't exist
  const createRes = await fetch('https://www.googleapis.com/drive/v3/files', {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`,
      'Content-Type': 'application/json'
    },
    body: JSON.stringify({
      name: folderName,
      mimeType: 'application/vnd.google-apps.folder'
    })
  });
  
  if (!createRes.ok) {
    throw new Error('Не удалось создать папку на Google Drive');
  }
  
  const folder = await createRes.json();
  return folder.id;
};

/**
 * Multipart upload supporting binary/text/blob to Google Drive
 */
export const uploadFileToDrive = async (
  token: string,
  filename: string,
  blob: Blob,
  targetMimeType?: string, // Used if converting to Google Docs (e.g. 'application/vnd.google-apps.document')
  folderId?: string
): Promise<{ id: string; name: string; webViewLink?: string }> => {
  const metadata: any = {
    name: filename,
    parents: folderId ? [folderId] : undefined
  };
  
  if (targetMimeType) {
    metadata.mimeType = targetMimeType;
  }
  
  const boundary = 'foo_bar_baz_boundary';
  const delimiter = `\r\n--${boundary}\r\n`;
  const closeDelimiter = `\r\n--${boundary}--`;
  
  // Since we have a Blob, we should read it as an ArrayBuffer and construct a single upload Blob
  const metadataBuffer = new TextEncoder().encode(
    delimiter +
    'Content-Type: application/json; charset=UTF-8\r\n\r\n' +
    JSON.stringify(metadata) +
    delimiter +
    `Content-Type: ${blob.type}\r\n` +
    'Content-Transfer-Encoding: base64\r\n\r\n'
  );
  
  // Read our file blob as base64
  const reader = new FileReader();
  const base64Promise = new Promise<string>((resolve) => {
    reader.onload = () => {
      const dataUrl = reader.result as string;
      const base64 = dataUrl.split(',')[1];
      resolve(base64);
    };
    reader.readAsDataURL(blob);
  });
  
  const fileBase64 = await base64Promise;
  const fileBuffer = new TextEncoder().encode(fileBase64);
  const footerBuffer = new TextEncoder().encode(closeDelimiter);
  
  // Combine all parts into single multipart body
  const bodyBlob = new Blob([metadataBuffer, fileBuffer, footerBuffer], {
    type: `multipart/related; boundary=${boundary}`
  });
  
  const uploadUrl = 'https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&fields=id,name,webViewLink';
  const response = await fetch(uploadUrl, {
    method: 'POST',
    headers: {
      Authorization: `Bearer ${token}`
    },
    body: bodyBlob
  });
  
  if (!response.ok) {
    const errText = await response.text();
    console.error('Drive Upload Error:', errText);
    throw new Error(`Не удалось загрузить файл в Google Drive: ${response.statusText}`);
  }
  
  return await response.json();
};

/**
 * List files saved in our folder
 */
export const listFolderFiles = async (token: string, folderId: string): Promise<any[]> => {
  const searchUrl = `https://www.googleapis.com/drive/v3/files?q='${folderId}' in parents and trashed=false&fields=files(id,name,mimeType,webViewLink,iconLink,createdTime)&orderBy=createdTime desc`;
  const res = await fetch(searchUrl, {
    headers: { Authorization: `Bearer ${token}` }
  });
  
  if (!res.ok) {
    throw new Error('Не удалось получить список файлов из папки');
  }
  
  const data = await res.json();
  return data.files || [];
};
