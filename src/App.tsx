/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useState, useRef, useEffect } from 'react';
import { motion, AnimatePresence } from 'motion/react';
import { 
  School, 
  BookOpen, 
  Target, 
  ListChecks, 
  Sparkles, 
  Loader2, 
  Copy, 
  Check, 
  Download,
  ArrowLeft,
  GraduationCap,
  FileText,
  Table as TableIcon,
  Cloud,
  FileSpreadsheet,
  RefreshCw,
  FolderOpen,
  LogOut,
  ExternalLink,
  ChevronRight
} from 'lucide-react';
import ReactMarkdown from 'react-markdown';
import { cn } from './lib/utils';
import { generateTechnologicalMap, LessonInput } from './services/gemini';
import * as XLSX from 'xlsx';
import { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, HeadingLevel } from 'docx';
import { saveAs } from 'file-saver';
import {
  googleDriveSignIn,
  googleDriveSignOut,
  getOrCreateAppFolder,
  uploadFileToDrive,
  listFolderFiles,
  initGoogleDriveAuth
} from './services/googleDrive';

export default function App() {
  const [input, setInput] = useState<LessonInput>({
    grade: '',
    topic: '',
    goal: '',
    objectives: ''
  });
  const [loading, setLoading] = useState(false);
  const [result, setResult] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);
  const resultRef = useRef<HTMLDivElement>(null);

  // Google Drive state
  const [user, setUser] = useState<any | null>(null);
  const [gdriveToken, setGdriveToken] = useState<string | null>(null);
  const [driveFolderId, setDriveFolderId] = useState<string | null>(null);
  const [savedFiles, setSavedFiles] = useState<any[]>([]);
  const [isSavingToDrive, setIsSavingToDrive] = useState(false);
  const [driveUploadSuccess, setDriveUploadSuccess] = useState<string | null>(null);
  const [driveUploadError, setDriveUploadError] = useState<string | null>(null);
  const [loadingFiles, setLoadingFiles] = useState(false);

  useEffect(() => {
    const unsubscribe = initGoogleDriveAuth(
      async (firebaseUser, token) => {
        setUser(firebaseUser);
        setGdriveToken(token);
        try {
          setLoadingFiles(true);
          const folderId = await getOrCreateAppFolder(token);
          setDriveFolderId(folderId);
          const files = await listFolderFiles(token, folderId);
          setSavedFiles(files);
        } catch (err) {
          console.error("Ошибка инициализации Google Drive:", err);
        } finally {
          setLoadingFiles(false);
        }
      },
      () => {
        setUser(null);
        setGdriveToken(null);
        setDriveFolderId(null);
        setSavedFiles([]);
      }
    );
    return () => unsubscribe();
  }, []);

  const handleSignIn = async () => {
    try {
      setLoadingFiles(true);
      setDriveUploadError(null);
      const res = await googleDriveSignIn();
      if (res) {
        setUser(res.user);
        setGdriveToken(res.accessToken);
        const folderId = await getOrCreateAppFolder(res.accessToken);
        setDriveFolderId(folderId);
        const files = await listFolderFiles(res.accessToken, folderId);
        setSavedFiles(files);
      }
    } catch (err: any) {
      console.error(err);
      setDriveUploadError("Ошибка авторизации в Google Диске");
    } finally {
      setLoadingFiles(false);
    }
  };

  const handleSignOut = async () => {
    try {
      await googleDriveSignOut();
      setUser(null);
      setGdriveToken(null);
      setDriveFolderId(null);
      setSavedFiles([]);
    } catch (err) {
      console.error(err);
    }
  };

  const refreshFiles = async () => {
    if (gdriveToken && driveFolderId) {
      try {
        setLoadingFiles(true);
        const files = await listFolderFiles(gdriveToken, driveFolderId);
        setSavedFiles(files);
      } catch (err) {
        console.error(err);
      } finally {
        setLoadingFiles(false);
      }
    }
  };

  const handleSaveToDrive = async (format: 'gdoc' | 'docx' | 'xlsx' | 'md') => {
    if (!result || !gdriveToken) return;
    setIsSavingToDrive(true);
    setDriveUploadSuccess(null);
    setDriveUploadError(null);
    
    try {
      let blob: Blob;
      let filename = `Техкарта_${input.topic.replace(/\s+/g, '_')}`;
      let targetMimeType: string | undefined = undefined;
      
      if (format === 'md') {
        blob = new Blob([result], { type: 'text/markdown' });
        filename += '.md';
      } else if (format === 'xlsx') {
        const lines = result.split('\n');
        const tableData: string[][] = [];
        let inTable = false;
        for (const line of lines) {
          if (line.includes('|') && line.includes('---')) continue;
          if (line.includes('|')) {
            const cells = line.split('|').map(c => c.trim()).filter(c => c !== '');
            if (cells.length > 1) {
              tableData.push(cells);
              inTable = true;
            }
          } else if (inTable && line.trim() === '') {
            break;
          }
        }
        const ws = XLSX.utils.aoa_to_sheet(tableData.length > 0 ? tableData : [[result]]);
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, "Техкарта");
        const excelBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
        blob = new Blob([excelBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
        filename += '.xlsx';
      } else {
        // Docx
        const sections = result.split('###').filter(s => s.trim() !== '');
        const doc = new Document({
          sections: [{
            properties: {},
            children: [
              new Paragraph({
                text: `Технологическая карта урока: ${input.topic}`,
                heading: HeadingLevel.HEADING_1,
                alignment: AlignmentType.CENTER,
              }),
              new Paragraph({
                children: [
                  new TextRun({ text: `Класс: ${input.grade}`, bold: true }),
                ],
              }),
              ...sections.map(section => {
                const lines = section.trim().split('\n');
                const title = lines[0].trim();
                const content = lines.slice(1).join('\n').trim();

                const children: any[] = [
                  new Paragraph({
                    text: title,
                    heading: HeadingLevel.HEADING_2,
                    spacing: { before: 400 },
                  }),
                ];

                if (content.includes('|')) {
                  const tableLines = content.split('\n').filter(l => l.includes('|') && !l.includes('---'));
                  const rows = tableLines.map(line => {
                    const cells = line.split('|').map(c => c.trim()).filter(c => c !== '');
                    return new TableRow({
                      children: cells.map(cell => new TableCell({
                        children: [new Paragraph(cell)],
                        width: { size: 100 / cells.length, type: WidthType.PERCENTAGE },
                      })),
                    });
                  });

                  if (rows.length > 0) {
                    children.push(new Table({
                      rows,
                      width: { size: 100, type: WidthType.PERCENTAGE },
                    }));
                  }
                } else {
                  children.push(new Paragraph({
                    text: content,
                    spacing: { after: 200 },
                  }));
                }
                return children;
              }).flat()
            ],
          }],
        });
        blob = await Packer.toBlob(doc);
        
        if (format === 'gdoc') {
          targetMimeType = 'application/vnd.google-apps.document';
        } else {
          filename += '.docx';
        }
      }
      
      const uploadedFile = await uploadFileToDrive(
        gdriveToken, 
        filename, 
        blob, 
        targetMimeType, 
        driveFolderId || undefined
      );
      
      setDriveUploadSuccess(
        format === 'gdoc'
          ? `Карта успешно сохранена в Google Документы!`
          : `Файл "${uploadedFile.name}" успешно залит на Google Диск!`
      );
      setDriveUploadError(null);
      refreshFiles();
    } catch (err: any) {
      console.error(err);
      setDriveUploadError(err.message || 'Ошибка загрузки на Google Диск.');
    } finally {
      setIsSavingToDrive(false);
    }
  };

  const handleGenerate = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!input.grade || !input.topic || !input.goal) return;

    setLoading(true);
    setResult(null);
    try {
      const map = await generateTechnologicalMap(input);
      setResult(map || 'Не удалось сгенерировать карту. Попробуйте еще раз.');
    } catch (error) {
      setResult('Произошла ошибка при генерации. Проверьте подключение к интернету или API ключ.');
    } finally {
      setLoading(false);
    }
  };

  const handleCopy = () => {
    if (result) {
      navigator.clipboard.writeText(result);
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    }
  };

  const handleDownloadMd = () => {
    if (result) {
      const blob = new Blob([result], { type: 'text/markdown' });
      saveAs(blob, `Техкарта_${input.topic.replace(/\s+/g, '_')}.md`);
    }
  };

  const handleDownloadExcel = () => {
    if (!result) return;

    // Simple parser for the markdown table
    const lines = result.split('\n');
    const tableData: string[][] = [];
    let inTable = false;

    for (const line of lines) {
      if (line.includes('|') && line.includes('---')) continue;
      if (line.includes('|')) {
        const cells = line.split('|').map(c => c.trim()).filter(c => c !== '');
        if (cells.length > 1) {
          tableData.push(cells);
          inTable = true;
        }
      } else if (inTable && line.trim() === '') {
        // End of table
        break;
      }
    }

    const ws = XLSX.utils.aoa_to_sheet(tableData.length > 0 ? tableData : [[result]]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Техкарта");
    const excelBuffer = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    const blob = new Blob([excelBuffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, `Техкарта_${input.topic.replace(/\s+/g, '_')}.xlsx`);
  };

  const handleDownloadWord = async () => {
    if (!result) return;

    const sections = result.split('###').filter(s => s.trim() !== '');
    
    const doc = new Document({
      sections: [{
        properties: {},
        children: [
          new Paragraph({
            text: `Технологическая карта урока: ${input.topic}`,
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
          }),
          new Paragraph({
            children: [
              new TextRun({ text: `Класс: ${input.grade}`, bold: true }),
            ],
          }),
          ...sections.map(section => {
            const lines = section.trim().split('\n');
            const title = lines[0].trim();
            const content = lines.slice(1).join('\n').trim();

            const children: any[] = [
              new Paragraph({
                text: title,
                heading: HeadingLevel.HEADING_2,
                spacing: { before: 400 },
              }),
            ];

            // Check if content is a table
            if (content.includes('|')) {
              const tableLines = content.split('\n').filter(l => l.includes('|') && !l.includes('---'));
              const rows = tableLines.map(line => {
                const cells = line.split('|').map(c => c.trim()).filter(c => c !== '');
                return new TableRow({
                  children: cells.map(cell => new TableCell({
                    children: [new Paragraph(cell)],
                    width: { size: 100 / cells.length, type: WidthType.PERCENTAGE },
                  })),
                });
              });

              if (rows.length > 0) {
                children.push(new Table({
                  rows,
                  width: { size: 100, type: WidthType.PERCENTAGE },
                }));
              }
            } else {
              children.push(new Paragraph({
                text: content,
                spacing: { after: 200 },
              }));
            }

            return children;
          }).flat()
        ],
      }],
    });

    const blob = await Packer.toBlob(doc);
    saveAs(blob, `Техкарта_${input.topic.replace(/\s+/g, '_')}.docx`);
  };

  return (
    <div className="min-h-screen bg-slate-50 font-sans text-slate-900 relative overflow-x-hidden">
      {/* Background Image with Overlay */}
      <div 
        className="fixed inset-0 z-0 bg-cover bg-center bg-no-repeat opacity-20 pointer-events-none"
        style={{ 
          backgroundImage: 'url("https://images.unsplash.com/photo-1509062522246-3755977927d7?auto=format&fit=crop&q=80&w=1920&h=1080")',
          filter: 'blur(4px)'
        }}
      />
      
      <div className="relative z-10 max-w-5xl mx-auto px-4 py-8 md:py-12">
        {/* Header */}
        <header className="text-center mb-12">
          <motion.div
            initial={{ opacity: 0, y: -20 }}
            animate={{ opacity: 1, y: 0 }}
            className="inline-flex items-center justify-center p-3 bg-white rounded-2xl shadow-sm mb-4 border border-slate-200"
          >
            <GraduationCap className="w-8 h-8 text-blue-600 mr-2" />
            <h1 className="text-2xl md:text-3xl font-bold tracking-tight text-slate-800">
              ИИ Помощник Учителя
            </h1>
          </motion.div>
          <motion.p
            initial={{ opacity: 0 }}
            animate={{ opacity: 1 }}
            transition={{ delay: 0.2 }}
            className="text-slate-600 max-w-2xl mx-auto text-lg"
          >
            Создавайте профессиональные технологические карты уроков по функциональной грамотности 4К за считанные секунды.
          </motion.p>
        </header>

        <main>
          <AnimatePresence mode="wait">
            {!result && !loading ? (
              <div className="space-y-8">
                <motion.div
                  key="form"
                  initial={{ opacity: 0, scale: 0.95 }}
                  animate={{ opacity: 1, scale: 1 }}
                  exit={{ opacity: 0, scale: 0.95 }}
                  className="bg-white/80 backdrop-blur-md rounded-3xl shadow-xl border border-white p-6 md:p-10"
                >
                  <form onSubmit={handleGenerate} className="space-y-6">
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                      <div className="space-y-2">
                        <label className="flex items-center text-sm font-semibold text-slate-700 ml-1">
                          <School className="w-4 h-4 mr-2 text-blue-500" />
                          Класс
                        </label>
                        <input
                          type="text"
                          placeholder="Например: 3 'Б' класс"
                          className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 focus:border-transparent transition-all outline-none bg-white/50"
                          value={input.grade}
                          onChange={(e) => setInput({ ...input, grade: e.target.value })}
                          required
                        />
                      </div>
                      <div className="space-y-2">
                        <label className="flex items-center text-sm font-semibold text-slate-700 ml-1">
                          <BookOpen className="w-4 h-4 mr-2 text-blue-500" />
                          Тема урока
                        </label>
                        <input
                          type="text"
                          placeholder="Например: Окружающий мир. Экосистемы"
                          className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 focus:border-transparent transition-all outline-none bg-white/50"
                          value={input.topic}
                          onChange={(e) => setInput({ ...input, topic: e.target.value })}
                          required
                        />
                      </div>
                    </div>

                    <div className="space-y-2">
                      <label className="flex items-center text-sm font-semibold text-slate-700 ml-1">
                        <Target className="w-4 h-4 mr-2 text-blue-500" />
                        Цель урока
                      </label>
                      <textarea
                        rows={3}
                        placeholder="Опишите основную цель урока..."
                        className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 focus:border-transparent transition-all outline-none bg-white/50 resize-none"
                        value={input.goal}
                        onChange={(e) => setInput({ ...input, goal: e.target.value })}
                        required
                      />
                    </div>

                    <div className="space-y-2">
                      <label className="flex items-center text-sm font-semibold text-slate-700 ml-1">
                        <ListChecks className="w-4 h-4 mr-2 text-blue-500" />
                        Задачи урока (опционально)
                      </label>
                      <textarea
                        rows={3}
                        placeholder="Перечислите задачи через запятую или с новой строки..."
                        className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:ring-2 focus:ring-blue-500 focus:border-transparent transition-all outline-none bg-white/50 resize-none"
                        value={input.objectives}
                        onChange={(e) => setInput({ ...input, objectives: e.target.value })}
                      />
                    </div>

                    <motion.button
                      whileHover={{ scale: 1.02 }}
                      whileTap={{ scale: 0.98 }}
                      type="submit"
                      className="w-full py-4 bg-blue-600 hover:bg-blue-700 text-white font-bold text-lg rounded-2xl shadow-lg shadow-blue-200 flex items-center justify-center transition-all group pointer-events-auto cursor-pointer"
                    >
                      <Sparkles className="w-6 h-6 mr-2 group-hover:animate-pulse" />
                      Сгенерировать технологическую карту
                    </motion.button>
                  </form>
                </motion.div>

                {/* Google Drive Integration Dashboard */}
                <motion.div
                  initial={{ opacity: 0, y: 20 }}
                  animate={{ opacity: 1, y: 0 }}
                  className="bg-white/80 backdrop-blur-md rounded-3xl shadow-xl border border-white overflow-hidden"
                >
                  <div className="bg-gradient-to-r from-blue-50 to-indigo-50/50 border-b border-slate-100 px-6 py-5 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                    <div className="flex items-center gap-3">
                      <div className="p-2 bg-blue-600 rounded-xl text-white">
                        <Cloud className="w-5 h-5" />
                      </div>
                      <div>
                        <h3 className="font-bold text-slate-800 text-lg flex items-center gap-2">
                          Портфель Уроков на Google Диске
                        </h3>
                        <p className="text-xs text-slate-500">Автосохранение и доступ к вашим технологическим картам</p>
                      </div>
                    </div>
                    {user ? (
                      <div className="flex items-center gap-3 text-sm">
                        <span className="text-slate-600 font-medium max-w-[150px] sm:max-w-xs truncate" title={user.email}>
                          {user.email}
                        </span>
                        <button
                          onClick={handleSignOut}
                          className="px-3 py-1.5 bg-slate-100 text-slate-600 hover:bg-red-50 hover:text-red-600 rounded-lg font-medium transition-colors cursor-pointer flex items-center gap-1.5"
                        >
                          <LogOut className="w-4 h-4" /> Выйти
                        </button>
                      </div>
                    ) : (
                      <button
                        onClick={handleSignIn}
                        className="px-4 py-2 bg-blue-600 hover:bg-blue-700 text-white rounded-xl font-semibold shadow-sm transition-all text-sm flex items-center gap-2 cursor-pointer"
                      >
                        Подключить Диск
                      </button>
                    )}
                  </div>

                  <div className="p-6">
                    {user ? (
                      <div className="space-y-4">
                        <div className="flex items-center justify-between">
                          <span className="text-sm font-semibold text-slate-600 flex items-center gap-2">
                            <FolderOpen className="text-amber-500 w-4 h-4" /> Папка «ИИ Помощник Учителя»
                          </span>
                          <button
                            onClick={refreshFiles}
                            disabled={loadingFiles}
                            className="p-1 px-2.5 bg-slate-100 hover:bg-slate-200 active:bg-slate-300 text-slate-500 border border-slate-200 rounded-lg text-xs font-semibold flex items-center gap-1.5 transition-colors cursor-pointer"
                          >
                            <RefreshCw className={cn("w-3.5 h-3.5", loadingFiles && "animate-spin")} /> Обновить
                          </button>
                        </div>

                        {loadingFiles && savedFiles.length === 0 ? (
                          <div className="flex flex-col items-center justify-center py-10 space-y-2 text-slate-400">
                            <Loader2 className="w-8 h-8 animate-spin text-blue-500" />
                            <span className="text-xs">Загрузка ваших конспектов...</span>
                          </div>
                        ) : savedFiles.length > 0 ? (
                          <div className="divide-y divide-slate-100 max-h-[250px] overflow-y-auto pr-1">
                            {savedFiles.map((file) => {
                              const isDoc = file.mimeType.includes('document') || file.name.endsWith('.docx') || file.mimeType.includes('vnd.google-apps.document');
                              const isXls = file.mimeType.includes('sheet') || file.name.endsWith('.xlsx');
                              return (
                                <div key={file.id} className="py-3 flex items-center justify-between gap-4 h-14">
                                  <div className="flex items-center gap-3 min-w-0">
                                    <div className={cn(
                                      "p-2 rounded-lg shrink-0",
                                      isDoc ? "bg-blue-50 text-blue-600" : isXls ? "bg-green-50 text-green-600" : "bg-slate-50 text-slate-600"
                                    )}>
                                      {isDoc ? <FileText className="w-4 h-4" /> : isXls ? <TableIcon className="w-4 h-4" /> : <FileText className="w-4 h-4" />}
                                    </div>
                                    <span className="text-sm font-medium text-slate-700 truncate block mr-1" title={file.name}>
                                      {file.name.replace(/\.[^/.]+$/, "")}
                                    </span>
                                  </div>
                                  <div className="flex items-center gap-2">
                                    <span className="text-xs text-slate-400 hidden sm:inline text-right min-w-[70px]">
                                      {new Date(file.createdTime).toLocaleDateString()}
                                    </span>
                                    <a
                                      href={file.webViewLink}
                                      target="_blank"
                                      rel="noopener noreferrer"
                                      className="p-1 px-3 text-blue-600 hover:bg-blue-50 rounded-lg text-xs font-semibold flex items-center gap-1 shrink-0 transition-colors"
                                    >
                                      Открыть <ExternalLink className="w-3 h-3" />
                                    </a>
                                  </div>
                                </div>
                              );
                            })}
                          </div>
                        ) : (
                          <div className="text-center py-10 border border-dashed border-slate-200 rounded-2xl bg-slate-50/50">
                            <FolderOpen className="w-8 h-8 text-slate-300 mx-auto mb-2" />
                            <p className="text-slate-500 text-sm font-medium">Ваш портфель пока пуст</p>
                            <p className="text-xs text-slate-400 mt-1 max-w-sm mx-auto">
                              Сгенерируйте и сохраните свою первую технологическую карту — она мгновенно появится в вашем Google Диске!
                            </p>
                          </div>
                        )}
                      </div>
                    ) : (
                      <div className="grid grid-cols-1 md:grid-cols-3 gap-6 py-4">
                        <div className="space-y-1">
                          <div className="text-lg font-bold text-slate-800">1. Подключите Диск</div>
                          <p className="text-sm text-slate-500">Авторизуйтесь через Google одним кликом для доступа к вашим папкам.</p>
                        </div>
                        <div className="space-y-1">
                          <div className="text-lg font-bold text-slate-800">2. Сохраняйте в облако</div>
                          <p className="text-sm text-slate-500">Автоматически сохраняйте в Google Документы, Word, Excel или PDF.</p>
                        </div>
                        <div className="space-y-1">
                          <div className="text-lg font-bold text-slate-800">3. Редактируйте вместе</div>
                          <p className="text-sm text-slate-500">Делитесь ссылкой на карты со своими коллегами и завучем.</p>
                        </div>
                      </div>
                    )}
                  </div>
                </motion.div>
              </div>
            ) : loading ? (
              <motion.div
                key="loading"
                initial={{ opacity: 0 }}
                animate={{ opacity: 1 }}
                exit={{ opacity: 0 }}
                className="flex flex-col items-center justify-center py-20 space-y-6"
              >
                <div className="relative">
                  <Loader2 className="w-16 h-16 text-blue-600 animate-spin" />
                  <Sparkles className="w-6 h-6 text-yellow-400 absolute -top-2 -right-2 animate-bounce" />
                </div>
                <div className="text-center">
                  <h3 className="text-xl font-bold text-slate-800">Анализируем методические данные...</h3>
                  <p className="text-slate-500 mt-2">Ищем лучшие практики 4К в интернете. Это займет около 15-30 секунд.</p>
                </div>
              </motion.div>
            ) : (
              <motion.div
                key="result"
                initial={{ opacity: 0, y: 20 }}
                animate={{ opacity: 1, y: 0 }}
                className="space-y-6"
              >
                <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 mb-2">
                  <button
                    onClick={() => {
                      setResult(null);
                      setDriveUploadSuccess(null);
                      setDriveUploadError(null);
                    }}
                    className="flex items-center text-slate-600 hover:text-blue-600 font-medium transition-colors cursor-pointer"
                  >
                    <ArrowLeft className="w-4 h-4 mr-2" />
                    Вернуться к редактированию
                  </button>
                  
                  <div className="flex flex-wrap items-center gap-3">
                    <button
                      onClick={handleCopy}
                      className={cn(
                        "flex items-center px-4 py-2 rounded-xl font-medium transition-all border cursor-pointer",
                        copied 
                          ? "bg-green-50 text-green-600 border-green-200" 
                          : "bg-white text-slate-700 border-slate-200 hover:border-blue-300 hover:bg-blue-50"
                      )}
                    >
                      {copied ? <Check className="w-4 h-4 mr-2" /> : <Copy className="w-4 h-4 mr-2" />}
                      {copied ? 'Скопировано' : 'Копировать'}
                    </button>
                    <div className="flex items-center bg-white border border-slate-200 rounded-xl overflow-hidden shadow-sm">
                      <button
                        onClick={handleDownloadMd}
                        title="Скачать Markdown"
                        className="p-2 hover:bg-slate-50 text-slate-600 border-r border-slate-100 transition-colors cursor-pointer"
                      >
                        <Download className="w-4 h-4" />
                      </button>
                      <button
                        onClick={handleDownloadWord}
                        title="Скачать Word"
                        className="p-2 hover:bg-blue-50 text-blue-600 border-r border-slate-100 transition-colors cursor-pointer"
                      >
                        <FileText className="w-4 h-4" />
                      </button>
                      <button
                        onClick={handleDownloadExcel}
                        title="Скачать Excel"
                        className="p-2 hover:bg-green-50 text-green-600 transition-colors cursor-pointer"
                      >
                        <TableIcon className="w-4 h-4" />
                      </button>
                    </div>
                  </div>
                </div>

                {/* Google Drive Saver Section */}
                <div className="bg-white rounded-3xl shadow-xl border border-slate-200 overflow-hidden p-6 md:p-8 space-y-6">
                  <div className="flex items-center gap-3">
                    <div className="p-2 bg-blue-600 rounded-xl text-white shadow-md shadow-blue-100">
                      <Cloud className="w-5 h-5" />
                    </div>
                    <div>
                      <h3 className="font-bold text-slate-800 text-lg">Сохранить карту на Google Диск</h3>
                      <p className="text-xs text-slate-500">Экспортируйте карту прямо в ваше персональное облако Google</p>
                    </div>
                  </div>

                  {/* Errors and Success banners */}
                  {driveUploadSuccess && (
                    <div 
                      className="p-4 bg-green-50 border border-green-200 text-green-700 rounded-xl text-sm leading-relaxed"
                      dangerouslySetInnerHTML={{ __html: driveUploadSuccess }}
                    />
                  )}
                  {driveUploadError && (
                    <div className="p-4 bg-red-50 border border-red-200 text-red-700 rounded-xl text-sm">
                      {driveUploadError}
                    </div>
                  )}

                  {!gdriveToken ? (
                    <div className="bg-slate-50 border border-slate-100 rounded-2xl p-6 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                      <div className="space-y-1">
                        <div className="font-bold text-slate-800">Подключите Google Диск в один клик</div>
                        <p className="text-xs text-slate-500 max-w-lg">После входа вы сможете сохранять свои технологические карты в Google Документы для дальнейшего редактирования.</p>
                      </div>
                      <button
                        onClick={handleSignIn}
                        className="px-5 py-3 bg-blue-600 hover:bg-blue-700 text-white font-bold rounded-xl transition-all shadow-sm flex items-center justify-center gap-2 cursor-pointer shrink-0"
                      >
                        <Cloud className="w-4 h-4" />
                        Подключить Диск
                      </button>
                    </div>
                  ) : (
                    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                      <button
                        onClick={() => handleSaveToDrive('gdoc')}
                        disabled={isSavingToDrive}
                        className="p-4 bg-blue-50/50 hover:bg-blue-50 text-blue-700 border border-blue-100 rounded-2xl transition-all text-left flex flex-col justify-between gap-3 group cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed"
                      >
                        <div className="p-2.5 bg-blue-600 text-white rounded-xl w-fit group-hover:scale-105 transition-transform">
                          <FileText className="w-5 h-5" />
                        </div>
                        <div>
                          <div className="font-bold text-slate-800 text-sm">В Google Документы</div>
                          <div className="text-[11px] text-slate-500 mt-0.5">Создать живой документ в облаке</div>
                        </div>
                      </button>

                      <button
                        onClick={() => handleSaveToDrive('docx')}
                        disabled={isSavingToDrive}
                        className="p-4 bg-indigo-50/50 hover:bg-indigo-50 text-indigo-700 border border-indigo-100 rounded-2xl transition-all text-left flex flex-col justify-between gap-3 group cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed"
                      >
                        <div className="p-2.5 bg-indigo-600 text-white rounded-xl w-fit group-hover:scale-105 transition-transform">
                          <FileText className="w-5 h-5" />
                        </div>
                        <div>
                          <div className="font-bold text-slate-800 text-sm">Файл Word (.docx)</div>
                          <div className="text-[11px] text-slate-500 mt-0.5">Сохранить как Word-файл в Диск</div>
                        </div>
                      </button>

                      <button
                        onClick={() => handleSaveToDrive('xlsx')}
                        disabled={isSavingToDrive}
                        className="p-4 bg-green-50/50 hover:bg-green-50 text-green-700 border border-green-100 rounded-2xl transition-all text-left flex flex-col justify-between gap-3 group cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed"
                      >
                        <div className="p-2.5 bg-green-600 text-white rounded-xl w-fit group-hover:scale-105 transition-transform">
                          <TableIcon className="w-5 h-5" />
                        </div>
                        <div>
                          <div className="font-bold text-slate-800 text-sm">Таблица Excel (.xlsx)</div>
                          <div className="text-[11px] text-slate-500 mt-0.5">Сохранить таблицу в Диск</div>
                        </div>
                      </button>

                      <button
                        onClick={() => handleSaveToDrive('md')}
                        disabled={isSavingToDrive}
                        className="p-4 bg-slate-100/50 hover:bg-slate-100 text-slate-700 border border-slate-200 rounded-2xl transition-all text-left flex flex-col justify-between gap-3 group cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed"
                      >
                        <div className="p-2.5 bg-slate-800 text-white rounded-xl w-fit group-hover:scale-105 transition-transform">
                          <FileSpreadsheet className="w-5 h-5" />
                        </div>
                        <div>
                          <div className="font-bold text-slate-800 text-sm">Markdown (.md)</div>
                          <div className="text-[11px] text-slate-500 mt-0.5">Форматированный текстовый файл</div>
                        </div>
                      </button>
                    </div>
                  )}

                  {isSavingToDrive && (
                    <div className="flex items-center gap-3 text-slate-500 text-sm font-medium py-1">
                      <Loader2 className="w-4 h-4 animate-spin text-blue-500 shrink-0" />
                      Пожалуйста, подождите. Создаем документ и загружаем его на Google Диск...
                    </div>
                  )}
                </div>

                <div 
                  ref={resultRef}
                  className="bg-white rounded-3xl shadow-xl border border-slate-200 overflow-hidden"
                >
                  <div className="bg-slate-50 border-bottom border-slate-200 px-6 py-4 flex items-center justify-between">
                    <div className="flex items-center">
                      <div className="w-3 h-3 rounded-full bg-red-400 mr-2" />
                      <div className="w-3 h-3 rounded-full bg-yellow-400 mr-2" />
                      <div className="w-3 h-3 rounded-full bg-green-400" />
                    </div>
                    <span className="text-xs font-mono text-slate-400 uppercase tracking-widest">Technological Map v1.0</span>
                  </div>
                  
                  <div className="p-6 md:p-10 prose prose-slate max-w-none prose-headings:text-slate-800 prose-strong:text-slate-900 prose-table:border prose-table:border-slate-200 prose-th:bg-slate-50 prose-th:p-3 prose-td:p-3 prose-td:border prose-td:border-slate-100">
                    <ReactMarkdown>{result || ''}</ReactMarkdown>
                  </div>
                </div>
              </motion.div>
            )}
          </AnimatePresence>
        </main>

        {/* Footer */}
        <footer className="mt-20 text-center text-slate-400 text-sm">
          <p>© 2026 ИИ Помощник Учителя. Разработано для начальной школы.</p>
          <p className="mt-1 italic">Все данные базируются на реальных методических материалах из сети Интернет.</p>
        </footer>
      </div>
    </div>
  );
}
