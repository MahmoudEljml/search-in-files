import { useState, useMemo, useEffect } from "react";
import * as XLSX from "xlsx";
import { Input } from "@/components/ui/input";
import { Button } from "@/components/ui/button";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";
import { Table, TableBody, TableCell, TableHead, TableHeader, TableRow } from "@/components/ui/table";
import { Checkbox } from "@/components/ui/checkbox";

type ExcelCellValue = string | number | boolean | Date | null | undefined;

interface ExcelRow {
  [key: string]: ExcelCellValue;
}

interface FileData {
  id: string;
  fileName: string;
  rows: ExcelRow[];
  columns: string[];
  size: number;
}

interface SearchResult {
  fileId: string;
  fileName: string;
  row: ExcelRow;
}

// ==========================================
// إعدادات ودوال IndexedDB للتعامل مع المتصفح
// ==========================================
const DB_NAME = "ExcelSearchAppDB";
const STORE_NAME = "uploaded_files";

function openDB(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: "id" });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function saveFileToDB(file: FileData): Promise<void> {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, "readwrite");
    const store = transaction.objectStore(STORE_NAME);
    store.put(file);
    transaction.oncomplete = () => resolve();
    transaction.onerror = () => reject(transaction.error);
  });
}

async function deleteFileFromDB(id: string): Promise<void> {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, "readwrite");
    const store = transaction.objectStore(STORE_NAME);
    store.delete(id);
    transaction.oncomplete = () => resolve();
    transaction.onerror = () => reject(transaction.error);
  });
}

async function getAllFilesFromDB(): Promise<FileData[]> {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction(STORE_NAME, "readonly");
    const store = transaction.objectStore(STORE_NAME);
    const request = store.getAll();
    request.onsuccess = () => resolve(request.result || []);
    request.onerror = () => reject(request.error);
  });
}
// ==========================================

export default function MainPage() {
  const [filesData, setFilesData] = useState<FileData[]>([]);
  
  // تهيئة كلمة البحث من localStorage مباشرة عند التحميل
  const [searchTerm, setSearchTerm] = useState<string>(() => {
    if (typeof window !== "undefined") {
      return localStorage.getItem("savedSearchTerm") || "";
    }
    return "";
  });
  
  const [results, setResults] = useState<SearchResult[]>([]);
  const [isSearching, setIsSearching] = useState(false);
  const [isLoadingDB, setIsLoadingDB] = useState(true);

  const [selectedColumns, setSelectedColumns] = useState<Set<string>>(new Set());

  // حفظ كلمة البحث في localStorage مع كل تغيير
  useEffect(() => {
    localStorage.setItem("savedSearchTerm", searchTerm);
  }, [searchTerm]);

  // جلب الملفات من IndexedDB عند فتح التطبيق
  useEffect(() => {
    getAllFilesFromDB()
      .then((savedFiles) => {
        setFilesData(savedFiles);
      })
      .catch((err) => {
        console.error("فشل جلب الملفات المخزنة محلياً:", err);
      })
      .finally(() => {
        setIsLoadingDB(false);
      });
  }, []);

  const allColumns = useMemo(() => {
    const columnsSet = new Set<string>();
    filesData.forEach((file) => {
      file.columns.forEach((col) => columnsSet.add(col));
    });
    return Array.from(columnsSet).sort();
  }, [filesData]);

  useEffect(() => {
    setSelectedColumns((prev) => {
      const updated = new Set<string>();
      prev.forEach((col) => {
        if (allColumns.includes(col)) {
          updated.add(col);
        }
      });
      return updated;
    });
  }, [allColumns]);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files) return;

    const loadedFiles: FileData[] = [];

    const promises = Array.from(files).map((file) => {
      return new Promise<void>((resolve) => {
        const reader = new FileReader();
        reader.onload = async (evt) => {
          const data = evt.target?.result;
          if (data) {
            const workbook = XLSX.read(data, { type: "binary" });
            let allRows: ExcelRow[] = [];
            const fileColumnsSet = new Set<string>();

            workbook.SheetNames.forEach((sheetName) => {
              const sheet = workbook.Sheets[sheetName];
              const json: ExcelRow[] = XLSX.utils.sheet_to_json(sheet);
              
              json.forEach((row) => {
                Object.keys(row).forEach((key) => fileColumnsSet.add(key));
              });

              allRows = [...allRows, ...json];
            });

            const fileObj: FileData = {
              id: Date.now().toString() + Math.random().toString(36).substring(2, 9),
              fileName: file.name,
              rows: allRows,
              columns: Array.from(fileColumnsSet),
              size: file.size,
            };

            try {
              await saveFileToDB(fileObj);
              loadedFiles.push(fileObj);
            } catch (err) {
              console.error(`فشل حفظ الملف ${file.name} في قاعدة البيانات المحلية`, err);
            }
          }
          resolve();
        };
        reader.readAsBinaryString(file);
      });
    });

    Promise.all(promises).then(() => {
      setFilesData((prev) => [...prev, ...loadedFiles]);
      e.target.value = ''; 
    });
  };

  const handleRemoveFile = async (fileId: string) => {
    try {
      await deleteFileFromDB(fileId);
      setFilesData((prev) => prev.filter((file) => file.id !== fileId));
      setResults((prev) => prev.filter((result) => result.fileId !== fileId));
    } catch (err) {
      console.error("فشل حذف الملف من قاعدة البيانات المحلية:", err);
    }
  };

  const handleColumnToggle = (columnName: string) => {
    const newSelection = new Set(selectedColumns);
    if (newSelection.has(columnName)) {
      newSelection.delete(columnName);
    } else {
      newSelection.add(columnName);
    }
    setSelectedColumns(newSelection);
  };

  const handleSelectAllColumns = () => {
    if (selectedColumns.size === allColumns.length) {
      setSelectedColumns(new Set());
    } else {
      setSelectedColumns(new Set(allColumns));
    }
  };

  const handleSearch = () => {
    if (!searchTerm.trim()) return;
    setIsSearching(true);

    setTimeout(() => {
      const searchResults: SearchResult[] = [];

      filesData.forEach((file) => {
        file.rows.forEach((row) => {
          const isMatch = Object.values(row).some((val) =>
            val !== null && val !== undefined && String(val).toLowerCase().includes(searchTerm.toLowerCase())
          );

          if (isMatch) {
            searchResults.push({
              fileId: file.id,
              fileName: file.fileName,
              row: row,
            });
          }
        });
      });

      setResults(searchResults);
      setIsSearching(false);
    }, 50);
  };

  return (
    <div className="min-h-screen bg-background text-foreground p-4 md:p-8" style={{ direction: "rtl" }}>
      <div className="max-w-4xl mx-auto space-y-6">

        {isLoadingDB && (
          <div className="text-center py-4 text-sm text-muted-foreground animate-pulse">
            جاري استعادة ملفاتك المحفوظة محلياً...
          </div>
        )}

        {/* الكرت الأول: رفع الملفات */}
        <Card className="border-border bg-card text-card-foreground">
          <CardHeader>
            <CardTitle className="text-base font-bold">1. تحميل ملفات الـ Excel</CardTitle>
          </CardHeader>
          <CardContent className="space-y-4">
            <Input
              type="file"
              accept=".xlsx, .xls"
              multiple
              onChange={handleFileUpload}
              className="cursor-pointer file:bg-muted file:text-foreground file:border-0 file:rounded-md"
            />
            
            {filesData.length > 0 && (
              <div className="space-y-2 mt-4 bg-muted/20 p-3 rounded-lg border border-border/50">
                <p className="text-sm font-semibold text-emerald-600 dark:text-emerald-400">
                  ✓ تم تحميل وتجهيز {filesData.length} ملف(ات) للبحث تلقائياً.
                </p>
                <div className="flex flex-col gap-2 max-h-52 overflow-y-auto pr-1">
                  {filesData.map((file, index) => {
                    const isDuplicate = filesData.some((otherFile, otherIdx) => 
                      otherIdx !== index && 
                      otherFile.size === file.size && 
                      otherFile.rows.length === file.rows.length
                    );

                    return (
                      <div 
                        key={file.id} 
                        // تم تحسين الألوان هنا لتتوافق تماماً مع Dark/Light Mode في Tailwind
                        className={`flex flex-col sm:flex-row sm:items-center justify-between gap-2 bg-background px-3 py-2 rounded-md border text-sm transition-colors duration-200 ${
                          isDuplicate ? 'border-amber-500/50 bg-amber-50 dark:bg-amber-950/30' : 'border-border'
                        }`}
                      >
                        <div className="flex flex-col truncate max-w-full sm:max-w-[65%]">
                          <span className="truncate font-medium" title={file.fileName}>{file.fileName}</span>
                          {isDuplicate && (
                            <span className="text-[11px] text-amber-600 dark:text-amber-400 font-bold mt-0.5 animate-pulse">
                              ⚠️ تنبيه: تم رفع هذا الملف مرتين (نفس المساحه وعدد الأسطر)!
                            </span>
                          )}
                        </div>
                        <div className="flex items-center justify-between sm:justify-end gap-3">
                          {isDuplicate && (
                            <span className="text-xs font-semibold text-amber-700 dark:text-amber-400 bg-amber-100 dark:bg-amber-900/50 px-2 py-0.5 rounded border border-amber-200 dark:border-amber-800/50">
                              ملف مكرر
                            </span>
                          )}
                          <Button 
                            variant="destructive" 
                            size="sm" 
                            onClick={() => handleRemoveFile(file.id)}
                            className="h-7 text-xs font-medium"
                          >
                            حذف الملف
                          </Button>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}
          </CardContent>
        </Card>

        {/* الكرت الثاني: تحديد أعمدة العرض */}
        {filesData.length > 0 && allColumns.length > 0 && (
          <Card className="border-border bg-card text-card-foreground">
            <CardHeader>
              <div className="flex items-center justify-between">
                <CardTitle className="text-base font-bold">2. تحديد الأعمدة المراد عرضها</CardTitle>
                <Button variant="ghost" size="sm" onClick={handleSelectAllColumns} className="text-xs">
                  {selectedColumns.size === allColumns.length ? "إلغاء تحديد الكل" : "تحديد الكل"}
                </Button>
              </div>
            </CardHeader>
            <CardContent>
              <div className="flex flex-wrap gap-3 max-h-40 overflow-y-auto p-2 border rounded-md bg-muted/20">
                {allColumns.map((col) => (
                  <div key={col} className="flex items-center space-x-2 space-x-reverse bg-background px-2 py-1 rounded border">
                    <Checkbox
                      id={`col-${col}`}
                      checked={selectedColumns.has(col)}
                      onCheckedChange={() => handleColumnToggle(col)}
                    />
                    <label
                      htmlFor={`col-${col}`}
                      className="text-sm font-medium leading-none peer-disabled:cursor-not-allowed peer-disabled:opacity-70 cursor-pointer"
                    >
                      {col}
                    </label>
                  </div>
                ))}
              </div>
              {selectedColumns.size > 0 && (
                <p className="text-xs text-muted-foreground mt-2 text-right">
                  سيتم عرض هذه الأعمدة فقط في الجدول: {selectedColumns.size} أعمدة محددة.
                </p>
              )}
            </CardContent>
          </Card>
        )}

        {/* الكرت الثالث: شريط البحث */}
        <Card className="border-border bg-card text-card-foreground">
          <CardHeader>
            <CardTitle className="text-base font-bold">
              {filesData.length > 0 && allColumns.length > 0 ? "3. ابحث عن منتج محدد" : "2. ابحث عن منتج محدد"}
            </CardTitle>
          </CardHeader>
          <CardContent>
            <form
              onSubmit={(e) => {
                e.preventDefault();
                handleSearch();
              }}
              className="flex gap-2"
            >
              <Input
                type="text"
                placeholder="أدخل اسم المنتج، كود المنتج..."
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                className="flex-grow text-right bg-background text-foreground"
              />
              <Button
                type="submit"
                disabled={filesData.length === 0 || isSearching}
              >
                {isSearching ? "جاري البحث..." : "بحث"}
              </Button>
            </form>
          </CardContent>
        </Card>

        {/* الكرت الرابع: جدول عرض النتائج */}
        {results.length > 0 ? (
          <Card className="border-border bg-card text-card-foreground overflow-hidden">
            <CardHeader className="bg-muted/40 py-3">
              <CardTitle className="text-base font-bold">النتائج المطابقة ({results.length})</CardTitle>
            </CardHeader>
            <CardContent className="p-0">
              <div className="w-full overflow-x-auto">
                <Table className="w-full min-w-[400px] md:min-w-full table-fixed">
                  <TableHeader>
                    <TableRow className="border-border hover:bg-transparent">
                      <TableHead className="text-right font-bold w-1/4 text-muted-foreground">اسم الملف</TableHead>
                      {selectedColumns.size > 0 ? (
                        selectedColumns.size === allColumns.length ? (
                          <TableHead className="text-right font-bold w-3/4 text-muted-foreground">البيانات المتطابقة (كل الأعمدة)</TableHead>
                        ) : (
                          <TableHead className="text-right font-bold w-3/4 text-muted-foreground">البيانات المحددة</TableHead>
                        )
                      ) : (
                        <TableHead className="text-right font-bold w-3/4 text-muted-foreground">البيانات المتطابقة</TableHead>
                      )}
                    </TableRow>
                  </TableHeader>
                  <TableBody>
                    {results.map((result, idx) => (
                      <TableRow key={idx} className="border-border hover:bg-muted/30">
                        <TableCell className="font-medium text-foreground text-xs md:text-sm w-1/4 break-all whitespace-normal">
                          {result.fileName}
                        </TableCell>
                        <TableCell className="w-3/4">
                          <div className="flex flex-wrap gap-1.5 w-full">
                            {Object.entries(result.row)
                              .filter(([key]) => selectedColumns.size === 0 || selectedColumns.has(key))
                              .map(([key, value]) => (
                                <div key={key} className="bg-muted text-muted-foreground px-2 py-1 rounded text-xs border border-border/40 whitespace-normal break-words">
                                  <span className="font-bold text-foreground/80">{key}:</span>{" "}
                                  <span className="text-foreground">{String(value)}</span>
                                </div>
                              ))}
                          </div>
                        </TableCell>
                      </TableRow>
                    ))}
                  </TableBody>
                </Table>
              </div>
            </CardContent>
          </Card>
        ) : (
          searchTerm && !isSearching && (
            <div className="text-center py-8 text-muted-foreground text-sm">
              لم نجد نتائج تطابق "{searchTerm}" في الملفات المرفوعة.
            </div>
          )
        )}

      </div>
    </div>
  );
}