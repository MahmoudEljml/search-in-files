import { useState } from "react";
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
  fileName: string;
  rows: ExcelRow[];
}

interface SearchResult {
  fileName: string;
  row: ExcelRow;
}

export default function MainPage() {
  const [filesData, setFilesData] = useState<FileData[]>([]);
  const [searchTerm, setSearchTerm] = useState("");
  const [results, setResults] = useState<SearchResult[]>([]);
  const [isSearching, setIsSearching] = useState(false);

  // حالة التحكم بالأعمدة
  const [allColumns, setAllColumns] = useState<string[]>([]);
  const [selectedColumns, setSelectedColumns] = useState<Set<string>>(new Set());

  // دالة قراءة ملفات الـ Excel وتحويلها لبيانات JSON
  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = e.target.files;
    if (!files) return;

    const loadedFiles: FileData[] = [];
    const columnsSet = new Set<string>();

    const promises = Array.from(files).map((file) => {
      return new Promise<void>((resolve) => {
        const reader = new FileReader();
        reader.onload = (evt) => {
          const data = evt.target?.result;
          if (data) {
            const workbook = XLSX.read(data, { type: "binary" });
            let allRows: ExcelRow[] = [];

            workbook.SheetNames.forEach((sheetName) => {
              const sheet = workbook.Sheets[sheetName];
              const json: ExcelRow[] = XLSX.utils.sheet_to_json(sheet);

              // استخراج أسماء الأعمدة من البيانات
              json.forEach(row => {
                Object.keys(row).forEach(key => columnsSet.add(key));
              });

              allRows = [...allRows, ...json];
            });

            loadedFiles.push({
              fileName: file.name,
              rows: allRows,
            });
          }
          resolve();
        };
        reader.readAsBinaryString(file);
      });
    });

    Promise.all(promises).then(() => {
      setFilesData((prev) => [...prev, ...loadedFiles]);
      setAllColumns(Array.from(columnsSet).sort());
      setSelectedColumns(new Set()); // إعادة تعيين الاختيار عند رفع ملفات جديدة
    });
  };

  // معالجة اختيار/إلغاء اختيار الأعمدة للعرض
  const handleColumnToggle = (columnName: string) => {
    const newSelection = new Set(selectedColumns);
    if (newSelection.has(columnName)) {
      newSelection.delete(columnName);
    } else {
      newSelection.add(columnName);
    }
    setSelectedColumns(newSelection);
  };

  // تحديد/إلغاء تحديد الكل للأعمدة المعروضة
  const handleSelectAllColumns = () => {
    if (selectedColumns.size === allColumns.length) {
      setSelectedColumns(new Set());
    } else {
      setSelectedColumns(new Set(allColumns));
    }
  };

  // دالة البحث الذكية (تبحث دائماً في كل الأعمدة لضمان جلب النتائج بدقة وسهولة)
  const handleSearch = () => {
    if (!searchTerm.trim()) return;
    setIsSearching(true);

    setTimeout(() => {
      const searchResults: SearchResult[] = [];

      filesData.forEach((file) => {
        file.rows.forEach((row) => {
          // البحث يتم هنا دائماً في كل الأعمدة لمنع تصفير النتائج عند تغيير الفلتر
          const isMatch = Object.values(row).some((val) =>
            val !== null && val !== undefined && String(val).toLowerCase().includes(searchTerm.toLowerCase())
          );

          if (isMatch) {
            searchResults.push({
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

        {/* الكرت الأول: رفع الملفات */}
        <Card className="border-border bg-card text-card-foreground">
          <CardHeader>
            <CardTitle className="text-base font-bold">1. تحميل ملفات الـ Excel</CardTitle>
            {/* <CardDescription className="text-muted-foreground">يمكنك تحديد ملف واحد أو عدة ملفات (.xlsx) معاً</CardDescription> */}
          </CardHeader>
          <CardContent className="space-y-3">
            <Input
              type="file"
              accept=".xlsx, .xls"
              multiple
              onChange={handleFileUpload}
              className="cursor-pointer file:bg-muted file:text-foreground file:border-0 file:rounded-md"
            />
            {filesData.length > 0 && (
              <p className="text-sm font-semibold text-emerald-600 dark:text-emerald-400">
                ✓ تم تجهيز وتحميل {filesData.length} ملف(ات) للبحث.
              </p>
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
              {/* <CardDescription className="text-muted-foreground">
                اختر الأعمدة التي ترغب في ظهورها بجدول النتائج (يتم البحث دائماً في كل البيانات لسهولة العثور عليها).
              </CardDescription> */}
            </CardHeader>
            <CardContent>
              <div className="flex flex-wrap gap-3 max-h-40 overflow-y-auto p-1 border rounded-md bg-muted/20">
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
                <p className="text-xs text-muted-foreground mt-2 text-left">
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
                            {/* فلترة الأعمدة المعروضة بناءً على اختيار المستخدم فقط */}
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