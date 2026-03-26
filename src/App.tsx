/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useRef } from 'react';
import ExcelJS from 'exceljs';
import { saveAs } from 'file-saver';
import * as XLSX from 'xlsx';
import { motion, AnimatePresence } from 'motion/react';
import { 
  Upload, 
  FileSpreadsheet, 
  Download, 
  AlertCircle, 
  CheckCircle2, 
  Info,
  Table as TableIcon,
  ChevronRight,
  Clock
} from 'lucide-react';
import { clsx, type ClassValue } from 'clsx';
import { twMerge } from 'tailwind-merge';

function cn(...inputs: ClassValue[]) {
  return twMerge(clsx(inputs));
}

// 필수 열 목록
const REQUIRED_COLUMNS = ['학기', '월일', '요일', '학년', '1학년', '2학년', '3학년', '구분', '내용'];

// 구분(Category) 목록
const CATEGORIES = ['자율활동', '동아리활동(스포츠)', '동아리활동(창체)', '봉사활동', '진로활동'];

interface ActivityData {
  [key: string]: any;
}

export default function App() {
  const [data, setData] = useState<ActivityData[]>([]);
  const [fileName, setFileName] = useState<string>('');
  const [error, setError] = useState<string | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setFileName(file.name);
    setError(null);
    setIsProcessing(true);

    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const bstr = event.target?.result;
        const workbook = XLSX.read(bstr, { type: 'binary' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json<ActivityData>(worksheet);

        if (jsonData.length === 0) {
          throw new Error('파일에 데이터가 없습니다.');
        }

        // 필수 열 확인
        const firstRow = jsonData[0];
        const missingColumns = REQUIRED_COLUMNS.filter(col => !(col in firstRow));
        
        if (missingColumns.length > 0) {
          throw new Error(`필수 열이 누락되었습니다: ${missingColumns.join(', ')}`);
        }

        setData(jsonData);
      } catch (err: any) {
        setError(err.message || '파일을 읽는 중 오류가 발생했습니다.');
        setData([]);
      } finally {
        setIsProcessing(false);
      }
    };
    reader.readAsBinaryString(file);
  };

  const processAndDownload = async () => {
    if (data.length === 0) return;

    const workbook = new ExcelJS.Workbook();

    for (const category of CATEGORIES) {
      const filteredData = data.filter(row => row['구분'] === category);
      if (filteredData.length === 0) continue;

      const worksheet = workbook.addWorksheet(category);

      // 시간 합계 계산
      const sum1 = filteredData.reduce((acc, row) => acc + (Number(row['1학년']) || 0), 0);
      const sum2 = filteredData.reduce((acc, row) => acc + (Number(row['2학년']) || 0), 0);
      const sum3 = filteredData.reduce((acc, row) => acc + (Number(row['3학년']) || 0), 0);

      // 1행: 제목
      const titleRow = worksheet.addRow(['창의적 체험활동 기록 분류 결과 - ' + category]);
      worksheet.mergeCells(1, 1, 1, REQUIRED_COLUMNS.length);
      titleRow.font = { name: '맑은 고딕', size: 14, bold: true, color: { argb: 'FF92400E' } };
      titleRow.alignment = { vertical: 'middle', horizontal: 'center' };
      titleRow.height = 30;
      titleRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF7ED' } };

      // 2행: 헤더 (합계 행을 아래로 내림)
      const headerRow = worksheet.addRow(REQUIRED_COLUMNS);
      headerRow.eachCell((cell) => {
        cell.font = { name: '맑은 고딕', size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF59E0B' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center' };
        cell.border = {
          top: { style: 'thin', color: { argb: 'FFD97706' } },
          left: { style: 'thin', color: { argb: 'FFD97706' } },
          bottom: { style: 'thin', color: { argb: 'FFD97706' } },
          right: { style: 'thin', color: { argb: 'FFD97706' } }
        };
      });
      headerRow.height = 22;

      // 데이터 행 추가 (3행부터 시작)
      filteredData.forEach((row, idx) => {
        const dataRow = worksheet.addRow(REQUIRED_COLUMNS.map(col => row[col]));
        // 데이터가 없는 셀도 포함하여 모든 열(1~9)에 스타일 적용
        for (let i = 1; i <= REQUIRED_COLUMNS.length; i++) {
          const cell = dataRow.getCell(i);
          cell.font = { name: '맑은 고딕', size: 9 };
          cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
          cell.border = {
            top: { style: 'thin', color: { argb: 'FFFDE68A' } },
            left: { style: 'thin', color: { argb: 'FFFDE68A' } },
            bottom: { style: 'thin', color: { argb: 'FFFDE68A' } },
            right: { style: 'thin', color: { argb: 'FFFDE68A' } }
          };
          // 줄무늬 효과 (데이터 유무와 상관없이 행 전체에 적용)
          if (idx % 2 === 1) {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFBEB' } };
          } else {
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
          }
        }
        dataRow.height = 20;
      });

      // 최하단: 학년별 합계 행 추가
      const footerSummaryRow = worksheet.addRow([
        '합계', 
        '', 
        '', 
        '', 
        `1학년: ${sum1}`, 
        `2학년: ${sum2}`, 
        `3학년: ${sum3}`, 
        '', 
        ''
      ]);
      footerSummaryRow.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FFB45309' } };
      footerSummaryRow.alignment = { vertical: 'middle', horizontal: 'center' };
      footerSummaryRow.height = 25;
      
      // 합계 행 스타일 및 테두리 적용
      for (let i = 1; i <= REQUIRED_COLUMNS.length; i++) {
        const cell = footerSummaryRow.getCell(i);
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFAF0' } };
        cell.border = {
          top: { style: 'medium', color: { argb: 'FFD97706' } },
          left: { style: 'thin', color: { argb: 'FFD97706' } },
          bottom: { style: 'medium', color: { argb: 'FFD97706' } },
          right: { style: 'thin', color: { argb: 'FFD97706' } }
        };
      }

      // 열 너비 자동 조정 (데이터 길이에 맞게 최적화)
      worksheet.columns.forEach((column) => {
        let maxLength = 0;
        column.eachCell!({ includeEmpty: true }, (cell, rowNumber) => {
          // 헤더와 데이터 행만 기준으로 너비 계산 (제목/합계행 제외)
          if (rowNumber < 2) return;
          
          const value = cell.value ? cell.value.toString() : '';
          // 한글은 2자, 영문/숫자는 1자로 계산하여 너비 산출
          let len = 0;
          for (let i = 0; i < value.length; i++) {
            len += value.charCodeAt(i) > 128 ? 2 : 1.1;
          }
          if (len > maxLength) maxLength = len;
        });
        // 여백 추가 및 최소/최대 너비 제한
        column.width = Math.min(Math.max(10, maxLength + 2), 50);
      });
    }

    // 파일 다운로드
    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    saveAs(blob, `분류결과_${fileName.split('.')[0]}.xlsx`);
  };

  return (
    <div className="min-h-screen bg-[#F8FAFC] text-[#1E293B] font-sans selection:bg-blue-100">
      {/* Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-10">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="bg-blue-600 p-2 rounded-lg">
              <FileSpreadsheet className="text-white w-6 h-6" />
            </div>
            <h1 className="text-xl font-bold tracking-tight text-slate-900">
              창체 기록 자동 분류 도구
            </h1>
          </div>
          <div className="flex items-center gap-2 text-sm text-slate-500 bg-slate-100 px-3 py-1.5 rounded-full">
            <Clock className="w-4 h-4" />
            <span>2026학년도 학교 현장용</span>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-8">
        {/* Instructions */}
        <section className="mb-8">
          <div className="bg-white rounded-2xl border border-slate-200 p-6 shadow-sm">
            <div className="flex items-start gap-4">
              <div className="bg-blue-50 p-3 rounded-xl">
                <Info className="text-blue-600 w-6 h-6" />
              </div>
              <div>
                <h2 className="text-lg font-semibold mb-2">사용 방법</h2>
                <ul className="space-y-2 text-slate-600 text-sm">
                  <li className="flex items-center gap-2">
                    <ChevronRight className="w-4 h-4 text-blue-500" />
                    창의적 체험활동 기록이 담긴 엑셀(.xlsx) 또는 CSV 파일을 준비하세요.
                  </li>
                  <li className="flex items-center gap-2">
                    <ChevronRight className="w-4 h-4 text-blue-500" />
                    필수 열: <span className="font-mono bg-slate-100 px-1 rounded text-slate-800">학기, 월일, 요일, 학년, 1학년, 2학년, 3학년, 구분, 내용</span>
                  </li>
                  <li className="flex items-center gap-2">
                    <ChevronRight className="w-4 h-4 text-blue-500" />
                    파일을 업로드하면 '구분' 항목별로 시트가 자동 분할되고 상단에 합계가 계산됩니다.
                  </li>
                </ul>
              </div>
            </div>
          </div>
        </section>

        {/* Upload Area */}
        <section className="mb-8">
          <div 
            onClick={() => fileInputRef.current?.click()}
            className={cn(
              "relative group cursor-pointer overflow-hidden",
              "border-2 border-dashed rounded-3xl p-12 transition-all duration-300",
              data.length > 0 ? "border-green-200 bg-green-50/30" : "border-slate-200 hover:border-blue-400 bg-white hover:bg-blue-50/30"
            )}
          >
            <input 
              type="file" 
              ref={fileInputRef}
              onChange={handleFileUpload}
              accept=".xlsx, .xls, .csv"
              className="hidden"
            />
            
            <div className="flex flex-col items-center text-center">
              <motion.div 
                initial={{ scale: 1 }}
                whileHover={{ scale: 1.1 }}
                className={cn(
                  "p-5 rounded-2xl mb-4 transition-colors duration-300",
                  data.length > 0 ? "bg-green-100 text-green-600" : "bg-blue-50 text-blue-600 group-hover:bg-blue-100"
                )}
              >
                {data.length > 0 ? <CheckCircle2 className="w-10 h-10" /> : <Upload className="w-10 h-10" />}
              </motion.div>
              
              <h3 className="text-xl font-bold mb-2">
                {fileName || "엑셀 파일을 여기에 드롭하거나 클릭하세요"}
              </h3>
              <p className="text-slate-500 text-sm">
                .xlsx, .xls, .csv 파일 지원 (최대 20MB)
              </p>
            </div>
          </div>
        </section>

        {/* Error Message */}
        <AnimatePresence>
          {error && (
            <motion.div 
              initial={{ opacity: 0, y: -10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: -10 }}
              className="mb-8 bg-red-50 border border-red-100 text-red-700 p-4 rounded-xl flex items-center gap-3"
            >
              <AlertCircle className="w-5 h-5 flex-shrink-0" />
              <p className="text-sm font-medium">{error}</p>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Preview & Action */}
        <AnimatePresence>
          {data.length > 0 && (
            <motion.div 
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              className="space-y-6"
            >
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <TableIcon className="w-5 h-5 text-slate-400" />
                  <h3 className="font-bold text-lg">데이터 미리보기 ({data.length}행)</h3>
                </div>
                <button 
                  onClick={processAndDownload}
                  className="bg-blue-600 hover:bg-blue-700 text-white px-6 py-3 rounded-xl font-bold flex items-center gap-2 shadow-lg shadow-blue-200 transition-all active:scale-95"
                >
                  <Download className="w-5 h-5" />
                  분석 및 다운로드
                </button>
              </div>

              <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden shadow-sm">
                <div className="overflow-x-auto max-h-[400px]">
                  <table className="w-full text-left text-sm border-collapse">
                    <thead className="bg-slate-50 sticky top-0 z-10 border-b border-slate-200">
                      <tr>
                        {REQUIRED_COLUMNS.map(col => (
                          <th key={col} className="px-4 py-3 font-semibold text-slate-700 whitespace-nowrap">
                            {col}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {data.slice(0, 10).map((row, idx) => (
                        <tr key={idx} className="hover:bg-slate-50/50 transition-colors">
                          {REQUIRED_COLUMNS.map(col => (
                            <td key={col} className="px-4 py-3 text-slate-600 truncate max-w-[200px]">
                              {row[col]}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                {data.length > 10 && (
                  <div className="p-4 bg-slate-50 text-center text-slate-500 text-xs border-t border-slate-200">
                    상위 10개 행만 표시 중입니다. 전체 데이터는 다운로드 파일에서 확인하세요.
                  </div>
                )}
              </div>
            </motion.div>
          )}
        </AnimatePresence>
      </main>

      {/* Footer */}
      <footer className="mt-auto py-12 border-t border-slate-200">
        <div className="max-w-7xl mx-auto px-4 text-center">
          <p className="text-slate-400 text-sm">
            © 2026 창체 기록 자동 분류 도구. 학교 현장의 업무 경감을 위해 제작되었습니다.
          </p>
        </div>
      </footer>
    </div>
  );
}
