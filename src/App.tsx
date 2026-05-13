/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useMemo } from 'react';
import * as XLSX from 'xlsx';
import { diffWordsWithSpace } from 'diff';
import { Upload, FileSpreadsheet, MessageSquare, ChevronRight, StickyNote, X, Check, BarChart2, Eye, EyeOff } from 'lucide-react';
import { cn } from './lib/utils';

const MAX_FILE_SIZE_BYTES = 5 * 1024 * 1024; // 5MB
const MAX_SHEETS = 10;
const MAX_ROWS_PER_SHEET = 5000;
const ALLOWED_EXTENSIONS = ['.xlsx', '.xls'];
const ALLOWED_MIME_TYPES = [
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  'application/vnd.ms-excel',
  'application/octet-stream', // Some browsers do not provide a precise Excel MIME.
];

// Define the row type based on the expected Excel columns
interface ExcelRow {
  session: string;
  turn: number;
  query: string;
  
  // LUI specific
  '单作用域'?: string;
  '多作用域'?: string;
  '模糊意图'?: string;
  model_output?: string;
  processed_text?: string;
  output_content_answer?: string;
  
  // GUI specific
  original_text?: string;
  output_text?: string;
  operation?: string;
  raw_output?: string;
  
  // Selection specific
  selection?: string;
}

export default function App() {
  const [data, setData] = useState<ExcelRow[]>([]);
  const [dataType, setDataType] = useState<'LUI' | 'GUI' | null>(null);
  const [selectedSession, setSelectedSession] = useState<string | null>(null);
  const [selectedTurn, setSelectedTurn] = useState<number | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [allNotes, setAllNotes] = useState<Record<string, string>>({});
  const [isNotesOpen, setIsNotesOpen] = useState(false);

  type EvalStatus = 'pass' | 'fail' | null;
  interface TurnEvaluation {
    status: EvalStatus;
    reason?: string;
  }
  const [evaluations, setEvaluations] = useState<Record<string, TurnEvaluation>>({});
  const [isStatsOpen, setIsStatsOpen] = useState(false);
  const [hideRemoved, setHideRemoved] = useState(false);
  const [fileName, setFileName] = useState<string>('');
  const [sheetNames, setSheetNames] = useState<string[]>([]);

  const isValidExcelFile = (file: File) => {
    const lowerName = file.name.toLowerCase();
    const hasValidExtension = ALLOWED_EXTENSIONS.some((ext) => lowerName.endsWith(ext));
    const hasValidMimeType = !file.type || ALLOWED_MIME_TYPES.includes(file.type);
    return hasValidExtension && hasValidMimeType;
  };

  const handleEval = (key: string, status: EvalStatus) => {
    setEvaluations(prev => ({
      ...prev,
      [key]: { ...prev[key], status, reason: status === 'pass' ? '' : prev[key]?.reason }
    }));
  };

  const handleEvalReason = (key: string, reason: string) => {
    setEvaluations(prev => ({
      ...prev,
      [key]: { ...prev[key], reason }
    }));
  };

  const processFile = (file: File) => {
    if (!isValidExcelFile(file)) {
      alert('请上传有效的 Excel 文件（.xlsx 或 .xls）。');
      return;
    }

    if (file.size > MAX_FILE_SIZE_BYTES) {
      alert(`文件过大，请上传小于 ${Math.floor(MAX_FILE_SIZE_BYTES / 1024 / 1024)}MB 的 Excel 文件。`);
      return;
    }

    const reader = new FileReader();
    setFileName(file.name);
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        if (typeof bstr !== 'string') {
          throw new Error("文件内容不是有效的字符串格式");
        }
        
        const wb = XLSX.read(bstr, { type: 'binary' });
        if (wb.SheetNames.length > MAX_SHEETS) {
          throw new Error(`工作表数量过多（${wb.SheetNames.length}），最多支持 ${MAX_SHEETS} 个。`);
        }
        setSheetNames(wb.SheetNames);
        
        let rawData: any[] = [];
        for (const sheetName of wb.SheetNames) {
          const ws = wb.Sheets[sheetName];
          const ref = ws['!ref'];
          if (ref) {
            const range = XLSX.utils.decode_range(ref);
            const rowCount = range.e.r - range.s.r + 1;
            if (rowCount > MAX_ROWS_PER_SHEET) {
              throw new Error(`工作表 "${sheetName}" 行数过多（${rowCount}），最多支持 ${MAX_ROWS_PER_SHEET} 行。`);
            }
          }
          const sheetData = XLSX.utils.sheet_to_json(ws) as any[];
          rawData = rawData.concat(sheetData);
        }
        
        let parsedData: ExcelRow[] = [];
        
        const sanitizeText = (val: any) => val ? String(val).replace(/__NL__/g, '\n').replace(/\\n\\n/g, '\n').replace(/\\n/g, '\n') : '';
        
        const getSession = (row: any) => row.session ?? row.session_id;
        const getTurn = (row: any) => row.turn ?? row['轮次'] ?? row.turn_id;
        const getOutputText = (row: any) => row.output_text ?? row.processed_text ?? row['修改后完整内容'];
        const getRawOutput = (row: any) => row.raw_output ?? row.model_output ?? row['原始返回'];
        const getOriginalText = (row: any) => row.original_text ?? row.selection ?? row.select ?? row['选区'] ?? row['用户选区'];
        const getModelOutput = (row: any) => row.model_output ?? row.raw_output ?? row['原始返回'];
        const getProcessedText = (row: any) => row.processed_text ?? row.output_text ?? row['修改后完整内容'];
        const getSelection = (row: any) => row.selection ?? row.select ?? row['选区'] ?? row['用户选区'];
        
        const validRows = rawData.filter(row => getSession(row) != null && row.query != null);
        
        const rawSessionState: Record<string, { occurrence: number, lastTurn: number, totalOccurrences: number }> = {};
        let previousRawSession: string | null = null;
        
        // Pre-pass to count total occurrences and detect restarts
        validRows.forEach(row => {
          const rawSession = String(getSession(row) ?? '');
          const turnVal = getTurn(row);
          const turn = turnVal != null ? Number(turnVal) : null;
          
          if (!rawSessionState[rawSession]) {
            rawSessionState[rawSession] = { occurrence: 1, lastTurn: turn ?? 1, totalOccurrences: 1 };
          } else {
            const state = rawSessionState[rawSession];
            let isNewSession = false;
            if (turn != null) {
              if (turn <= state.lastTurn || turn === 1) {
                isNewSession = true;
              }
            } else {
              if (previousRawSession !== rawSession) {
                isNewSession = true;
              }
            }
            
            if (isNewSession) {
              state.totalOccurrences++;
              state.lastTurn = turn ?? 1;
            } else {
              if (turn != null) state.lastTurn = turn;
              else state.lastTurn++;
            }
          }
          previousRawSession = rawSession;
        });

        // Reset state for actual mapping
        Object.keys(rawSessionState).forEach(k => {
          rawSessionState[k].occurrence = 1;
          rawSessionState[k].lastTurn = 0;
        });
        previousRawSession = null;

        parsedData = validRows.map(row => {
          const rawSession = String(getSession(row) ?? '');
          const state = rawSessionState[rawSession];
          const turnVal = getTurn(row);
          const turn = turnVal != null ? Number(turnVal) : null;
          
          let isNewSession = false;
          if (state.lastTurn > 0) {
            if (turn != null) {
              if (turn <= state.lastTurn || turn === 1) {
                isNewSession = true;
              }
            } else {
              if (previousRawSession !== rawSession) {
                isNewSession = true;
              }
            }
          }
          
          if (isNewSession) {
            state.occurrence++;
          }
          
          const actualTurn = turn ?? (isNewSession ? 1 : state.lastTurn + 1);
          state.lastTurn = actualTurn;
          previousRawSession = rawSession;
          
          let sessionAlias = rawSession;
          if (state.totalOccurrences > 1) {
            sessionAlias = `${rawSession}（${state.occurrence}）`;
          }
          
          let original_text = getOriginalText(row) != null ? sanitizeText(getOriginalText(row)) : undefined;
          let selection = sanitizeText(getSelection(row));
          
          return {
            session: sessionAlias,
            turn: actualTurn,
            query: sanitizeText(row.query),
            '单作用域': sanitizeText(row['单作用域']),
            '多作用域': sanitizeText(row['多作用域']),
            '模糊意图': sanitizeText(row['模糊意图']),
            model_output: sanitizeText(getModelOutput(row)),
            processed_text: sanitizeText(getProcessedText(row)),
            output_content_answer: sanitizeText(row.output_content_answer),
            original_text,
            output_text: sanitizeText(getOutputText(row)),
            operation: sanitizeText(row.operation),
            raw_output: sanitizeText(getRawOutput(row)),
            selection,
          };
        });

        // Sort by session and turn
        parsedData.sort((a, b) => {
          if (a.session === b.session) {
            return a.turn - b.turn;
          }
          return a.session.localeCompare(b.session, undefined, { numeric: true, sensitivity: 'base' });
        });

        if (parsedData.length > 0) {
          // Auto-detect type based on the first row's available fields
          let detectedType: 'LUI' | 'GUI' = 'LUI';
          const firstRow = parsedData[0];
          if (firstRow.operation || (firstRow.output_text && firstRow.original_text && !firstRow['单作用域'])) {
            detectedType = 'GUI';
          }
          
          setDataType(detectedType);
          setData(parsedData);
          setSelectedSession(parsedData[0].session);
          setSelectedTurn(parsedData[0].turn);
        } else {
          alert(`无法在上传的文件中找到有效的数据。请确保包含 session 和 query 列。`);
        }
      } catch (error) {
        alert(`读取文档失败，原因: ${error instanceof Error ? error.message : String(error)}`);
      }
    };
    
    reader.onerror = () => {
      alert("读取文档失败，文件可能已损坏或无法读取。");
    };
    
    try {
      reader.readAsBinaryString(file);
    } catch (error) {
      alert(`读取文档失败，原因: ${error instanceof Error ? error.message : String(error)}`);
    }
  };

  // Parse Excel file
  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) processFile(file);
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file && isValidExcelFile(file)) {
      processFile(file);
    } else {
      alert('请上传有效的 Excel 文件 (.xlsx 或 .xls)');
    }
  };

  // Group data by session
  const sessions = useMemo(() => {
    const grouped = new Map<string, ExcelRow[]>();
    for (const row of data) {
      if (!grouped.has(row.session as string)) {
        grouped.set(row.session as string, []);
      }
      grouped.get(row.session as string)!.push(row);
    }
    return grouped;
  }, [data]);

  const sessionList = Array.from(sessions.keys());
  const currentSessionData = selectedSession ? sessions.get(selectedSession) || [] : [];
  
  // Find current and previous turn data
  const currentTurnData = currentSessionData.find(r => r.turn === selectedTurn);
  const previousTurnData = currentSessionData.find(r => r.turn === (selectedTurn || 1) - 1);

  // Extract AI reply based on turn
  const getAIReply = (row: ExcelRow) => {
    const textToMatch = row.model_output || row.raw_output || row['原始返回'] || row.processed_text || row.output_text || '';
    const sessionHasSelection = currentSessionData.some(r => 
      r.selection || r.original_text
    );
    
    if (dataType === 'LUI' && row.turn === 1 && !sessionHasSelection) {
      return '输出了全文';
    }
    const match = textToMatch.match(/<<<TRANSITION>>>([\s\S]*?)(?:<<<|$)/);
    return match ? match[1].trim() : '已为您输出文本。';
  };

  // Extract badges
  const getBadges = (row: ExcelRow) => {
    const badges = [];
    if (dataType === 'LUI') {
      if (row['单作用域'] && row['单作用域'] !== '/') badges.push({ label: row['单作用域'], type: 'single' });
      if (row['多作用域'] && row['多作用域'] !== '/') badges.push({ label: row['多作用域'], type: 'multi' });
      if (row['模糊意图'] && row['模糊意图'] !== '/') badges.push({ label: row['模糊意图'], type: 'fuzzy' });
    } else {
      if (row.operation && row.operation !== '/') badges.push({ label: row.operation, type: 'single' });
    }
    return badges;
  };

  // Compute Diff
  const diffResult = useMemo(() => {
    if (!currentTurnData) return [];
    
    if (dataType === 'GUI') {
      const originalText = currentTurnData.original_text || '';
      const outputText = currentTurnData.output_text || '';
      return diffWordsWithSpace(originalText, outputText);
    } else {
      const currentText = currentTurnData.processed_text || '';
      
      if (currentTurnData.turn === 1) {
        const baseText = currentTurnData.selection || currentTurnData.original_text;
        if (!baseText && currentTurnData.output_content_answer) {
          return [{ value: currentTurnData.output_content_answer, added: false, removed: false }];
        }
        if (baseText) {
          const cleanBaseText = baseText.replace(/<user selected area start>/g, '').replace(/<user selected area end>/g, '');
          return diffWordsWithSpace(cleanBaseText, currentText);
        }
        return [{ value: currentText, added: false, removed: false }];
      } else {
        const turn1Data = currentSessionData.find(r => r.turn === 1);
        const turn1UsedOutputContentAnswer = turn1Data && !(turn1Data.selection || turn1Data.original_text) && turn1Data.output_content_answer;
        
        if (currentTurnData.turn === 2 && turn1UsedOutputContentAnswer) {
          return diffWordsWithSpace(turn1Data.output_content_answer || '', currentText);
        }
        
        const baseText = currentTurnData.selection || currentTurnData.original_text;
        if (baseText) {
          const cleanBaseText = baseText.replace(/<user selected area start>/g, '').replace(/<user selected area end>/g, '');
          return diffWordsWithSpace(cleanBaseText, currentText);
        }
        const previousText = previousTurnData?.processed_text || '';
        return diffWordsWithSpace(previousText, currentText);
      }
    }
  }, [currentTurnData, previousTurnData, currentSessionData, dataType]);

  if (data.length === 0) {
    return (
      <div className="h-screen w-screen flex flex-col items-center justify-center bg-gray-50">
        <div className="bg-white p-12 rounded-2xl shadow-xl flex flex-col items-center max-w-2xl w-full text-center">
          <div className="bg-blue-100 p-4 rounded-full mb-6">
            <FileSpreadsheet className="w-16 h-16 text-blue-600" />
          </div>
          <h1 className="text-2xl font-bold text-gray-800 mb-3">Upload AI Test Data</h1>
          <p className="text-gray-500 mb-8 leading-relaxed">
            Please select the type of data you want to upload.
          </p>
          
          <div className="w-full">
            <div 
              className={cn(
                "border-2 border-dashed rounded-xl p-10 flex flex-col items-center transition-all",
                isDragging ? "border-blue-400 bg-blue-50" : "border-gray-200 hover:border-blue-300 hover:bg-gray-50"
              )}
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onDrop={(e) => handleDrop(e)}
            >
              <h2 className="text-lg font-bold text-gray-800 mb-2">Upload Data</h2>
              <p className="text-sm text-gray-500 mb-6 text-center">
                Drag and drop your Excel file here, or click to browse.
                <br />
                <span className="text-xs mt-2 block">Supports both LUI and GUI data formats.</span>
              </p>
              <label className="px-8 py-3 bg-blue-600 text-white rounded-full font-medium cursor-pointer hover:bg-blue-700 transition-colors shadow-sm">
                Select File
                <input type="file" accept=".xlsx, .xls" className="hidden" onChange={(e) => handleFileUpload(e)} />
              </label>
            </div>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="flex flex-col h-screen bg-gray-50 text-gray-900 font-sans">
      {/* Top Navigation Bar */}
      <div className="bg-white border-b border-gray-200 flex flex-col px-4 py-2 shadow-sm z-20 shrink-0">
        <div className="flex items-center justify-between mb-2">
          <div className="flex items-center gap-4 border-r border-gray-200 pr-4 mr-4 shrink-0">
            <h1 className="text-lg font-semibold flex items-center gap-2">
              <MessageSquare className="w-5 h-5 text-blue-600" />
              <span className="hidden sm:inline">AI Data Viewer</span>
            </h1>
            <div className="flex items-center gap-2">
              <label className="flex items-center justify-center px-3 py-1.5 bg-blue-50 text-blue-600 rounded-md border border-blue-200 cursor-pointer hover:bg-blue-100 transition-colors">
                <Upload className="w-4 h-4 mr-2" />
                <span className="text-sm font-medium">Upload Data</span>
                <input type="file" accept=".xlsx, .xls" className="hidden" onChange={(e) => handleFileUpload(e)} />
              </label>
              <button
                onClick={() => setIsStatsOpen(true)}
                className="flex items-center justify-center px-3 py-1.5 bg-indigo-50 text-indigo-600 rounded-md border border-indigo-200 cursor-pointer hover:bg-indigo-100 transition-colors"
              >
                <BarChart2 className="w-4 h-4 mr-2" />
                <span className="text-sm font-medium">Statistics</span>
              </button>
            </div>
          </div>
          
          {fileName && (
            <div className="flex-1 flex flex-col items-end text-right overflow-hidden">
              <div className="text-sm font-medium text-gray-700 truncate w-full" title={fileName}>
                {fileName}
              </div>
              {sheetNames.length > 0 && (
                <div className="text-xs text-gray-500 truncate w-full" title={sheetNames.join(', ')}>
                  Sheets: {sheetNames.join(', ')}
                </div>
              )}
            </div>
          )}
        </div>
        
        {/* Horizontal Session List */}
        <div className="flex-1 overflow-x-auto flex items-center gap-2 pb-1">
          {sessionList.length === 0 ? (
            <div className="text-sm text-gray-400 italic">No data loaded</div>
          ) : (
            sessionList.map(session => {
              const sessionTurns = sessions.get(session) || [];
              const isFullyEvaluated = sessionTurns.length > 0 && sessionTurns.every(turn => {
                const evalStatus = evaluations[`${session}-${turn.turn}`]?.status;
                return evalStatus === 'pass' || evalStatus === 'fail';
              });
              
              return (
                <button
                  key={session}
                  onClick={() => {
                    setSelectedSession(session);
                    const firstTurn = sessionTurns[0]?.turn || 1;
                    setSelectedTurn(firstTurn);
                  }}
                  className={cn(
                    "whitespace-nowrap px-3 py-1.5 rounded-full text-sm flex items-center transition-colors shrink-0 border",
                    selectedSession === session 
                      ? (isFullyEvaluated ? "bg-green-600 text-white border-green-600 font-medium shadow-sm" : "bg-blue-600 text-white border-blue-600 font-medium shadow-sm")
                      : (isFullyEvaluated ? "bg-green-50 text-green-700 border-green-300 hover:bg-green-100" : "bg-white text-gray-600 border-gray-200 hover:bg-gray-50 hover:border-gray-300")
                  )}
                >
                  <span>Session {session}</span>
                  <span className={cn(
                    "ml-2 text-[10px] px-1.5 py-0.5 rounded-full",
                    selectedSession === session 
                      ? (isFullyEvaluated ? "bg-green-500 text-white" : "bg-blue-500 text-white") 
                      : (isFullyEvaluated ? "bg-green-200 text-green-800" : "bg-gray-100 text-gray-500")
                  )}>
                    {sessionTurns.length} turns
                  </span>
                </button>
              );
            })
          )}
        </div>
      </div>

      {/* Main Content */}
      <div className="flex-1 flex overflow-hidden">
        {/* Left Column: Conversation Flow (40%) */}
        <div className="w-2/5 border-r border-gray-200 bg-gray-50 flex flex-col h-full">
          <div className="p-4 border-b border-gray-200 bg-white shadow-sm z-10">
            <h2 className="text-base font-semibold text-gray-800">Conversation Flow</h2>
            <p className="text-xs text-gray-500 mt-1">Session: {selectedSession}</p>
          </div>
          <div className="flex-1 overflow-y-auto p-4 space-y-6">
            {currentSessionData.map((row, index) => {
              const badges = getBadges(row);
              const isSelected = row.turn === selectedTurn;
              
              return (
                <div 
                  key={`${row.turn}-${index}`} 
                  className={cn(
                    "flex flex-col space-y-3 p-3 rounded-lg transition-all cursor-pointer border-2",
                    isSelected ? "border-blue-400 bg-blue-50/30 shadow-sm" : "border-transparent hover:border-gray-200"
                  )}
                  onClick={() => setSelectedTurn(row.turn)}
                >
                  <div className="text-xs font-bold text-gray-400 uppercase tracking-wider">Turn {row.turn}</div>
                  
                  {/* User Message */}
                  <div className="flex flex-col items-end">
                    <div className="bg-blue-600 text-white px-4 py-2 rounded-2xl rounded-tr-sm max-w-[85%] shadow-sm">
                      <p className="text-sm whitespace-pre-wrap">{row.query || '(Empty query)'}</p>
                    </div>
                    {/* Badges */}
                    {badges.length > 0 && (
                      <div className="flex flex-wrap gap-1 mt-2 justify-end">
                        {badges.map((b, i) => (
                          <span 
                            key={i} 
                            className={cn(
                              "text-[10px] px-2 py-0.5 rounded-full font-medium border",
                              b.type === 'single' ? "bg-green-50 text-green-700 border-green-200" :
                              b.type === 'multi' ? "bg-purple-50 text-purple-700 border-purple-200" :
                              "bg-orange-50 text-orange-700 border-orange-200"
                            )}
                          >
                            {b.label}
                          </span>
                        ))}
                      </div>
                    )}
                  </div>

                  {/* AI Message */}
                  <div className="flex flex-col items-start mt-2">
                    <div className="bg-white border border-gray-200 text-gray-800 px-4 py-3 rounded-2xl rounded-tl-sm max-w-[90%] shadow-sm">
                      <p className="text-sm whitespace-pre-wrap font-mono text-gray-700 leading-relaxed">
                        {getAIReply(row) || '(No AI response)'}
                      </p>
                    </div>
                  </div>

                  {/* Evaluation Section */}
                  <div className="mt-3 pt-3 border-t border-gray-100 flex flex-col gap-2">
                    <div className="flex items-center justify-between">
                      <span className="text-xs text-gray-500 font-medium">Evaluation:</span>
                      <div className="flex items-center gap-2">
                        <button
                          onClick={(e) => { e.stopPropagation(); handleEval(`${selectedSession}-${row.turn}`, 'pass'); }}
                          className={cn("px-2 py-1 text-xs rounded-md flex items-center gap-1 transition-colors", evaluations[`${selectedSession}-${row.turn}`]?.status === 'pass' ? "bg-green-100 text-green-700 font-bold border border-green-300" : "bg-gray-100 text-gray-600 hover:bg-green-50 border border-transparent")}
                        >
                          <Check className="w-3 h-3" /> 通过
                        </button>
                        <button
                          onClick={(e) => { e.stopPropagation(); handleEval(`${selectedSession}-${row.turn}`, 'fail'); }}
                          className={cn("px-2 py-1 text-xs rounded-md flex items-center gap-1 transition-colors", evaluations[`${selectedSession}-${row.turn}`]?.status === 'fail' ? "bg-red-100 text-red-700 font-bold border border-red-300" : "bg-gray-100 text-gray-600 hover:bg-red-50 border border-transparent")}
                        >
                          <X className="w-3 h-3" /> 不通过
                        </button>
                      </div>
                    </div>
                    {evaluations[`${selectedSession}-${row.turn}`]?.status === 'fail' && (
                      <input
                        type="text"
                        placeholder="请输入不通过的理由..."
                        value={evaluations[`${selectedSession}-${row.turn}`]?.reason || ''}
                        onChange={(e) => handleEvalReason(`${selectedSession}-${row.turn}`, e.target.value)}
                        onClick={(e) => e.stopPropagation()}
                        className="w-full text-xs p-2 border border-red-200 rounded bg-red-50 text-red-800 focus:outline-none focus:ring-1 focus:ring-red-400 placeholder-red-300"
                      />
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        {/* Right Column: Diff Editor (60%) */}
        <div className="w-3/5 bg-white flex flex-col h-full">
          <div className="p-4 border-b border-gray-200 flex justify-between items-center bg-white shadow-sm z-10">
            <h2 className="text-base font-semibold text-gray-800">文本演变编辑器 (Text Evolution Editor)</h2>
            {(() => {
              let currentLength = 0;
              let previousLength = 0;
              let diff = 0;
              let diffPercent = 0;
              let showDiff = false;

              if (dataType === 'GUI') {
                currentLength = currentTurnData?.output_text?.length || 0;
                previousLength = currentTurnData?.original_text?.length || 0;
                diff = currentLength - previousLength;
                showDiff = true;
              } else {
                if (currentTurnData?.turn === 1) {
                  const baseText = currentTurnData?.selection || currentTurnData?.original_text;
                  if (!baseText && currentTurnData?.output_content_answer) {
                    currentLength = currentTurnData.output_content_answer.length;
                    previousLength = 0;
                    showDiff = false;
                  } else if (baseText) {
                    const cleanBaseText = baseText.replace(/<user selected area start>/g, '').replace(/<user selected area end>/g, '');
                    currentLength = currentTurnData?.processed_text?.length || 0;
                    previousLength = cleanBaseText.length;
                    showDiff = true;
                  } else {
                    currentLength = currentTurnData?.processed_text?.length || 0;
                    previousLength = 0;
                    showDiff = false;
                  }
                } else {
                  const turn1Data = currentSessionData.find(r => r.turn === 1);
                  const turn1UsedOutputContentAnswer = turn1Data && !(turn1Data.selection || turn1Data.original_text) && turn1Data.output_content_answer;
                  
                  if (currentTurnData?.turn === 2 && turn1UsedOutputContentAnswer) {
                    currentLength = currentTurnData?.processed_text?.length || 0;
                    previousLength = turn1Data.output_content_answer?.length || 0;
                    showDiff = true;
                  } else {
                    const baseText = currentTurnData?.selection || currentTurnData?.original_text;
                    if (baseText) {
                      const cleanBaseText = baseText.replace(/<user selected area start>/g, '').replace(/<user selected area end>/g, '');
                      currentLength = currentTurnData?.processed_text?.length || 0;
                      previousLength = cleanBaseText.length;
                      showDiff = true;
                    } else {
                      currentLength = currentTurnData?.processed_text?.length || 0;
                      previousLength = previousTurnData?.processed_text?.length || 0;
                      showDiff = !!previousTurnData;
                    }
                  }
                }
                diff = currentLength - previousLength;
              }
              
              diffPercent = previousLength > 0 ? (diff / previousLength) * 100 : 0;
              
              return (
                <div className="flex items-center gap-2">
                  <div className="text-xs font-medium bg-gray-100 text-gray-600 px-3 py-1 rounded-full">
                    {currentLength} characters
                  </div>
                  {showDiff && (
                    <div className={cn(
                      "text-xs font-medium px-2 py-1 rounded-full",
                      diff > 0 ? "bg-green-100 text-green-700" : 
                      diff < 0 ? "bg-red-100 text-red-700" : 
                      "bg-gray-100 text-gray-500"
                    )}>
                      {diff > 0 ? '+' : ''}{diff} ({diff > 0 ? '+' : ''}{diffPercent.toFixed(1)}%)
                    </div>
                  )}
                </div>
              );
            })()}
          </div>
          
          <div className="flex-1 overflow-y-auto p-6">
            {currentTurnData ? (
              <div className="space-y-6">
                {(() => {
                  if (dataType === 'LUI') {
                    const selectionText = currentTurnData.selection;
                    if (selectionText) {
                      const match = selectionText.match(/<user selected area start>([\s\S]*?)<user selected area end>/);
                      const contentToShow = match && match[1] ? match[1].trim() : selectionText.trim();
                      if (contentToShow) {
                        return (
                          <div className="bg-yellow-50 border border-yellow-200 rounded-xl p-6 shadow-sm">
                            <h3 className="text-xs font-bold text-yellow-600 uppercase tracking-wider mb-4">
                              用户选区 (User Selected Area)
                            </h3>
                            <div className="text-base leading-loose font-sans text-yellow-900 whitespace-pre-wrap">
                              {contentToShow}
                            </div>
                          </div>
                        );
                      }
                    }
                  }
                  return null;
                })()}
                <div className="bg-gray-50 border border-gray-200 rounded-xl p-6 shadow-inner min-h-[200px]">
                  <div className="flex justify-between items-center mb-4 border-b border-gray-200 pb-2">
                    <h3 className="text-xs font-bold text-gray-400 uppercase tracking-wider">
                      {dataType === 'GUI' 
                        ? `Diff Comparison (Original vs Output)`
                        : (() => {
                            if (currentTurnData.turn === 1) {
                              const baseText = currentTurnData.selection || currentTurnData.original_text;
                              if (!baseText && currentTurnData.output_content_answer) {
                                return "Base Text (Turn 1 Output Content Answer)";
                              }
                              if (baseText) return "Diff Comparison (Selection/Original vs Model Output)";
                              return "Base Text (Turn 1)";
                            } else {
                              const turn1Data = currentSessionData.find(r => r.turn === 1);
                              const turn1UsedOutputContentAnswer = turn1Data && !(turn1Data.selection || turn1Data.original_text) && turn1Data.output_content_answer;
                              
                              if (currentTurnData.turn === 2 && turn1UsedOutputContentAnswer) {
                                return "Diff Comparison (Turn 1 Output Content Answer vs Turn 2)";
                              }
                              if (currentTurnData.selection || currentTurnData.original_text) {
                                return "Diff Comparison (Selection/Original vs Model Output)";
                              }
                              return `Diff Comparison (Turn ${previousTurnData?.turn} vs Turn ${currentTurnData.turn})`;
                            }
                          })()
                      }
                    </h3>
                    {diffResult.some(p => p.removed) && (
                      <button
                        onClick={() => setHideRemoved(!hideRemoved)}
                        className="flex items-center gap-1.5 text-xs font-medium text-gray-600 hover:text-gray-900 transition-colors bg-white border border-gray-200 hover:bg-gray-50 px-2.5 py-1 rounded-md shadow-sm"
                      >
                        {hideRemoved ? <Eye className="w-3.5 h-3.5" /> : <EyeOff className="w-3.5 h-3.5" />}
                        {hideRemoved ? "显示删减内容" : "隐藏删减内容"}
                      </button>
                    )}
                  </div>
                  <div className="text-base leading-loose font-sans text-gray-800 whitespace-pre-wrap">
                    {diffResult.map((part, index) => {
                      if (hideRemoved && part.removed) return null;
                      return (
                        <span
                          key={index}
                          className={cn(
                            "px-0.5 rounded-sm transition-colors",
                            part.added ? "bg-green-200 text-green-900 font-medium" :
                            part.removed ? "bg-red-200 text-red-900 line-through opacity-70" :
                            ""
                          )}
                        >
                          {part.value}
                        </span>
                      );
                    })}
                  </div>
                </div>
              </div>
            ) : (
              <div className="h-full flex items-center justify-center text-gray-400">
                Select a turn to view details
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Floating Notes Panel */}
      <div className="fixed bottom-6 right-6 z-50 flex flex-col items-end">
        {isNotesOpen && (
          <div className="bg-white rounded-xl shadow-2xl border border-gray-200 w-80 mb-4 overflow-hidden flex flex-col animate-in slide-in-from-bottom-2 fade-in duration-200">
            <div className="bg-gray-50 px-4 py-3 border-b border-gray-200 flex justify-between items-center">
              <h3 className="text-sm font-semibold text-gray-700 flex items-center gap-2">
                <StickyNote className="w-4 h-4 text-blue-500" />
                Notes / Remarks
              </h3>
              <button onClick={() => setIsNotesOpen(false)} className="text-gray-400 hover:text-gray-600 transition-colors">
                <X className="w-4 h-4" />
              </button>
            </div>
            <textarea
              className="w-full h-48 p-4 text-sm text-gray-700 resize-none focus:outline-none focus:ring-2 focus:ring-blue-500/50 transition-shadow"
              placeholder={`Type notes for Session ${selectedSession}, Turn ${selectedTurn}...`}
              value={allNotes[`${selectedSession}-${selectedTurn}`] || ''}
              onChange={(e) => setAllNotes(prev => ({
                ...prev,
                [`${selectedSession}-${selectedTurn}`]: e.target.value
              }))}
            />
          </div>
        )}
        <button
          onClick={() => setIsNotesOpen(!isNotesOpen)}
          className={cn(
            "text-white rounded-full p-3 shadow-lg flex items-center justify-center transition-all hover:scale-105 active:scale-95",
            isNotesOpen ? "bg-gray-800 hover:bg-gray-900" : "bg-blue-600 hover:bg-blue-700"
          )}
        >
          {isNotesOpen ? <X className="w-6 h-6" /> : <StickyNote className="w-6 h-6" />}
        </button>
      </div>

      {/* Statistics Modal */}
      {isStatsOpen && (
        <div className="fixed inset-0 bg-black/50 z-50 flex items-center justify-center p-4 backdrop-blur-sm">
          <div className="bg-white rounded-2xl shadow-2xl w-full max-w-4xl max-h-[85vh] flex flex-col animate-in fade-in zoom-in-95 duration-200">
            <div className="p-5 border-b border-gray-200 flex justify-between items-center bg-gray-50 rounded-t-2xl">
              <h2 className="text-lg font-bold text-gray-800 flex items-center gap-2">
                <BarChart2 className="w-5 h-5 text-indigo-600" />
                Evaluation Statistics
              </h2>
              <button onClick={() => setIsStatsOpen(false)} className="text-gray-400 hover:text-gray-600 transition-colors p-1 hover:bg-gray-200 rounded-full">
                <X className="w-5 h-5" />
              </button>
            </div>
            
            <div className="flex-1 overflow-y-auto p-6 space-y-8">
              {/* Summary Cards */}
              <div className="grid grid-cols-3 gap-4">
                <div className="bg-green-50 border border-green-100 p-4 rounded-xl flex flex-col items-center justify-center text-center">
                  <div className="text-green-600 font-bold text-3xl mb-1">
                    {(Object.values(evaluations) as TurnEvaluation[]).filter(e => e.status === 'pass').length}
                  </div>
                  <div className="text-green-800 text-sm font-medium">Passed (通过)</div>
                </div>
                <div className="bg-red-50 border border-red-100 p-4 rounded-xl flex flex-col items-center justify-center text-center">
                  <div className="text-red-600 font-bold text-3xl mb-1">
                    {(Object.values(evaluations) as TurnEvaluation[]).filter(e => e.status === 'fail').length}
                  </div>
                  <div className="text-red-800 text-sm font-medium">Failed (不通过)</div>
                </div>
                <div className="bg-gray-50 border border-gray-200 p-4 rounded-xl flex flex-col items-center justify-center text-center">
                  <div className="text-gray-600 font-bold text-3xl mb-1">
                    {data.length - (Object.values(evaluations) as TurnEvaluation[]).filter(e => e.status !== null).length}
                  </div>
                  <div className="text-gray-500 text-sm font-medium">Pending (未评估)</div>
                </div>
              </div>

              {/* Failed List */}
              <div>
                <h3 className="text-md font-bold text-red-800 mb-3 flex items-center gap-2 border-b border-red-100 pb-2">
                  <X className="w-5 h-5" /> Failed Turns
                </h3>
                <div className="space-y-2">
                  {(Object.entries(evaluations) as [string, TurnEvaluation][]).filter(([_, e]) => e.status === 'fail').length === 0 ? (
                    <div className="text-sm text-gray-500 italic">No failed turns yet.</div>
                  ) : (
                    (Object.entries(evaluations) as [string, TurnEvaluation][])
                      .filter(([_, e]) => e.status === 'fail')
                      .map(([key, evalData]) => {
                        const [s, t] = key.split('-');
                        return (
                          <div 
                            key={key} 
                            className="flex items-start justify-between bg-white border border-red-100 p-3 rounded-lg hover:border-red-300 cursor-pointer transition-colors shadow-sm"
                            onClick={() => {
                              setSelectedSession(s);
                              setSelectedTurn(Number(t));
                              setIsStatsOpen(false);
                            }}
                          >
                            <div>
                              <div className="font-medium text-sm text-gray-800 mb-1">Session {s} <span className="text-gray-400 mx-1">•</span> Turn {t}</div>
                              <div className="text-sm text-red-600 bg-red-50 inline-block px-2 py-1 rounded border border-red-100">
                                Reason: {evalData.reason || <span className="italic opacity-50">No reason provided</span>}
                              </div>
                            </div>
                            <ChevronRight className="w-4 h-4 text-gray-400 mt-1" />
                          </div>
                        );
                      })
                  )}
                </div>
              </div>

              {/* Passed List */}
              <div>
                <h3 className="text-md font-bold text-green-800 mb-3 flex items-center gap-2 border-b border-green-100 pb-2">
                  <Check className="w-5 h-5" /> Passed Turns
                </h3>
                <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 gap-2">
                  {(Object.entries(evaluations) as [string, TurnEvaluation][]).filter(([_, e]) => e.status === 'pass').length === 0 ? (
                    <div className="text-sm text-gray-500 italic col-span-full">No passed turns yet.</div>
                  ) : (
                    (Object.entries(evaluations) as [string, TurnEvaluation][])
                      .filter(([_, e]) => e.status === 'pass')
                      .map(([key]) => {
                        const [s, t] = key.split('-');
                        return (
                          <div 
                            key={key} 
                            className="flex items-center justify-between bg-white border border-green-100 p-2 rounded-lg hover:border-green-300 cursor-pointer transition-colors shadow-sm"
                            onClick={() => {
                              setSelectedSession(s);
                              setSelectedTurn(Number(t));
                              setIsStatsOpen(false);
                            }}
                          >
                            <span className="font-medium text-xs text-gray-700">Session {s} - Turn {t}</span>
                            <ChevronRight className="w-3 h-3 text-gray-400" />
                          </div>
                        );
                      })
                  )}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
