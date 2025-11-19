import React, { useState, useEffect, useMemo } from 'react';
import * as XLSX from 'xlsx';
import { StudentView } from './components/StudentView';
import { TeacherDashboard } from './components/TeacherDashboard';
import { StudentLogin } from './components/StudentLogin';
import { inferSchemaFromData } from './services/geminiService';
import { SheetData, DataSchema, StudentProfile } from './types';
import { GraduationCap, Loader2, RefreshCcw } from 'lucide-react';

const App: React.FC = () => {
  // App Mode: 'loading' | 'teacher' | 'student'
  const [mode, setMode] = useState<'loading' | 'teacher' | 'student'>('loading');
  const [error, setError] = useState<string | null>(null);

  // Data State
  const [rawData, setRawData] = useState<SheetData[]>([]);
  const [schema, setSchema] = useState<DataSchema | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  
  // Student Selection State
  const [classes, setClasses] = useState<string[]>([]);
  const [selectedClass, setSelectedClass] = useState<string>('');
  const [selectedName, setSelectedName] = useState<string>('');
  const [currentStudent, setCurrentStudent] = useState<StudentProfile | null>(null);

  // Initial Load: Check for 'sheet' param
  useEffect(() => {
    const params = new URLSearchParams(window.location.search);
    const sheetUrl = params.get('sheet');

    if (sheetUrl) {
      setMode('student');
      fetchSheetData(sheetUrl);
    } else {
      setMode('teacher');
    }
  }, []);

  const fetchSheetData = async (url: string) => {
    setIsProcessing(true);
    setError(null);
    try {
      const response = await fetch(url);
      if (!response.ok) throw new Error('Failed to fetch sheet data');
      
      const blob = await response.blob();
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const data = e.target?.result;
          const wb = XLSX.read(data, { type: 'binary' });
          const wsname = wb.SheetNames[0];
          const ws = wb.Sheets[wsname];
          const json = XLSX.utils.sheet_to_json(ws) as SheetData[];
          handleDataLoaded(json);
        } catch (parseError) {
          console.error(parseError);
          setError("Could not parse the spreadsheet. Ensure it is a valid CSV.");
          setIsProcessing(false);
        }
      };
      reader.readAsBinaryString(blob);
    } catch (err) {
      console.error(err);
      setError("Could not load the sheet. Please check the URL and internet connection.");
      setIsProcessing(false);
    }
  };

  const handleDataLoaded = async (data: SheetData[]) => {
    if (data.length === 0) {
      setIsProcessing(false);
      return;
    }
    
    setIsProcessing(true);
    setRawData(data);
    
    try {
      const inferredSchema = await inferSchemaFromData(data);
      setSchema(inferredSchema);
    } catch (e) {
      console.error("Schema inference failed", e);
      const keys = Object.keys(data[0]);
      setSchema({
        nameKey: keys[0],
        classKey: keys.length > 1 ? keys[1] : '',
        subjectKeys: keys.slice(2)
      });
    } finally {
      setIsProcessing(false);
    }
  };

  // Extract Classes
  useEffect(() => {
    if (rawData.length > 0 && schema && schema.classKey) {
      const uniqueClasses = Array.from(new Set(
        rawData.map(row => String(row[schema.classKey] || 'Unassigned')).filter(Boolean)
      )).sort();
      setClasses(uniqueClasses);
    }
  }, [rawData, schema]);

  // Filter Students
  const filteredStudents = useMemo(() => {
    if (!schema || rawData.length === 0) return [];
    
    return rawData
      .filter(row => {
        if (!schema.classKey || classes.length === 0) return true;
        if (!selectedClass) return false;
        return String(row[schema.classKey] || 'Unassigned') === selectedClass;
      })
      .map(row => String(row[schema.nameKey]))
      .sort();
  }, [rawData, schema, selectedClass, classes]);

  // View Result Action
  const handleViewResults = () => {
    if (!schema || !selectedName) return;

    const studentRow = rawData.find(row => String(row[schema.nameKey]) === selectedName);
    if (!studentRow) return;

    const marks = schema.subjectKeys.map(subject => {
      const val = studentRow[subject];
      const score = typeof val === 'number' ? val : parseFloat(String(val)) || 0;
      return { subject, score };
    }).filter(m => m.score >= 0);

    const profile: StudentProfile = {
      name: String(studentRow[schema.nameKey]),
      className: schema.classKey ? String(studentRow[schema.classKey]) : 'N/A',
      marks,
      raw: studentRow
    };

    setCurrentStudent(profile);
  };

  // Teacher manually setting URL from dashboard (preview)
  const handleTeacherPreview = (url: string) => {
    fetchSheetData(url);
    setMode('student'); // Switch to student view to preview
  };

  // Render Logic
  return (
    <div className="min-h-screen bg-slate-50 flex flex-col">
      <nav className="bg-white border-b border-slate-200 sticky top-0 z-50">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between">
          <div className="flex items-center gap-2">
            <div className="bg-indigo-600 p-2 rounded-lg">
              <GraduationCap className="w-6 h-6 text-white" />
            </div>
            <span className="font-bold text-xl text-slate-800 tracking-tight">GradeWise AI</span>
          </div>
          {mode === 'student' && !window.location.search.includes('sheet') && (
             <button 
               onClick={() => { setMode('teacher'); setRawData([]); setSchema(null); setCurrentStudent(null); }}
               className="text-sm font-medium text-slate-500 hover:text-indigo-600"
             >
               Back to Dashboard
             </button>
          )}
        </div>
      </nav>

      <main className="flex-grow p-4 md:p-8">
        <div className="max-w-7xl mx-auto h-full">
          
          {/* Error State */}
          {error && (
            <div className="max-w-md mx-auto mt-10 p-6 bg-red-50 text-red-700 rounded-xl border border-red-200 text-center">
              <p className="font-semibold">{error}</p>
              <button onClick={() => window.location.reload()} className="mt-4 text-sm underline">Retry</button>
            </div>
          )}

          {/* Loading State */}
          {isProcessing && (
             <div className="flex flex-col items-center justify-center h-[60vh]">
              <Loader2 className="w-16 h-16 text-indigo-600 animate-spin mb-6" />
              <h2 className="text-2xl font-semibold text-slate-800 mb-2">Loading Results...</h2>
              <p className="text-slate-500 max-w-md text-center">
                Analyzing the grade sheet structure securely.
              </p>
            </div>
          )}

          {/* Teacher Mode */}
          {mode === 'teacher' && !isProcessing && (
            <TeacherDashboard 
              onDataLoaded={(data) => {
                handleDataLoaded(data);
                setMode('student'); // Switch to preview
              }} 
              onSheetUrlSet={handleTeacherPreview}
            />
          )}

          {/* Student Mode */}
          {mode === 'student' && !isProcessing && !error && (
            <>
              {currentStudent ? (
                <StudentView 
                  student={currentStudent} 
                  onBack={() => setCurrentStudent(null)} 
                />
              ) : (
                schema && (
                  <StudentLogin
                    classes={classes}
                    selectedClass={selectedClass}
                    onSelectClass={(c) => { setSelectedClass(c); setSelectedName(''); }}
                    students={filteredStudents}
                    selectedName={selectedName}
                    onSelectName={setSelectedName}
                    onSubmit={handleViewResults}
                    canSubmit={!!selectedName}
                    loading={false}
                  />
                )
              )}
            </>
          )}

        </div>
      </main>
    </div>
  );
};

export default App;