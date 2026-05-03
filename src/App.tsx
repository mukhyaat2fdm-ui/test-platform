/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import * as React from 'react';
import { useState, useEffect, useMemo } from 'react';
import { 
  BookOpen, 
  Brain, 
  BarChart3, 
  GraduationCap, 
  ChevronRight, 
  ChevronLeft, 
  CheckCircle2, 
  AlertCircle, 
  Play, 
  Users, 
  LayoutDashboard,
  FileText,
  Gamepad2,
  Lightbulb,
  ArrowRight,
  School,
  Trophy,
  Upload,
  Download,
  Sparkles,
  Send,
  Info,
  User,
  HelpCircle,
  Calendar,
  Cloud,
  CloudUpload,
  Loader2,
  Globe,
  Folder,
  File,
  Trash2,
  Copy,
  Save,
  History,
  Share2
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { 
  BarChart, 
  Bar, 
  XAxis, 
  YAxis, 
  CartesianGrid, 
  Tooltip, 
  ResponsiveContainer, 
  RadarChart, 
  PolarGrid, 
  PolarAngleAxis, 
  PolarRadiusAxis, 
  Radar,
  Cell
} from 'recharts';

import { Button, buttonVariants } from '@/components/ui/button';
import { Card, CardContent, CardDescription, CardFooter, CardHeader, CardTitle } from '@/components/ui/card';
import { Tabs, TabsContent, TabsList, TabsTrigger } from '@/components/ui/tabs';
import { Progress } from '@/components/ui/progress';
import { Badge } from '@/components/ui/badge';
import { ScrollArea } from '@/components/ui/scroll-area';
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select';
import { Table, TableBody, TableCell, TableHead, TableHeader, TableRow } from '@/components/ui/table';

import { 
  Dialog, 
  DialogContent, 
  DialogDescription, 
  DialogHeader, 
  DialogTitle, 
  DialogTrigger 
} from '@/components/ui/dialog';
import { Question, BloomLevel, StudentResponse, BloomPerformance, PedagogicalAnalysis, LessonPlan, PublishedTest, Language } from './types';
import { generateQuestions, analyzeStudentPerformance, generateLessonPlan, parseQuestionsFromText } from './lib/gemini';
import { cn } from './lib/utils';
import { db, handleFirestoreError, OperationType } from './lib/firebase';
import { collection, onSnapshot, setDoc, doc, query, orderBy, deleteDoc } from 'firebase/firestore';
import * as mammoth from 'mammoth';
import * as XLSX from 'xlsx';
import { saveAs } from 'file-saver';
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } from 'docx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import pptxgen from 'pptxgenjs';
import * as pdfjs from 'pdfjs-dist';
import { QRCodeSVG } from 'qrcode.react';

// Configure pdfjs worker
pdfjs.GlobalWorkerOptions.workerSrc = `//unpkg.com/pdfjs-dist@${pdfjs.version}/build/pdf.worker.min.mjs`;

const AppShareButton = ({ variant = "outline", className = "" }: { variant?: any, className?: string }) => {
  const sharedUrl = typeof window !== 'undefined' ? window.location.origin : "";
  const qrUrl = `https://api.qrserver.com/v1/create-qr-code/?size=300x300&data=${encodeURIComponent(sharedUrl)}`;

  return (
    <Dialog>
      <DialogTrigger
        className={cn(buttonVariants({ variant, className }), "gap-2")}
      >
        <Share2 className="w-4 h-4" />
        <span>Хуваалцах</span>
      </DialogTrigger>
      <DialogContent className="sm:max-w-md bg-white">
        <DialogHeader>
          <DialogTitle className="text-2xl font-bold flex items-center gap-2">
            <Share2 className="text-primary w-6 h-6" />
            Систем хуваалцах
          </DialogTitle>
          <DialogDescription>
            Энэхүү QR кодыг сканнердаж эсвэл холбоосыг хуулж аваад бусад багш, сурагчдад илгээгээрэй.
          </DialogDescription>
        </DialogHeader>
        <div className="flex flex-col items-center justify-center space-y-6 py-6">
          <div className="bg-white p-4 rounded-3xl shadow-2xl border-4 border-slate-50 relative group">
            <QRCodeSVG 
              value={sharedUrl} 
              size={256}
              level="H"
              includeMargin={true}
              className="w-48 h-48 md:w-64 md:h-64 rounded-xl"
            />
            <div className="absolute inset-0 flex items-center justify-center bg-black/5 opacity-0 group-hover:opacity-100 transition-opacity rounded-xl pointer-events-none">
               <span className="bg-white px-3 py-1 rounded-full text-[10px] font-bold uppercase tracking-wider shadow-sm">Scan Me</span>
            </div>
          </div>
          
          <div className="w-full space-y-2">
            <label className="text-xs font-semibold text-slate-500 uppercase tracking-wider">Шууд холбоос</label>
            <div className="flex items-center gap-2 p-2 bg-slate-50 border rounded-xl">
              <code className="text-sm font-mono text-slate-600 flex-1 overflow-hidden truncate">
                {sharedUrl}
              </code>
              <Button 
                size="icon" 
                variant="ghost" 
                className="h-8 w-8 hover:bg-slate-200"
                onClick={() => {
                  navigator.clipboard.writeText(sharedUrl);
                  alert("Холбоос амжилттай хуулагдлаа!");
                }}
              >
                <Copy className="w-4 h-4" />
              </Button>
            </div>
          </div>
        </div>
      </DialogContent>
    </Dialog>
  );
};

const BLOOM_LEVELS: BloomLevel[] = ['Remember', 'Understand', 'Apply', 'Analyze', 'Evaluate', 'Create'];
const BLOOM_LABELS: Record<BloomLevel, string> = {
  Remember: 'Мэдэх',
  Understand: 'Ойлгох',
  Apply: 'Хэрэглэх',
  Analyze: 'Дүн шинжилгээ хийх',
  Evaluate: 'Үнэлэх',
  Create: 'Бүтээх'
};

const BLOOM_COLORS: Record<BloomLevel, string> = {
  Remember: '#94a3b8',
  Understand: '#60a5fa',
  Apply: '#4ade80',
  Analyze: '#facc15',
  Evaluate: '#fb923c',
  Create: '#f87171'
};

const RenderDashboard = ({ 
  setView, publishedTests, setPublishedTests, isDriveConnected, connectDrive, disconnectDrive, testHistory,
  setStudentName, setStudentGroup, setSubject, setGrade, setTestTopic, setQuestions, setResponses, setAnalysis,
  deleteTestResult, setIsTeacherReport
}: any) => {
  const [selectedClass, setSelectedClass] = useState<string | null>(null);

  const stats = useMemo(() => {
    if (!testHistory.length) return {
      totalStudents: 0,
      avgScore: 0,
      activeClasses: 0,
      classData: [],
      subjectData: []
    };

    const uniqueStudents = new Set(testHistory.map(h => h.studentName)).size;
    
    // Group results by student+topic and keep the latest
    const latestByStudentMap = new Map();
    testHistory.forEach(h => {
      const key = `${h.studentName}-${h.topic}-${h.grade}`;
      if (!latestByStudentMap.has(key) || new Date(h.date) > new Date(latestByStudentMap.get(key).date)) {
        latestByStudentMap.set(key, h);
      }
    });
    const latestResults = Array.from(latestByStudentMap.values());

    const avgScore = Math.round(testHistory.reduce((acc, curr) => acc + curr.score, 0) / testHistory.length);
    const uniqueClasses = new Set(testHistory.map(h => h.grade)).size;

    // Class performance
    const classGroups: Record<string, { total: number, count: number }> = {};
    testHistory.forEach(h => {
      const g = `${h.grade}${h.studentGroup}`;
      if (!classGroups[g]) classGroups[g] = { total: 0, count: 0 };
      classGroups[g].total += h.score;
      classGroups[g].count += 1;
    });
    const classData = Object.entries(classGroups).map(([name, data]) => ({
      name,
      score: Math.round(data.total / data.count)
    }));

    // Subject performance
    const subjectGroups: Record<string, { total: number, count: number }> = {};
    testHistory.forEach(h => {
      if (!subjectGroups[h.subject]) subjectGroups[h.subject] = { total: 0, count: 0 };
      subjectGroups[h.subject].total += h.score;
      subjectGroups[h.subject].count += 1;
    });
    const subjectData = Object.entries(subjectGroups).map(([name, data]) => ({
      name,
      score: Math.round(data.total / data.count)
    }));

    return {
      totalStudents: uniqueStudents,
      avgScore,
      activeClasses: uniqueClasses,
      classData,
      subjectData,
      latestResults
    };
  }, [testHistory]);

  return (
    <div className="min-h-screen bg-slate-50 p-4 md:p-8">
      <div className="max-w-7xl mx-auto space-y-8">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-3">
            <School className="w-8 h-8 text-primary" />
            <h1 className="text-3xl font-bold">Захирлын хяналтын самбар</h1>
          </div>
          <div className="flex items-center gap-2">
              <div className="flex flex-col items-end">
                {isDriveConnected ? (
                  <div className="flex items-center gap-2">
                    <span className="text-xs text-green-600 font-medium">Drive холбогдсон</span>
                    <Button 
                      variant="ghost" 
                      size="sm" 
                      onClick={disconnectDrive}
                      className="text-red-500 hover:text-red-600 hover:bg-red-50"
                    >
                      <Trash2 className="w-4 h-4 mr-1" />
                      Цуцлах
                    </Button>
                  </div>
                ) : (
                  <Button 
                    variant="outline" 
                    size="sm" 
                    onClick={connectDrive}
                  >
                    <Cloud className="w-4 h-4 mr-2" />
                    Drive холбох
                  </Button>
                )}
              </div>
            <AppShareButton variant="ghost" className="hidden sm:flex" />
            <Button variant="ghost" size="sm" onClick={() => setView('instructions')}>
              <Info className="w-4 h-4 mr-2" />
              Заавар
            </Button>
            <Button variant="outline" onClick={() => setView('student-section')}>
              <GraduationCap className="mr-2 w-4 h-4" />
              Сурагчийн хэсэг
            </Button>
            <Button variant="outline" onClick={() => setView('landing')}>Буцах</Button>
          </div>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-4 gap-6">
          <Card>
            <CardHeader className="pb-2">
              <CardDescription>Нийт сурагчид (тест өгсөн)</CardDescription>
              <CardTitle className="text-3xl">{stats.totalStudents}</CardTitle>
            </CardHeader>
          </Card>
          <Card>
            <CardHeader className="pb-2">
              <CardDescription>Дундаж амжилт</CardDescription>
              <CardTitle className="text-3xl text-green-600">{stats.avgScore}%</CardTitle>
            </CardHeader>
          </Card>
          <Card>
            <CardHeader className="pb-2">
              <CardDescription>Нийтлэгдсэн тест</CardDescription>
              <CardTitle className="text-3xl text-blue-600">{publishedTests.length}</CardTitle>
            </CardHeader>
          </Card>
          <Card>
            <CardHeader className="pb-2">
              <CardDescription>Идэвхтэй ангиуд</CardDescription>
              <CardTitle className="text-3xl text-purple-600">{stats.activeClasses}</CardTitle>
            </CardHeader>
          </Card>
        </div>

        {/* Main Tabs */}
        <Tabs defaultValue="overview" className="w-full">
          <TabsList className="bg-white p-1 rounded-xl border border-slate-200">
            <TabsTrigger value="overview" className="px-6">Тойм</TabsTrigger>
            <TabsTrigger value="folders" className="px-6">Анги хамт олон</TabsTrigger>
            <TabsTrigger value="manage-tests" className="px-6">Тест удирдах</TabsTrigger>
          </TabsList>

          <TabsContent value="overview" className="mt-8 space-y-8">
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
              <Card>
                <CardHeader>
                  <CardTitle>Ангиудын гүйцэтгэл</CardTitle>
                </CardHeader>
                <CardContent className="h-[350px]">
                  {stats.classData.length > 0 ? (
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={stats.classData}>
                        <CartesianGrid strokeDasharray="3 3" vertical={false} />
                        <XAxis dataKey="name" />
                        <YAxis domain={[0, 100]} />
                        <Tooltip 
                          contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)' }}
                          formatter={(value: number) => [`${value}%`, 'Гүйцэтгэл']}
                        />
                        <Bar dataKey="score" fill="#3b82f6" radius={[6, 6, 0, 0]} barSize={40} />
                      </BarChart>
                    </ResponsiveContainer>
                  ) : (
                    <div className="h-full flex items-center justify-center text-slate-400">Өгөгдөл алга</div>
                  )}
                </CardContent>
              </Card>

              <Card>
                <CardHeader>
                  <CardTitle>Хичээлүүдийн дундаж</CardTitle>
                </CardHeader>
                <CardContent className="h-[350px]">
                  {stats.subjectData.length > 0 ? (
                    <ResponsiveContainer width="100%" height="100%">
                      <BarChart data={stats.subjectData} layout="vertical" margin={{ left: 40 }}>
                        <CartesianGrid strokeDasharray="3 3" horizontal={false} />
                        <XAxis type="number" domain={[0, 100]} />
                        <YAxis dataKey="name" type="category" width={100} />
                        <Tooltip 
                          contentStyle={{ borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgba(0,0,0,0.1)' }}
                          formatter={(value: number) => [`${value}%`, 'Дундаж']}
                        />
                        <Bar dataKey="score" fill="#10b981" radius={[0, 6, 6, 0]} barSize={30} />
                      </BarChart>
                    </ResponsiveContainer>
                  ) : (
                    <div className="h-full flex items-center justify-center text-slate-400">Өгөгдөл алга</div>
                  )}
                </CardContent>
              </Card>
            </div>

            {/* Detailed Results Table */}
            <Card>
              <CardHeader className="flex flex-row items-center justify-between space-y-0">
                <CardTitle>Сүүлийн үеийн үр дүнгүүд</CardTitle>
                <div className="flex items-center gap-2">
                  <Button 
                    variant="outline" 
                    size="sm" 
                    onClick={() => {
                      const worksheet = XLSX.utils.json_to_sheet(testHistory.map((h: any) => ({
                        'Сурагчийн нэр': h.studentName,
                        'Анги': h.grade,
                        'Бүлэг': h.studentGroup,
                        'Хичээл': h.subject,
                        'Сэдэв': h.topic,
                        'Огноо': new Date(h.date).toLocaleDateString(),
                        'Дүн (%)': h.score,
                        'Сэтгэлгээний түвшин': h.analysis?.thinkingLevel || '',
                        'Танин мэдэхүйн чадвар': h.analysis?.cognitiveAbility || '',
                        'Арга барил': h.analysis?.learningStyle || ''
                      })));
                      const workbook = XLSX.utils.book_new();
                      XLSX.utils.book_append_sheet(workbook, worksheet, "Performance");
                      XLSX.writeFile(workbook, `All_Results_${new Date().toLocaleDateString()}.xlsx`);
                    }}
                    className="flex items-center gap-2"
                  >
                    <Download className="w-4 h-4" />
                    Excel татах
                  </Button>
                  <Button 
                    variant="outline" 
                    size="sm" 
                    onClick={() => {
                      const doc = new Document({
                        sections: [{
                          properties: {},
                          children: [
                            new Paragraph({
                              text: "НИЙТ ҮР ДҮНГИЙН ТАЙЛАН",
                              heading: HeadingLevel.HEADING_1,
                              alignment: AlignmentType.CENTER,
                              spacing: { after: 400 }
                            }),
                            ...testHistory.flatMap((h: any) => [
                              new Paragraph({
                                children: [
                                  new TextRun({ text: `Сурагч: ${h.studentName}`, bold: true, size: 28 }),
                                ],
                                spacing: { before: 400, after: 200 }
                              }),
                              new Paragraph({ text: `Хичээл: ${h.subject} (${h.grade} анги, ${h.studentGroup} бүлэг)` }),
                              new Paragraph({ text: `Сэдэв: ${h.topic}` }),
                              new Paragraph({ text: `Дүн: ${h.score}%` }),
                              new Paragraph({ text: `Сэтгэлгээний түвшин: ${h.analysis?.thinkingLevel || ''}` }),
                              new Paragraph({ text: `Арга барил: ${h.analysis?.learningStyle || ''}` }),
                              new Paragraph({ text: "---", alignment: AlignmentType.CENTER, spacing: { before: 200 } })
                            ])
                          ],
                        }],
                      });

                      Packer.toBlob(doc).then(blob => {
                        saveAs(blob, `All_Results_${new Date().toLocaleDateString()}.docx`);
                      });
                    }}
                    className="flex items-center gap-2"
                  >
                    <FileText className="w-4 h-4" />
                    Word татах
                  </Button>
                </div>
              </CardHeader>
              <CardContent>
                <Table>
                  <TableHeader>
                    <TableRow>
                      <TableHead>Нэр</TableHead>
                      <TableHead>Анги</TableHead>
                      <TableHead>Хичээл</TableHead>
                      <TableHead>Сэдэв</TableHead>
                      <TableHead>Огноо</TableHead>
                      <TableHead className="text-right">Дүн</TableHead>
                    </TableRow>
                  </TableHeader>
                  <TableBody>
                    {stats.latestResults.length > 0 ? (
                      stats.latestResults.slice(0, 10).sort((a: any, b: any) => new Date(b.date).getTime() - new Date(a.date).getTime()).map((h: any) => (
                        <TableRow key={h.id}>
                          <TableCell className="font-medium">{h.studentName}</TableCell>
                          <TableCell>{h.grade}-р анги {h.studentGroup}</TableCell>
                          <TableCell>{h.subject}</TableCell>
                          <TableCell>{h.topic}</TableCell>
                          <TableCell>{new Date(h.date).toLocaleDateString()}</TableCell>
                          <TableCell className="text-right">
                              <div className="flex items-center justify-end gap-3">
                                <Badge className={h.score >= 80 ? 'bg-green-100 text-green-700' : h.score >= 60 ? 'bg-yellow-100 text-yellow-700' : 'bg-red-100 text-red-700'}>
                                  {h.score}%
                                </Badge>
                                <Button 
                                  variant="ghost" 
                                  size="icon" 
                                  className="h-8 w-8 text-slate-400 hover:text-red-500"
                                  onClick={() => deleteTestResult(h.id)}
                                  title="Устгах"
                                >
                                  <Trash2 className="w-4 h-4" />
                                </Button>
                                <Button 
                                  variant="ghost" 
                                  size="icon" 
                                  className="h-8 w-8 text-slate-400 hover:text-primary"
                                  onClick={() => {
                                    setStudentName(h.studentName);
                                    setStudentGroup(h.studentGroup || '');
                                    setSubject(h.subject);
                                    setGrade(h.grade);
                                    setTestTopic(h.topic);
                                    setQuestions(h.questions);
                                    setResponses(h.responses);
                                    setAnalysis(h.analysis);
                                    setIsTeacherReport(true);
                                    setView('report');
                                  }}
                                >
                                  <ArrowRight className="w-4 h-4" />
                                </Button>
                              </div>
                          </TableCell>
                        </TableRow>
                      ))
                    ) : (
                      <TableRow>
                        <TableCell colSpan={6} className="text-center py-8 text-slate-400">Тестийн үр дүн алга</TableCell>
                      </TableRow>
                    )}
                  </TableBody>
                </Table>
              </CardContent>
            </Card>
          </TabsContent>

          <TabsContent value="folders" className="mt-8 space-y-6">
            {!selectedClass ? (
              <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-6 gap-6">
                {stats.classData.map((cls: any) => (
                  <Card 
                    key={cls.name} 
                    className="hover:shadow-md transition-shadow cursor-pointer group"
                    onClick={() => setSelectedClass(cls.name)}
                  >
                    <CardContent className="pt-6 text-center space-y-3">
                      <div className="relative inline-block">
                        <Folder className="w-16 h-16 text-blue-500 fill-blue-50 group-hover:fill-blue-100 transition-colors" />
                        <div className="absolute inset-0 flex items-center justify-center pt-2">
                          <span className="text-[10px] font-bold text-blue-700">{cls.name}</span>
                        </div>
                      </div>
                      <div className="space-y-1">
                        <div className="font-bold text-sm">{cls.name} файл</div>
                        <div className="text-[10px] text-slate-500">Дундаж: {cls.score}%</div>
                      </div>
                    </CardContent>
                  </Card>
                ))}
                {stats.classData.length === 0 && (
                  <div className="col-span-full py-20 text-center text-slate-400">
                    <Folder className="w-12 h-12 mx-auto mb-4 opacity-20" />
                    <p>Ангийн өгөгдөл алга</p>
                  </div>
                )}
              </div>
            ) : (
              <div className="space-y-6">
                <Button variant="ghost" onClick={() => setSelectedClass(null)} className="mb-4">
                  <ChevronLeft className="w-4 h-4 mr-2" />
                  Ангиуд руу буцах
                </Button>
                
                <div className="flex items-center gap-4 mb-6">
                  <Folder className="w-10 h-10 text-blue-500" />
                  <div>
                    <h2 className="text-2xl font-bold">{selectedClass} сурагчдын жагсаалт</h2>
                    <p className="text-slate-500 text-sm">
                      Нийт {stats.latestResults.filter((h: any) => `${h.grade}${h.studentGroup}` === selectedClass).length} сурагч (Сүүлийн оролдлого)
                    </p>
                  </div>
                </div>

                <Card>
                  <CardContent className="p-0">
                    <Table>
                      <TableHeader>
                        <TableRow>
                          <TableHead>Сурагчийн нэр</TableHead>
                          <TableHead>Бүлэг</TableHead>
                          <TableHead>Хичээл</TableHead>
                          <TableHead>Сэдэв</TableHead>
                          <TableHead>Огноо</TableHead>
                          <TableHead className="text-right">Үнэлгээ</TableHead>
                          <TableHead className="w-[100px]"></TableHead>
                        </TableRow>
                      </TableHeader>
                      <TableBody>
                        {stats.latestResults
                          .filter((h: any) => `${h.grade}${h.studentGroup}` === selectedClass)
                          .sort((a: any, b: any) => new Date(b.date).getTime() - new Date(a.date).getTime())
                          .map((h: any) => (
                            <TableRow key={h.id}>
                              <TableCell className="font-medium flex items-center gap-2">
                                <File className="w-4 h-4 text-slate-400" />
                                {h.studentName}
                              </TableCell>
                              <TableCell>{h.studentGroup}</TableCell>
                              <TableCell>{h.subject}</TableCell>
                              <TableCell>{h.topic}</TableCell>
                              <TableCell>{new Date(h.date).toLocaleDateString()}</TableCell>
                              <TableCell className="text-right font-bold text-primary">
                                {h.score}%
                              </TableCell>
                              <TableCell className="text-right">
                                <div className="flex items-center justify-end gap-2">
                                  <Button 
                                    variant="outline" 
                                    size="sm" 
                                    className="text-xs h-8"
                                    onClick={() => {
                                      setStudentName(h.studentName);
                                      setStudentGroup(h.studentGroup || '');
                                      setSubject(h.subject);
                                      setGrade(h.grade);
                                      setTestTopic(h.topic);
                                      setQuestions(h.questions);
                                      setResponses(h.responses);
                                      setAnalysis(h.analysis);
                                      setIsTeacherReport(true);
                                      setView('report');
                                    }}
                                  >
                                    Анализ
                                  </Button>
                                  <Button 
                                    variant="ghost" 
                                    size="icon" 
                                    className="h-8 w-8 text-slate-400 hover:text-red-500"
                                    onClick={() => deleteTestResult(h.id)}
                                    title="Устгах"
                                  >
                                    <Trash2 className="w-4 h-4" />
                                  </Button>
                                  <Button 
                                    variant="ghost" 
                                    size="icon" 
                                    className="h-8 w-8 text-slate-400 hover:text-primary"
                                    title="Татах"
                                    onClick={() => {
                                      const analysis = h.analysis;
                                      const responses = h.responses || [];
                                      const questions = h.questions || [];
                                      const score = h.score;

                                      let qaText = "\n\n--- ТЕСТИЙН ДЭЛГЭРЭНГҮЙ ---\n";
                                      questions.forEach((q: any, idx: number) => {
                                        const r = responses.find((resp: any) => resp.questionId === q.id);
                                        qaText += `\nАсуулт ${idx + 1}: ${q.text}\n`;
                                        qaText += `Сурагчийн хариулт: ${r?.selectedAnswer || 'Хариулаагүй'}\n`;
                                        qaText += `Зөв эсэх: ${r?.isCorrect ? 'Зөв' : 'Буруу'}\n`;
                                        if (q.explanation) qaText += `Тайлбар: ${q.explanation}\n`;
                                      });

                                      const content = `Сурагч: ${h.studentName} ${h.studentGroup ? `(${h.studentGroup} бүлэг)` : ''}\nХичээл: ${h.subject}\nАнги: ${h.grade}\nДүн: ${score}%\n\nСэтгэлгээний түвшин: ${analysis?.thinkingLevel || ''}\nТанин мэдэхүйн чадвар: ${analysis?.cognitiveAbility || ''}\nСуралцах арга барил: ${analysis?.learningStyle || ''}\n\nПедагогик дүгнэлт:\n${analysis?.pedagogicalOverview || ''}\n\nСул тал:\n${analysis?.weakAreas?.join(', ') || ''}\n\nЗөвлөмж:\n${analysis?.remedialSuggestions || ''}${qaText}`;
                                      const blob = new Blob([content], { type: 'text/plain' });
                                      const url = URL.createObjectURL(blob);
                                      const a = document.createElement('a');
                                      a.href = url;
                                      a.download = `Analysis_${h.studentName}_${new Date().getTime()}.txt`;
                                      a.click();
                                      URL.revokeObjectURL(url);
                                    }}
                                  >
                                    <Download className="w-4 h-4" />
                                  </Button>
                                </div>
                              </TableCell>
                            </TableRow>
                          ))}
                      </TableBody>
                    </Table>
                  </CardContent>
                </Card>
              </div>
            )}
          </TabsContent>
          <TabsContent value="manage-tests" className="mt-8 space-y-6">
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
              {publishedTests.map((t: any) => (
                <Card key={t.id} className="hover:shadow-md transition-shadow relative overflow-hidden group">
                   <div className="absolute top-0 right-0 p-2 opacity-0 group-hover:opacity-100 transition-opacity">
                    <Button 
                      variant="ghost" 
                      size="icon" 
                      className="text-red-500 hover:text-red-700 hover:bg-red-50"
                      onClick={() => {
                        if (confirm('Энэ тестийг устгахдаа итгэлтэй байна уу?')) {
                          setPublishedTests((prev: any[]) => prev.filter(test => test.id !== t.id));
                        }
                      }}
                    >
                      <Trash2 className="w-4 h-4" />
                    </Button>
                  </div>
                  <CardHeader>
                    <div className="flex items-center gap-2 mb-2">
                       <Badge variant="outline">{t.grade}-р анги</Badge>
                       <Badge variant="secondary" className="bg-primary/10 text-primary border-none">{t.subject}</Badge>
                    </div>
                    <CardTitle className="text-lg line-clamp-1">{t.topic || 'Ерөнхий тест'}</CardTitle>
                    <CardDescription className="flex items-center gap-1">
                      <Calendar className="w-3 h-3" />
                      {new Date(t.createdAt).toLocaleDateString()}
                    </CardDescription>
                  </CardHeader>
                  <CardContent>
                    <div className="flex items-center justify-between text-sm text-slate-500">
                      <span className="flex items-center gap-1">
                        <HelpCircle className="w-3 h-3" />
                        {t.questions.length} асуулт
                      </span>
                    </div>
                  </CardContent>
                </Card>
              ))}
              {publishedTests.length === 0 && (
                <div className="col-span-full py-20 text-center text-slate-400 bg-white rounded-2xl border-2 border-dashed">
                  <FileText className="w-12 h-12 mx-auto mb-4 opacity-20" />
                  <p>Нийтлэгдсэн тест алга</p>
                </div>
              )}
            </div>
          </TabsContent>
        </Tabs>
      </div>
    </div>
  );
};

const RenderCreator = ({
  setView, grade, setGrade, subject, setSubject, customSubject, setCustomSubject,
  showCustomSubject, setShowCustomSubject, testTopic, setTestTopic,
  questionCount, setQuestionCount, isGenerating, handleCreateQuestions,
  addManualQuestion, handleFileUpload, createdQuestions, publishTest,
  setQuestions, deleteQuestion, updateQuestion, language, setLanguage,
  downloadAsWord, downloadAsExcel, downloadAsPDF
}: any) => (
    <div className="min-h-screen bg-slate-50 p-4 md:p-8">
      <div className="max-w-6xl mx-auto space-y-8">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-3">
            <FileText className="w-8 h-8 text-primary" />
            <h1 className="text-3xl font-bold">Тест бүтээх</h1>
          </div>
          <div className="flex items-center gap-2">
            <Button variant="ghost" size="sm" onClick={() => setView('instructions')}>
              <Info className="w-4 h-4 mr-2" />
              Заавар
            </Button>
            <Button variant="outline" onClick={() => setView('student-section')}>
              <GraduationCap className="mr-2 w-4 h-4" />
              Сурагчийн хэсэг
            </Button>
            <Button variant="outline" onClick={() => setView('landing')}>Буцах</Button>
          </div>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-3 gap-8">
          <Card className="h-fit">
            <CardHeader className="relative">
              <div className="flex justify-between items-start">
                <div>
                  <CardTitle>Тестийн тохиргоо</CardTitle>
                  <CardDescription>AI-аар тест үүсгэх эсвэл файлаас асуулт оруулах</CardDescription>
                </div>
                <div className="bg-blue-100 text-blue-700 text-[10px] px-2 py-0.5 rounded-full border border-blue-200 font-medium">
                  medle.mn стандарт
                </div>
              </div>
            </CardHeader>
            <CardContent className="space-y-4">
              <div className="space-y-2">
                <label className="text-sm font-medium">Хэл сонгох</label>
                <div className="border rounded-md overflow-hidden">
                  <table className="w-full text-sm">
                    <tbody>
                      <tr 
                        className={cn(
                          "cursor-pointer border-b last:border-0 hover:bg-slate-50 transition-colors",
                          language === 'Mongolian' ? "bg-primary/5" : ""
                        )}
                        onClick={() => setLanguage('Mongolian')}
                      >
                        <td className="p-3 flex items-center justify-between">
                          <span className={language === 'Mongolian' ? "font-bold text-primary" : ""}>Монгол хэл</span>
                          {language === 'Mongolian' && <CheckCircle2 className="w-4 h-4 text-primary" />}
                        </td>
                      </tr>
                      <tr 
                        className={cn(
                          "cursor-pointer border-b last:border-0 hover:bg-slate-50 transition-colors",
                          language === 'Kazakh' ? "bg-primary/5" : ""
                        )}
                        onClick={() => setLanguage('Kazakh')}
                      >
                        <td className="p-3 flex items-center justify-between">
                          <span className={language === 'Kazakh' ? "font-bold text-primary" : ""}>Казах хэл</span>
                          {language === 'Kazakh' && <CheckCircle2 className="w-4 h-4 text-primary" />}
                        </td>
                      </tr>
                      <tr 
                        className={cn(
                          "cursor-pointer border-b last:border-0 hover:bg-slate-50 transition-colors",
                          language === 'English' ? "bg-primary/5" : ""
                        )}
                        onClick={() => setLanguage('English')}
                      >
                        <td className="p-3 flex items-center justify-between">
                          <span className={language === 'English' ? "font-bold text-primary" : ""}>Англи хэл</span>
                          {language === 'English' && <CheckCircle2 className="w-4 h-4 text-primary" />}
                        </td>
                      </tr>
                      <tr 
                        className={cn(
                          "cursor-pointer border-b last:border-0 hover:bg-slate-50 transition-colors",
                          language === 'Russian' ? "bg-primary/5" : ""
                        )}
                        onClick={() => setLanguage('Russian')}
                      >
                        <td className="p-3 flex items-center justify-between">
                          <span className={language === 'Russian' ? "font-bold text-primary" : ""}>Орос хэл</span>
                          {language === 'Russian' && <CheckCircle2 className="w-4 h-4 text-primary" />}
                        </td>
                      </tr>
                      <tr 
                        className={cn(
                          "cursor-pointer border-b last:border-0 hover:bg-slate-50 transition-colors",
                          language === 'TraditionalMongolian' ? "bg-primary/5" : ""
                        )}
                        onClick={() => setLanguage('TraditionalMongolian')}
                      >
                        <td className="p-3 flex items-center justify-between">
                          <span className={language === 'TraditionalMongolian' ? "font-bold text-primary" : ""}>Үндэсний бичиг</span>
                          {language === 'TraditionalMongolian' && <CheckCircle2 className="w-4 h-4 text-primary" />}
                        </td>
                      </tr>
                    </tbody>
                  </table>
                </div>
              </div>

              <div className="space-y-2">
                <label className="text-sm font-medium">Анги</label>
                <Select value={grade} onValueChange={setGrade}>
                  <SelectTrigger>
                    <SelectValue />
                  </SelectTrigger>
                  <SelectContent>
                    {Array.from({ length: 12 }, (_, i) => i + 1).map((g) => (
                      <SelectItem key={g} value={g.toString()}>{g}-р анги</SelectItem>
                    ))}
                  </SelectContent>
                </Select>
              </div>
              <div className="space-y-2">
                <label className="text-sm font-medium">Хичээл</label>
                <Select 
                  value={subject} 
                  onValueChange={(val) => {
                    setSubject(val);
                    setShowCustomSubject(val === 'custom');
                    if (val === 'Казах хэл' || val === 'Казах уран зохиол') {
                      setLanguage('Kazakh');
                    } else if (val === 'Англи хэл') {
                      setLanguage('English');
                    } else if (val === 'Орос хэл') {
                      setLanguage('Russian');
                    } else if (val === 'Үндэсний бичиг' || val === 'Монгол хэл, үндэсний бичиг, уран зохиолын нэгдмэл агуулга') {
                      setLanguage('TraditionalMongolian');
                    } else if (val === 'Монгол хэл' || val === 'Унших' || val === 'Бичиг' || val === 'Уран зохиол') {
                      setLanguage('Mongolian');
                    }
                  }}
                >
                  <SelectTrigger>
                    <SelectValue />
                  </SelectTrigger>
                  <SelectContent>
                    <SelectItem value="Монгол хэл, үндэсний бичиг, уран зохиолын нэгдмэл агуулга">Монгол хэл, үндэсний бичиг, уран зохиолын нэгдмэл агуулга</SelectItem>
                    <SelectItem value="Монгол хэл">Монгол хэл</SelectItem>
                    <SelectItem value="Үндэсний бичиг">Үндэсний бичиг</SelectItem>
                    <SelectItem value="Унших">Унших</SelectItem>
                    <SelectItem value="Бичиг">Бичиг</SelectItem>
                    <SelectItem value="Уран зохиол">Уран зохиол</SelectItem>
                    <SelectItem value="Математик">Математик</SelectItem>
                    <SelectItem value="Англи хэл">Англи хэл</SelectItem>
                    <SelectItem value="Орос хэл">Орос хэл</SelectItem>
                    <SelectItem value="Бусад гадаад хэл">Бусад гадаад хэл</SelectItem>
                    <SelectItem value="Хүн ба орчин">Хүн ба орчин</SelectItem>
                    <SelectItem value="Хүн ба нийгэм">Хүн ба нийгэм</SelectItem>
                    <SelectItem value="Түүх">Түүх</SelectItem>
                    <SelectItem value="Газар зүй">Газар зүй</SelectItem>
                    <SelectItem value="Иргэний боловсрол">Иргэний боловсрол</SelectItem>
                    <SelectItem value="Нийгэм судлал">Нийгэм судлал</SelectItem>
                    <SelectItem value="Эдийн засаг">Эдийн засаг</SelectItem>
                    <SelectItem value="Биологи">Биологи</SelectItem>
                    <SelectItem value="Физик">Физик</SelectItem>
                    <SelectItem value="Хими">Хими</SelectItem>
                    <SelectItem value="Мэдээллийн технологи">Мэдээллийн технологи</SelectItem>
                    <SelectItem value="Дизайн технологи (А)">Дизайн технологи (А)</SelectItem>
                    <SelectItem value="Дизайн технологи (Б)">Дизайн технологи (Б)</SelectItem>
                    <SelectItem value="Дүрслэх урлаг">Дүрслэх урлаг</SelectItem>
                    <SelectItem value="Хөгжим">Хөгжим</SelectItem>
                    <SelectItem value="Биеийн тамир">Биеийн тамир</SelectItem>
                    <SelectItem value="Казах хэл">Казах хэл</SelectItem>
                    <SelectItem value="Казах уран зохиол">Казах уран зохиол</SelectItem>
                    <SelectItem value="custom">Бусад...</SelectItem>
                  </SelectContent>
                </Select>
              </div>
              {showCustomSubject && (
                <div className="space-y-2">
                  <label className="text-sm font-medium">Хичээлийн нэр</label>
                  <input 
                    type="text" 
                    placeholder="Хичээлийн нэр"
                    className="w-full p-2 border rounded-md"
                    value={customSubject}
                    onChange={(e) => setCustomSubject(e.target.value)}
                  />
                </div>
              )}
              <div className="space-y-2">
                <label className="text-sm font-medium">Сэдэв (Заавал биш)</label>
                <input 
                  type="text" 
                  placeholder="Жишээ: Нарны аймаг"
                  className="w-full p-2 border rounded-md"
                  value={testTopic}
                  onChange={(e) => setTestTopic(e.target.value)}
                />
              </div>
              <div className="space-y-2">
                <label className="text-sm font-medium">Асуултын тоо ({questionCount})</label>
                <input 
                  type="range" 
                  min="6" 
                  max="30" 
                  step="6"
                  className="w-full h-2 bg-slate-200 rounded-lg appearance-none cursor-pointer accent-primary"
                  value={questionCount}
                  onChange={(e) => setQuestionCount(parseInt(e.target.value))}
                />
                <div className="flex justify-between text-[10px] text-slate-400">
                  <span>6</span>
                  <span>12</span>
                  <span>18</span>
                  <span>24</span>
                  <span>30</span>
                </div>
              </div>
              <div className="pt-4 space-y-2">
                <Button className="w-full" onClick={handleCreateQuestions} disabled={isGenerating}>
                  {isGenerating ? "Үүсгэж байна..." : "AI-аар асуулт үүсгэх"}
                  <Brain className="ml-2 w-4 h-4" />
                </Button>
                <Button variant="outline" className="w-full" onClick={addManualQuestion}>
                  Гараар асуулт нэмэх
                  <Play className="ml-2 w-4 h-4 rotate-90" />
                </Button>
                <div className="relative">
                  <input
                    type="file"
                    accept=".json,.docx,.xlsx,.xls,.pdf"
                    className="hidden"
                    id="question-upload"
                    onChange={handleFileUpload}
                  />
                  <Button 
                    variant="outline" 
                    className="w-full border-dashed" 
                    onClick={() => document.getElementById('question-upload')?.click()}
                    disabled={isGenerating}
                  >
                    {isGenerating ? "Уншиж байна..." : "Файлаар оруулах (Word, Excel, JSON, PDF)"}
                    <Upload className="ml-2 w-4 h-4" />
                  </Button>
                </div>
              </div>
            </CardContent>
          </Card>

          <div className="md:col-span-2 space-y-4">
            <div className="flex items-center justify-between">
              <h2 className="text-xl font-bold">Асуултын сан ({createdQuestions.length})</h2>
              {createdQuestions.length > 0 && (
                <div className="flex flex-wrap gap-2">
                  <div className="flex border rounded-md overflow-hidden bg-white">
                    <Button 
                      variant="ghost" 
                      size="sm" 
                      className="rounded-none border-r h-8 w-8 p-0"
                      onClick={downloadAsWord}
                      title="Word татах"
                    >
                      <FileText className="w-4 h-4 text-blue-600" />
                    </Button>
                    <Button 
                      variant="ghost" 
                      size="sm" 
                      className="rounded-none border-r h-8 w-8 p-0"
                      onClick={downloadAsExcel}
                      title="Excel татах"
                    >
                      <Download className="w-4 h-4 text-green-600" />
                    </Button>
                    <Button 
                      variant="ghost" 
                      size="sm" 
                      className="rounded-none h-8 w-8 p-0"
                      onClick={downloadAsPDF}
                      title="PDF татах"
                    >
                      <File className="w-4 h-4 text-red-600" />
                    </Button>
                  </div>
                  <Button variant="default" size="sm" className="bg-green-600 hover:bg-green-700 h-8" onClick={publishTest}>
                    <CheckCircle2 className="mr-2 w-4 h-4" />
                    Нийтлэх
                  </Button>
                  <Button size="sm" className="h-8" onClick={() => {
                    setQuestions(createdQuestions);
                    setView('test');
                  }}>
                    Тест эхлэх
                    <Play className="ml-2 w-4 h-4" />
                  </Button>
                </div>
              )}
            </div>

            <ScrollArea className="h-[calc(100vh-250px)]">
              <div className="space-y-4 pr-4">
                {createdQuestions.map((q: any) => (
                  <Card key={q.id} className="border-2">
                    <CardHeader className="pb-2">
                      <div className="flex items-center justify-between">
                        <Badge variant="outline" style={{ backgroundColor: BLOOM_COLORS[q.bloomLevel as BloomLevel], color: 'white' }}>
                          {BLOOM_LABELS[q.bloomLevel as BloomLevel]}
                        </Badge>
                        <Button variant="ghost" size="sm" className="text-red-500" onClick={() => deleteQuestion(q.id)}>
                          Устгах
                        </Button>
                      </div>
                      <textarea
                        className={cn(
                          "w-full mt-2 p-2 border rounded-md font-medium text-lg leading-relaxed resize-none",
                          // Question should be horizontal Cyrillic
                        )}
                        rows={2}
                        value={q.text}
                        onChange={(e) => updateQuestion(q.id, { text: e.target.value })}
                      />
                    </CardHeader>
                    <CardContent className="space-y-2">
                      <div className="grid grid-cols-1 gap-2">
                        {q.options.map((opt: string, oIdx: number) => (
                          <div key={oIdx} className="flex items-center gap-2">
                            <input
                              type="radio"
                              name={`correct-${q.id}`}
                              checked={q.correctAnswer === oIdx}
                              onChange={() => updateQuestion(q.id, { correctAnswer: oIdx })}
                            />
                            <input
                              className={cn(
                                "flex-1 p-2 border rounded-md text-sm",
                                q.correctAnswer === oIdx ? "border-green-500 bg-green-50" : "",
                                language === 'TraditionalMongolian' ? "traditional-mongolian min-h-[100px]" : ""
                              )}
                              value={opt}
                              onChange={(e) => {
                                const newOpts = [...q.options];
                                newOpts[oIdx] = e.target.value;
                                updateQuestion(q.id, { options: newOpts });
                              }}
                            />
                          </div>
                        ))}
                      </div>
                      <div className="pt-2">
                        <label className="text-xs font-medium text-muted-foreground">Bloom түвшин</label>
                        <Select 
                          value={q.bloomLevel} 
                          onValueChange={(val: BloomLevel) => updateQuestion(q.id, { bloomLevel: val })}
                        >
                          <SelectTrigger className="h-8 text-xs">
                            <SelectValue />
                          </SelectTrigger>
                          <SelectContent>
                            {BLOOM_LEVELS.map(level => (
                              <SelectItem key={level} value={level}>{BLOOM_LABELS[level]}</SelectItem>
                            ))}
                          </SelectContent>
                        </Select>
                      </div>
                    </CardContent>
                  </Card>
                ))}
                {createdQuestions.length === 0 && (
                  <div className="text-center py-20 bg-white rounded-xl border-2 border-dashed">
                    <FileText className="w-12 h-12 text-slate-300 mx-auto mb-4" />
                    <p className="text-slate-500">Асуулт хараахан байхгүй байна.</p>
                    <p className="text-sm text-slate-400">AI-аар үүсгэх эсвэл гараар нэмнэ үү.</p>
                  </div>
                )}
              </div>
            </ScrollArea>
          </div>
        </div>
      </div>
    </div>
);

const RenderTeacherCorner = ({
  setView, grade, setGrade, subject, setSubject, lessonTopic, setLessonTopic,
  handleGenerateLessonPlan, isGeneratingLesson, lessonPlan, downloadLessonPlan,
  setLanguage
}: any) => (
    <div className="min-h-screen bg-slate-50 p-4 md:p-8">
      <div className="max-w-6xl mx-auto space-y-8">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-3">
            <BookOpen className="w-8 h-8 text-primary" />
            <h1 className="text-3xl font-bold">Багшийн булан</h1>
          </div>
          <div className="flex items-center gap-2">
            <Button variant="ghost" size="sm" onClick={() => setView('instructions')}>
              <Info className="w-4 h-4 mr-2" />
              Заавар
            </Button>
            <Button variant="outline" onClick={() => setView('student-section')}>
              <GraduationCap className="mr-2 w-4 h-4" />
              Сурагчийн хэсэг
            </Button>
            <Button variant="outline" onClick={() => setView('landing')}>Буцах</Button>
          </div>
        </div>

        <Tabs defaultValue="lesson-plan" className="w-full">
          <TabsList className="grid w-full grid-cols-2 lg:w-[400px]">
            <TabsTrigger value="lesson-plan">Хичээлийн төлөвлөгөө</TabsTrigger>
            <TabsTrigger value="resources">Арга зүйн зөвлөмж</TabsTrigger>
          </TabsList>

          <TabsContent value="lesson-plan" className="mt-6 space-y-6">
            <Card>
              <CardHeader>
                <CardTitle>AI Хичээлийн төлөвлөгөө боловсруулагч</CardTitle>
                <CardDescription>Сэдэв болон ангиа сонгож, Bloom-ын таксономид суурилсан төлөвлөгөө гаргана уу.</CardDescription>
              </CardHeader>
              <CardContent className="space-y-4">
                <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                  <div className="space-y-2">
                    <label className="text-sm font-medium">Анги</label>
                    <Select value={grade} onValueChange={setGrade}>
                      <SelectTrigger><SelectValue /></SelectTrigger>
                      <SelectContent>
                        {Array.from({ length: 12 }, (_, i) => i + 1).map((g) => (
                          <SelectItem key={g} value={g.toString()}>{g}-р анги</SelectItem>
                        ))}
                      </SelectContent>
                    </Select>
                  </div>
                  <div className="space-y-2">
                    <label className="text-sm font-medium">Хичээл</label>
                    <Select 
                      value={subject} 
                      onValueChange={(val) => {
                        setSubject(val);
                        if (val === 'Казах хэл' || val === 'Казах уран зохиол') {
                          setLanguage('Kazakh');
                        }
                      }}
                    >
                      <SelectTrigger><SelectValue /></SelectTrigger>
                      <SelectContent>
                        <SelectItem value="Монгол хэл">Монгол хэл</SelectItem>
                        <SelectItem value="Унших">Унших</SelectItem>
                        <SelectItem value="Бичиг">Бичиг</SelectItem>
                        <SelectItem value="Уран зохиол">Уран зохиол</SelectItem>
                        <SelectItem value="Математик">Математик</SelectItem>
                        <SelectItem value="Англи хэл">Англи хэл</SelectItem>
                        <SelectItem value="Орос хэл">Орос хэл</SelectItem>
                        <SelectItem value="Бусад гадаад хэл">Бусад гадаад хэл</SelectItem>
                        <SelectItem value="Хүн ба орчин">Хүн ба орчин</SelectItem>
                        <SelectItem value="Хүн ба нийгэм">Хүн ба нийгэм</SelectItem>
                        <SelectItem value="Түүх">Түүх</SelectItem>
                        <SelectItem value="Газар зүй">Газар зүй</SelectItem>
                        <SelectItem value="Иргэний боловсрол">Иргэний боловсрол</SelectItem>
                        <SelectItem value="Нийгэм судлал">Нийгэм судлал</SelectItem>
                        <SelectItem value="Эдийн засаг">Эдийн засаг</SelectItem>
                        <SelectItem value="Биологи">Биологи</SelectItem>
                        <SelectItem value="Физик">Физик</SelectItem>
                        <SelectItem value="Хими">Хими</SelectItem>
                        <SelectItem value="Мэдээллийн технологи">Мэдээллийн технологи</SelectItem>
                        <SelectItem value="Дизайн технологи (А)">Дизайн технологи (А)</SelectItem>
                        <SelectItem value="Дизайн технологи (Б)">Дизайн технологи (Б)</SelectItem>
                        <SelectItem value="Дүрслэх урлаг">Дүрслэх урлаг</SelectItem>
                        <SelectItem value="Хөгжим">Хөгжим</SelectItem>
                        <SelectItem value="Биеийн тамир">Биеийн тамир</SelectItem>
                        <SelectItem value="Казах хэл">Казах хэл</SelectItem>
                        <SelectItem value="Казах уран зохиол">Казах уран зохиол</SelectItem>
                      </SelectContent>
                    </Select>
                  </div>
                  <div className="space-y-2">
                    <label className="text-sm font-medium">Сэдэв</label>
                    <input 
                      type="text" 
                      placeholder="Жишээ: Нарны аймаг"
                      className="w-full p-2 border rounded-md"
                      value={lessonTopic}
                      onChange={(e) => setLessonTopic(e.target.value)}
                    />
                  </div>
                </div>
                <Button className="w-full" onClick={handleGenerateLessonPlan} disabled={!lessonTopic || isGeneratingLesson}>
                  {isGeneratingLesson ? "Боловсруулж байна..." : "Төлөвлөгөө гаргах"}
                  <Brain className="ml-2 w-4 h-4" />
                </Button>
              </CardContent>
            </Card>

            {lessonPlan && (
              <motion.div initial={{ opacity: 0, y: 20 }} animate={{ opacity: 1, y: 0 }} className="space-y-6">
                <Card className="border-2 border-primary/20">
                  <CardHeader>
                    <div className="flex flex-col md:flex-row items-start md:items-center justify-between gap-4">
                      <CardTitle className="text-2xl">{lessonPlan.title}</CardTitle>
                      <div className="flex flex-wrap gap-2">
                        <Button variant="outline" size="sm" onClick={() => downloadLessonPlan('docx')} className="h-8 text-xs">
                          <FileText className="w-3 h-3 mr-1 text-blue-600" />
                          Word
                        </Button>
                        <Button variant="outline" size="sm" onClick={() => downloadLessonPlan('pdf')} className="h-8 text-xs">
                          <FileText className="w-3 h-3 mr-1 text-red-600" />
                          PDF
                        </Button>
                        <Button variant="outline" size="sm" onClick={() => downloadLessonPlan('pptx')} className="h-8 text-xs">
                          <FileText className="w-3 h-3 mr-1 text-orange-600" />
                          PPT
                        </Button>
                        <Button variant="outline" size="sm" onClick={() => downloadLessonPlan('xlsx')} className="h-8 text-xs">
                          <FileText className="w-3 h-3 mr-1 text-green-600" />
                          Excel
                        </Button>
                        <Button variant="ghost" size="sm" onClick={() => downloadLessonPlan('txt')} className="h-8 text-xs">
                          <Download className="w-3 h-3 mr-1" />
                          TXT
                        </Button>
                      </div>
                    </div>
                    <div className="flex gap-2 mt-2">
                      <Badge>{grade}-р анги</Badge>
                      <Badge variant="outline">{subject}</Badge>
                    </div>
                  </CardHeader>
                  <CardContent className="space-y-6">
                    <div>
                      <h4 className="font-bold flex items-center gap-2 mb-2">
                        <CheckCircle2 className="w-4 h-4 text-green-500" />
                        Суралцахуйн зорилтууд
                      </h4>
                      <ul className="list-disc list-inside space-y-1 text-slate-700">
                        {lessonPlan.objectives.map((obj: string, i: number) => <li key={i}>{obj}</li>)}
                      </ul>
                    </div>

                    <div>
                      <h4 className="font-bold flex items-center gap-2 mb-4">
                        <LayoutDashboard className="w-4 h-4 text-blue-500" />
                        Хичээлийн үйл ажиллагаа (Bloom түвшнээр)
                      </h4>
                      <div className="space-y-4">
                        {lessonPlan.activities.map((act: any, i: number) => (
                          <div key={i} className="flex gap-4 p-4 bg-slate-50 rounded-lg border">
                            <div className="shrink-0">
                              <Badge style={{ backgroundColor: BLOOM_COLORS[act.bloomLevel as BloomLevel], color: 'white' }}>
                                {BLOOM_LABELS[act.bloomLevel as BloomLevel]}
                              </Badge>
                              <div className="text-[10px] text-center mt-1 text-muted-foreground font-mono">{act.duration}</div>
                            </div>
                            <p className="text-sm text-slate-700">{act.description}</p>
                          </div>
                        ))}
                      </div>
                    </div>

                    <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                      <div className="p-4 bg-orange-50 rounded-lg border border-orange-100">
                        <h4 className="font-bold text-orange-900 mb-2 flex items-center gap-2">
                          <FileText className="w-4 h-4" />
                          Үнэлгээ
                        </h4>
                        <p className="text-sm text-orange-800">{lessonPlan.assessment}</p>
                      </div>
                      <div className="p-4 bg-green-50 rounded-lg border border-green-100">
                        <h4 className="font-bold text-green-900 mb-2 flex items-center gap-2">
                          <BookOpen className="w-4 h-4" />
                          Хэрэглэгдэхүүн
                        </h4>
                        <ul className="list-disc list-inside text-sm text-green-800">
                          {lessonPlan.resources.map((res: string, i: number) => <li key={i}>{res}</li>)}
                        </ul>
                      </div>
                    </div>
                  </CardContent>
                </Card>
              </motion.div>
            )}
          </TabsContent>

          <TabsContent value="resources" className="mt-6">
            <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
              {BLOOM_LEVELS.map((level) => (
                <Card key={level} className="hover:shadow-md transition-shadow">
                  <CardHeader className="pb-2">
                    <Badge style={{ backgroundColor: BLOOM_COLORS[level], color: 'white' }} className="w-fit">
                      {BLOOM_LABELS[level]}
                    </Badge>
                    <CardTitle className="text-lg mt-2">{level}</CardTitle>
                  </CardHeader>
                  <CardContent>
                    <p className="text-sm text-muted-foreground">
                      {level === 'Remember' && "Сурагчид өмнөх мэдлэгээ сэргээн санах, нэрлэх, тодорхойлох чадвар."}
                      {level === 'Understand' && "Мэдээллийг тайлбарлах, ангилах, гол санааг нэгтгэн дүгнэх чадвар."}
                      {level === 'Apply' && "Мэдлэгээ шинэ нөхцөл байдалд ашиглах, асуудал шийдвэрлэх чадвар."}
                      {level === 'Analyze' && "Мэдээллийг хэсэгчлэн хуваах, уялдаа холбоог тогтоох чадвар."}
                      {level === 'Evaluate' && "Шийдвэр гаргах, шүүмжлэлтэй хандах, үнэлэлт өгөх чадвар."}
                      {level === 'Create' && "Шинэ санаа дэвшүүлэх, бүтээл туурвих, төлөвлөгөө боловсруулах чадвар."}
                    </p>
                  </CardContent>
                </Card>
              ))}
            </div>
          </TabsContent>
        </Tabs>
      </div>
    </div>
);

const RenderReport = ({
  isAnalyzing, studentName, studentGroup, subject, grade, setView, bloomData,
  questions, responses, lessonPlan, isGeneratingPlan,
  generateLessonPlan, downloadLessonPlan,
  isDriveConnected, connectDrive, disconnectDrive, uploadToDrive, isUploadingToDrive, analysis,
  showPedagogicalAnalysis = true
}: any) => {
    const [hasUploaded, setHasUploaded] = React.useState(false);

    React.useEffect(() => {
      if (isDriveConnected && analysis && !isAnalyzing && !hasUploaded) {
        const content = `
Сурагч: ${studentName} ${studentGroup ? `(${studentGroup} бүлэг)` : ''}
Хичээл: ${subject}
Анги: ${grade}
Дүн: ${Math.round((responses.filter((r: any) => r.isCorrect).length / questions.length) * 100)}%

Сэтгэлгээний түвшин: ${analysis?.thinkingLevel || ''}
Танин мэдэхүйн чадвар: ${analysis?.cognitiveAbility || ''}
Суралцах арга барил: ${analysis?.learningStyle || ''}

Педагогик дүгнэлт:
${analysis?.pedagogicalOverview || ''}

Сул тал:
${analysis?.weakAreas?.join(', ') || ''}

Зөвлөмж:
${analysis?.remedialSuggestions || ''}

Тоглоомд суурилсан төлөвлөгөө:
${analysis?.learningPlan?.title || ''}
${analysis?.learningPlan?.description || ''}
`.trim();
        uploadToDrive(`Analysis_${studentName}_${new Date().getTime()}.txt`, content);
        setHasUploaded(true);
      }
    }, [isDriveConnected, analysis, isAnalyzing, hasUploaded]);

    if (isAnalyzing) {
      return (
        <div className="min-h-screen flex flex-col items-center justify-center p-4 bg-slate-50">
          <div className="space-y-6 text-center">
            <motion.div
              animate={{ rotate: 360 }}
              transition={{ duration: 2, repeat: Infinity, ease: "linear" }}
            >
              <Brain className="w-16 h-16 text-primary mx-auto" />
            </motion.div>
            <div className="space-y-2">
              <h2 className="text-2xl font-bold">Анализ хийж байна...</h2>
              <p className="text-muted-foreground">AI таны гүйцэтгэлд дүн шинжилгээ хийж, педагогик зөвлөмж бэлтгэж байна.</p>
            </div>
          </div>
        </div>
      );
    }

    return (
      <div className="min-h-screen bg-slate-50 p-4 md:p-8">
        <div className="max-w-6xl mx-auto space-y-8">
          <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
            <div className="space-y-1">
              <h1 className="text-3xl font-bold">Бүрэн аналитик тайлан</h1>
              <p className="text-muted-foreground">Сурагч: {studentName} {studentGroup ? `(${studentGroup} бүлэг)` : ''} | {subject} | {grade} анги</p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              {showPedagogicalAnalysis && (
                <>
                  <Button 
                    variant="outline" 
                    size="sm"
                    onClick={() => {
                      const content = `Сурагч: ${studentName} ${studentGroup ? `(${studentGroup} бүлэг)` : ''}\nХичээл: ${subject}\nАнги: ${grade}\nДүн: ${Math.round((responses.filter((r: any) => r.isCorrect).length / questions.length) * 100)}%\n\nСэтгэлгээний түвшин: ${analysis?.thinkingLevel || ''}\nТанин мэдэхүйн чадвар: ${analysis?.cognitiveAbility || ''}\nСуралцах арга барил: ${analysis?.learningStyle || ''}\n\nПедагогик дүгнэлт:\n${analysis?.pedagogicalOverview || ''}\n\nСул тал:\n${analysis?.weakAreas?.join(', ') || ''}\n\nЗөвлөмж:\n${analysis?.remedialSuggestions || ''}`;
                      navigator.clipboard.writeText(content);
                      alert('Тайлан хуулагдлаа!');
                    }}
                    className="flex items-center gap-2"
                  >
                    <Copy className="w-4 h-4" />
                    Хуулах
                  </Button>

                  <Button 
                    variant="outline" 
                    size="sm"
                    onClick={() => {
                      const doc = new Document({
                        sections: [{
                          properties: {},
                          children: [
                            new Paragraph({
                              text: "СУРАГЧИЙН АНАЛИТИК ТАЙЛАН",
                              heading: HeadingLevel.HEADING_1,
                              alignment: AlignmentType.CENTER,
                              spacing: { after: 400 }
                            }),
                            new Paragraph({
                              children: [
                                new TextRun({ text: "Сурагчийн мэдээлэл", bold: true, size: 28 }),
                              ],
                              spacing: { after: 200 }
                            }),
                            new Paragraph({ text: `Нэр: ${studentName}` }),
                            new Paragraph({ text: `Бүлэг: ${studentGroup || 'Байхгүй'}` }),
                            new Paragraph({ text: `Хичээл: ${subject}` }),
                            new Paragraph({ text: `Анги: ${grade}` }),
                            new Paragraph({ 
                              text: `Гүйцэтгэл: ${Math.round((responses.filter((r: any) => r.isCorrect).length / questions.length) * 100)}%`,
                              spacing: { after: 400 }
                            }),
                            new Paragraph({
                              children: [
                                new TextRun({ text: "AI Дүн шинжилгээ", bold: true, size: 28 }),
                              ],
                              spacing: { after: 200 }
                            }),
                            new Paragraph({ text: `Сэтгэлгээний түвшин: ${analysis?.thinkingLevel || 'Тодорхойгүй'}` }),
                            new Paragraph({ text: `Танин мэдэхүйн чадвар: ${analysis?.cognitiveAbility || 'Тодорхойгүй'}` }),
                            new Paragraph({ text: `Суралцах арга барил: ${analysis?.learningStyle || 'Тодорхойгүй'}` }),
                            new Paragraph({ 
                              children: [new TextRun({ text: "Педагогик дүгнэлт:", bold: true })],
                              spacing: { before: 200 } 
                            }),
                            new Paragraph({ text: analysis?.pedagogicalOverview || '' }),
                            new Paragraph({ 
                              children: [new TextRun({ text: "Сул талууд:", bold: true })],
                              spacing: { before: 200 }
                            }),
                            new Paragraph({ text: analysis?.weakAreas?.join(', ') || 'Байхгүй' }),
                            new Paragraph({ 
                              children: [new TextRun({ text: "Зөвлөмж:", bold: true })],
                              spacing: { before: 200 }
                            }),
                            new Paragraph({ text: analysis?.remedialSuggestions || '' }),
                            new Paragraph({ 
                              text: "ТЕСТИЙН ДЭЛГЭРЭНГҮЙ", 
                              heading: HeadingLevel.HEADING_2,
                              alignment: AlignmentType.CENTER,
                              spacing: { before: 400, after: 200 }
                            }),
                            ...questions.flatMap((q: any, idx: number) => {
                              const r = responses.find((resp: any) => resp.questionId === q.id);
                              return [
                                new Paragraph({
                                  children: [
                                    new TextRun({ text: `Асуулт ${idx + 1}: `, bold: true }),
                                    new TextRun({ text: q.text })
                                  ],
                                  spacing: { before: 200 }
                                }),
                                new Paragraph({
                                  children: [
                                    new TextRun({ text: `Сурагчийн хариулт: `, bold: true }),
                                    new TextRun({ text: r?.selectedAnswer || 'Хариулаагүй' })
                                  ]
                                }),
                                new Paragraph({
                                  children: [
                                    new TextRun({ text: `Зөв эсэх: `, bold: true }),
                                    new TextRun({ 
                                      text: r?.isCorrect ? 'Зөв' : 'Буруу',
                                      color: r?.isCorrect ? "008000" : "FF0000"
                                    })
                                  ]
                                }),
                                new Paragraph({
                                  children: [
                                    new TextRun({ text: `Тайлбар: `, bold: true }),
                                    new TextRun({ text: q.explanation || 'Байхгүй' })
                                  ],
                                  spacing: { after: 200 }
                                })
                              ];
                            })
                          ],
                        }],
                      });

                      Packer.toBlob(doc).then((blob: any) => {
                        saveAs(blob, `Analysis_${studentName}.docx`);
                      });
                    }}
                    className="flex items-center gap-2"
                  >
                    <FileText className="w-4 h-4" />
                    Word татах
                  </Button>

                  <Button 
                    variant="outline" 
                    size="sm"
                    onClick={() => {
                      const worksheet = XLSX.utils.json_to_sheet([{
                        'Сурагчийн нэр': studentName,
                        'Анги': grade,
                        'Бүлэг': studentGroup,
                        'Хичээл': subject,
                        'Гүйцэтгэл (%)': Math.round((responses.filter((r: any) => r.isCorrect).length / questions.length) * 100),
                        'Сэтгэлгээний түвшин': analysis?.thinkingLevel || '',
                        'Танин мэдэхүйн чадвар': analysis?.cognitiveAbility || '',
                        'Арга барил': analysis?.learningStyle || ''
                      }]);
                      const workbook = XLSX.utils.book_new();
                      XLSX.utils.book_append_sheet(workbook, worksheet, "Result");
                      XLSX.writeFile(workbook, `Analysis_${studentName}.xlsx`);
                    }}
                    className="flex items-center gap-2"
                  >
                    <Download className="w-4 h-4" />
                    Excel татах
                  </Button>

                  <Button 
                    variant="outline" 
                    size="sm"
                    onClick={() => {
                      let qaText = "\n\n--- ТЕСТИЙН ДЭЛГЭРЭНГҮЙ ---\n";
                      questions.forEach((q: any, idx: number) => {
                        const r = responses.find((resp: any) => resp.questionId === q.id);
                        qaText += `\nАсуулт ${idx + 1}: ${q.text}\n`;
                        qaText += `Сурагчийн хариулт: ${r?.selectedAnswer || 'Хариулаагүй'}\n`;
                        qaText += `Зөв эсэх: ${r?.isCorrect ? 'Зөв' : 'Буруу'}\n`;
                        if (q.explanation) qaText += `Тайлбар: ${q.explanation}\n`;
                      });

                      const content = `Сурагч: ${studentName} ${studentGroup ? `(${studentGroup} бүлэг)` : ''}\nХичээл: ${subject}\nАнги: ${grade}\nДүн: ${Math.round((responses.filter((r: any) => r.isCorrect).length / questions.length) * 100)}%\n\nСэтгэлгээний түвшин: ${analysis?.thinkingLevel || ''}\nТанин мэдэхүйн чадвар: ${analysis?.cognitiveAbility || ''}\nСуралцах арга барил: ${analysis?.learningStyle || ''}\n\nПедагогик дүгнэлт:\n${analysis?.pedagogicalOverview || ''}\n\nСул тал:\n${analysis?.weakAreas?.join(', ') || ''}\n\nЗөвлөмж:\n${analysis?.remedialSuggestions || ''}${qaText}`;
                      const blob = new Blob([content], { type: 'text/plain' });
                      const url = URL.createObjectURL(blob);
                      const a = document.createElement('a');
                      a.href = url;
                      a.download = `Analysis_${studentName}_${new Date().getTime()}.txt`;
                      a.click();
                      URL.revokeObjectURL(url);
                    }}
                    className="flex items-center gap-2"
                  >
                    <Download className="w-4 h-4" />
                    TXT татах
                  </Button>

                  {!isDriveConnected ? (
                    <Button variant="outline" size="sm" onClick={connectDrive} className="flex items-center gap-2">
                      <Cloud className="w-4 h-4" />
                      Drive холбох
                    </Button>
                  ) : (
                    <div className="flex items-center gap-2">
                      <Button 
                        variant="outline" 
                        size="sm"
                        onClick={() => {
                          const content = `Сурагч: ${studentName} ${studentGroup ? `(${studentGroup} бүлэг)` : ''}\nХичээл: ${subject}\nАнги: ${grade}\nДүн: ${Math.round((responses.filter((r: any) => r.isCorrect).length / questions.length) * 100)}%\n\nСэтгэлгээний түвшин: ${analysis?.thinkingLevel || ''}\nТанин мэдэхүйн чадвар: ${analysis?.cognitiveAbility || ''}\nСуралцах арга барил: ${analysis?.learningStyle || ''}\n\nПедагогик дүгнэлт:\n${analysis?.pedagogicalOverview || ''}\n\nСул тал:\n${analysis?.weakAreas?.join(', ') || ''}\n\nЗөвлөмж:\n${analysis?.remedialSuggestions || ''}`;
                          uploadToDrive(`Analysis_${studentName}_${new Date().getTime()}.txt`, content);
                        }} 
                        disabled={isUploadingToDrive}
                        className="flex items-center gap-2 bg-green-50 border-green-200 text-green-700 hover:bg-green-100"
                      >
                        {isUploadingToDrive ? <Loader2 className="w-4 h-4 animate-spin" /> : <CloudUpload className="w-4 h-4" />}
                        Drive хадгалах
                      </Button>
                      <Button 
                        variant="ghost" 
                        size="sm" 
                        onClick={disconnectDrive}
                        className="text-red-500 hover:text-red-600"
                        title="Drive холболт салгах"
                      >
                        <Trash2 className="w-4 h-4" />
                      </Button>
                    </div>
                  )}
                </>
              )}
              <Button size="sm" onClick={() => setView(showPedagogicalAnalysis ? 'dashboard' : 'student-section')}>Буцах</Button>
            </div>
          </div>

          <div className="grid grid-cols-1 gap-8">
            {/* Charts */}
            <div className="space-y-8">
              <Card>
                <CardHeader>
                  <CardTitle>Bloom түвшний гүйцэтгэл</CardTitle>
                  <CardDescription>Сэтгэлгээний түвшин бүрээрх амжилт</CardDescription>
                </CardHeader>
                <CardContent className="h-[400px]">
                  <ResponsiveContainer width="100%" height="100%">
                    <RadarChart cx="50%" cy="50%" outerRadius="80%" data={bloomData}>
                      <PolarGrid />
                      <PolarAngleAxis dataKey="subject" />
                      <PolarRadiusAxis angle={30} domain={[0, 100]} />
                      <Radar
                        name="Гүйцэтгэл"
                        dataKey="A"
                        stroke="#2563eb"
                        fill="#3b82f6"
                        fillOpacity={0.6}
                      />
                    </RadarChart>
                  </ResponsiveContainer>
                </CardContent>
              </Card>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                <Card>
                  <CardHeader>
                    <CardTitle className="text-lg">Ерөнхий дүн</CardTitle>
                  </CardHeader>
                  <CardContent className="text-center py-6">
                    <div className="text-5xl font-bold text-primary mb-2">
                      {Math.round((responses.filter((r: any) => r.isCorrect).length / questions.length) * 100)}%
                    </div>
                    <p className="text-sm text-muted-foreground">Нийт {questions.length} асуултаас {responses.filter((r: any) => r.isCorrect).length} зөв</p>
                  </CardContent>
                </Card>

                <Card>
                  <CardHeader>
                    <CardTitle className="text-lg">Хамгийн өндөр түвшин</CardTitle>
                  </CardHeader>
                  <CardContent className="text-center py-6">
                    <div className="text-2xl font-bold text-green-600 mb-2">
                      {bloomData.filter((d: any) => d.A >= 70).sort((a: any, b: any) => b.level - a.level)[0]?.subject || 'Анхан шат'}
                    </div>
                    <p className="text-sm text-muted-foreground">70%-иас дээш гүйцэтгэлтэй</p>
                  </CardContent>
                </Card>
              </div>

              {/* Pedagogical Insights - Hidden for students */}
              {showPedagogicalAnalysis && (
                <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                  <Card className="bg-blue-50 border-blue-200">
                    <CardHeader className="pb-2">
                      <CardTitle className="text-sm font-bold flex items-center gap-2">
                        <Brain className="w-4 h-4 text-blue-600" />
                        Сэтгэлгээний түвшин
                      </CardTitle>
                    </CardHeader>
                    <CardContent>
                      <div className="text-lg font-bold text-blue-900">{analysis?.thinkingLevel || 'Тодорхойлж байна...'}</div>
                    </CardContent>
                  </Card>
                  <Card className="bg-purple-50 border-purple-200">
                    <CardHeader className="pb-2">
                      <CardTitle className="text-sm font-bold flex items-center gap-2">
                        <Lightbulb className="w-4 h-4 text-purple-600" />
                        Танин мэдэхүйн чадвар
                      </CardTitle>
                    </CardHeader>
                    <CardContent>
                      <div className="text-lg font-bold text-purple-900">{analysis?.cognitiveAbility || 'Тодорхойлж байна...'}</div>
                    </CardContent>
                  </Card>
                  <Card className="bg-orange-50 border-orange-200">
                    <CardHeader className="pb-2">
                      <CardTitle className="text-sm font-bold flex items-center gap-2">
                        <Users className="w-4 h-4 text-orange-600" />
                        Суралцах арга барил
                      </CardTitle>
                    </CardHeader>
                    <CardContent>
                      <div className="text-lg font-bold text-orange-900">{analysis?.learningStyle || 'Тодорхойлж байна...'}</div>
                    </CardContent>
                  </Card>
                </div>
              )}

              {showPedagogicalAnalysis && (
                <Card>
                  <CardHeader>
                    <CardTitle className="flex items-center gap-2">
                      <GraduationCap className="w-5 h-5 text-primary" />
                      Педагогик дүгнэлт
                    </CardTitle>
                  </CardHeader>
                  <CardContent className="space-y-6">
                    <div className="prose max-w-none text-slate-700">
                      {analysis?.pedagogicalOverview}
                    </div>
                    
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-8 pt-4">
                      <div className="space-y-3">
                        <h4 className="font-bold text-red-600 flex items-center gap-2">
                          <AlertCircle className="w-4 h-4" />
                          Сул тал (Анхаарах хэсэг)
                        </h4>
                        <ul className="list-disc list-inside space-y-1 text-sm">
                          {analysis?.weakAreas?.map((area: any, i: number) => (
                            <li key={i}>{area}</li>
                          ))}
                        </ul>
                        <div className="p-3 bg-red-50 rounded-lg text-xs text-red-800">
                          <span className="font-bold">Шалтгаан:</span> {analysis?.gapReasons}
                        </div>
                      </div>
                      
                      <div className="space-y-3">
                        <h4 className="font-bold text-green-600 flex items-center gap-2">
                          <CheckCircle2 className="w-4 h-4" />
                          Багшид өгөх зөвлөмж
                        </h4>
                        <div className="text-sm text-slate-700 bg-slate-50 p-4 rounded-lg italic">
                          {analysis?.remedialSuggestions}
                        </div>
                      </div>
                    </div>
                  </CardContent>
                </Card>
              )}

              {showPedagogicalAnalysis && analysis?.learningPlan && (
                <Card className="border-2 border-primary/20 bg-primary/5">
                  <CardHeader>
                    <CardTitle className="flex items-center gap-2">
                      <Gamepad2 className="w-5 h-5 text-primary" />
                      Тоглоомд суурилсан суралцах төлөвлөгөө
                    </CardTitle>
                    <CardDescription>{analysis.learningPlan.title}</CardDescription>
                  </CardHeader>
                  <CardContent className="space-y-4">
                    <p className="text-sm">{analysis.learningPlan.description}</p>
                    <div className="flex flex-wrap gap-2">
                      {analysis.learningPlan.games.map((game: any, i: number) => (
                        <Badge key={i} variant="secondary" className="bg-white">{game}</Badge>
                      ))}
                    </div>
                    <div className="bg-white p-4 rounded-lg border text-sm text-slate-700">
                      {analysis.learningPlan.plan}
                    </div>
                  </CardContent>
                </Card>
              )}
            </div>
          </div>
        </div>
      </div>
    );
};

const RenderTest = ({ 
  questions, currentQuestionIndex, subject, grade, handleAnswer, language 
}: any) => {
    const question = questions[currentQuestionIndex];
    const progress = ((currentQuestionIndex + 1) / questions.length) * 100;

    return (
      <div className="min-h-screen bg-slate-50 p-4 md:p-8">
        <div className="max-w-3xl mx-auto space-y-6">
          <div className="flex items-center justify-between">
            <div className="flex items-center gap-3">
              <div className="bg-green-100 p-2 rounded-lg">
                <GraduationCap className="w-5 h-5 text-green-600" />
              </div>
              <div className="space-y-0.5">
                <h2 className="text-xl font-bold text-slate-900">{subject}</h2>
                <p className="text-xs text-slate-500 font-medium uppercase tracking-wider">{grade} дугаар анги</p>
              </div>
            </div>
            <div className="text-right">
              <div className="text-sm font-bold text-slate-700">Асуулт {currentQuestionIndex + 1} / {questions.length}</div>
              <Progress value={progress} className="w-32 h-2 mt-2 bg-slate-200" />
            </div>
          </div>

          <AnimatePresence mode="wait">
            <motion.div
              key={currentQuestionIndex}
              initial={{ opacity: 0, x: 20 }}
              animate={{ opacity: 1, x: 0 }}
              exit={{ opacity: 0, x: -20 }}
            >
              <Card className="border-2">
                <CardHeader>
                  <div className="flex items-center gap-2 mb-2">
                    <Badge variant="secondary" style={{ backgroundColor: BLOOM_COLORS[question.bloomLevel as BloomLevel], color: 'white' }}>
                      {BLOOM_LABELS[question.bloomLevel as BloomLevel]}
                    </Badge>
                  </div>
                  <CardTitle className={cn(
                    "text-xl leading-relaxed",
                    // Question text should be horizontal Cyrillic for Traditional Mongolian subject
                  )}>
                    {question.text}
                  </CardTitle>
                </CardHeader>
                <CardContent className="grid gap-3">
                  {question.options.map((option: string, idx: number) => (
                    <Button
                      key={idx}
                      variant="outline"
                      className={cn(
                        "h-auto p-4 justify-start text-left text-base hover:border-primary hover:bg-primary/5 transition-all overflow-x-auto",
                        language === 'TraditionalMongolian' ? "flex-row h-64" : ""
                      )}
                      onClick={() => handleAnswer(idx)}
                    >
                      <span className="w-8 h-8 flex-shrink-0 rounded-full bg-slate-100 flex items-center justify-center mr-3 font-bold text-sm">
                        {String.fromCharCode(65 + idx)}
                      </span>
                      <div className={cn(
                        "flex-1",
                        language === 'TraditionalMongolian' ? "traditional-mongolian h-full" : ""
                      )}>
                        {option}
                      </div>
                    </Button>
                  ))}
                </CardContent>
              </Card>
            </motion.div>
          </AnimatePresence>
        </div>
      </div>
    );
};

const RenderLanding = ({ 
  studentName, setStudentName, grade, setGrade, subject, setSubject, 
  showCustomSubject, setShowCustomSubject, customSubject, setCustomSubject,
  publishedTests, setView, setTestTopic, setQuestions,
  isDriveConnected, connectDrive, disconnectDrive
}: any) => (
    <div className="min-h-screen flex flex-col items-center justify-center p-4 bg-gradient-to-b from-slate-50 to-slate-100">
      <div className="absolute top-4 right-4 flex items-center gap-2">
        {isDriveConnected ? (
          <div className="flex items-center gap-2 bg-white/50 backdrop-blur-sm p-1 px-3 rounded-full border border-slate-200 shadow-sm">
             <Cloud className="w-4 h-4 text-green-600" />
             <span className="text-xs font-medium text-green-700">Drive холбогдсон</span>
             <div className="w-[1px] h-3 bg-slate-200 mx-1" />
             <button 
               onClick={disconnectDrive}
               className="text-[10px] text-red-500 hover:text-red-700 font-bold uppercase tracking-wider"
             >
               Салгах
             </button>
          </div>
        ) : (
          <Button 
            variant="ghost" 
            size="sm" 
            onClick={connectDrive}
            className="text-slate-400 hover:text-primary"
          >
            <Cloud className="w-4 h-4 mr-2" />
            Drive холбох
          </Button>
        )}
      </div>
      <motion.div 
        initial={{ opacity: 0, y: 20 }}
        animate={{ opacity: 1, y: 0 }}
        className="max-w-4xl w-full text-center space-y-8"
      >
        <div className="inline-flex items-center justify-center p-3 bg-primary/5 rounded-2xl mb-4">
          <Brain className="w-12 h-12 text-primary" />
        </div>
        <h1 className="text-5xl font-bold tracking-tight text-slate-900 sm:text-6xl">
          BloomEdu
        </h1>
        <p className="text-xl text-slate-600 max-w-2xl mx-auto">
          Bloom-ын таксономид суурилсан ухаалаг үнэлгээ, 
          анализ хийх систем.
        </p>

        <div className="flex justify-center">
          <Button variant="ghost" size="sm" className="text-slate-500 hover:text-primary" onClick={() => setView('instructions')}>
            <Info className="w-4 h-4 mr-2" />
            Системийг хэрхэн ашиглах вэ?
          </Button>
        </div>

        <motion.div 
          initial={{ opacity: 0, scale: 0.95 }}
          animate={{ opacity: 1, scale: 1 }}
          className="mt-12 bg-white rounded-3xl p-8 shadow-xl border border-slate-100 overflow-hidden relative group"
        >
          <div className="absolute top-0 right-0 p-6 opacity-5 group-hover:opacity-10 transition-opacity">
            <Share2 className="w-48 h-48 rotate-12" />
          </div>
          <div className="flex flex-col md:flex-row items-center gap-10 relative z-10">
            <div className="bg-white p-4 rounded-3xl shadow-2xl border-4 border-slate-50 shrink-0 transform -rotate-2 hover:rotate-0 transition-transform cursor-pointer overflow-hidden">
              <QRCodeSVG 
                value="https://ais-pre-ttlj6twwse3vuulzzv35sv-26293987261.asia-northeast1.run.app" 
                size={200}
                level="H"
                includeMargin={true}
                className="w-32 h-32 md:w-40 md:h-40"
              />
            </div>
            
            <div className="flex-1 text-center md:text-left space-y-4">
              <div className="space-y-1">
                <Badge className="bg-primary/10 text-primary border-none mb-2">ШИНЭ: Хуваалцах код</Badge>
                <h3 className="text-2xl font-bold text-slate-900">Системээ бусдад түгээх</h3>
                <p className="text-slate-500 max-w-lg mx-auto md:mx-0">
                  Уг QR кодыг утасныхаа камераар уншуулж эсвэл доорх холбоосыг хуулж аваад бусад багш, сурагчидтайгаа хуваалцаарай.
                </p>
              </div>
              <div className="flex flex-col sm:flex-row items-center gap-3">
                <div className="flex-1 w-full bg-slate-50 border border-slate-200 p-2.5 rounded-xl flex items-center gap-3 overflow-hidden">
                  <code className="text-xs font-mono text-slate-500 truncate flex-1">
                    https://ais-pre-ttlj6twwse3vuulzzv35sv-26293987261.asia-northeast1.run.app
                  </code>
                </div>
                <Button 
                   variant="outline"
                   className="w-full sm:w-auto rounded-xl hover:bg-primary hover:text-white transition-all group"
                   onClick={() => {
                     navigator.clipboard.writeText("https://ais-pre-ttlj6twwse3vuulzzv35sv-26293987261.asia-northeast1.run.app");
                     alert("Холбоос амжилттай хуулагдлаа!");
                   }}
                >
                  <Copy className="w-4 h-4 mr-2 group-hover:rotate-12 transition-transform" />
                  Холбоос хуулах
                </Button>
              </div>
            </div>
          </div>
        </motion.div>

        <div className="grid grid-cols-1 md:grid-cols-2 gap-8 mt-12">
          <motion.div whileHover={{ y: -5 }} className="h-full">
            <Card className="text-left h-full hover:shadow-2xl transition-all duration-300 border-0 bg-white shadow-xl rounded-3xl overflow-hidden group">
              <div className="h-2 bg-green-500" />
              <CardHeader className="pt-8 px-8">
                <div className="w-12 h-12 bg-green-50 rounded-2xl flex items-center justify-center mb-4 group-hover:scale-110 transition-transform">
                  <GraduationCap className="w-6 h-6 text-green-600" />
                </div>
                <CardTitle className="text-2xl font-bold text-slate-900">
                  Сурагчийн хэсэг
                </CardTitle>
                <CardDescription className="text-slate-500 text-base">Тест өгч, өөрийн сэтгэлгээний түвшинг тодорхойлох</CardDescription>
              </CardHeader>
              <CardContent className="px-8 pb-8">
                <p className="text-sm text-slate-600 mb-8 leading-relaxed">
                  Нийтлэгдсэн тестүүдийг өгч, өөрийн мэдлэгийн түвшинг Bloom-ын таксономиор тодорхойлон, 
                  анализ аваарай.
                </p>
                <Button className="w-full h-12 rounded-xl bg-green-600 hover:bg-green-700 shadow-lg shadow-green-200" onClick={() => setView('student-section')}>
                  <GraduationCap className="mr-2 w-5 h-5" />
                  Сурагчийн хэсэг рүү орох
                </Button>
              </CardContent>
            </Card>
          </motion.div>

          <motion.div whileHover={{ y: -5 }} className="h-full">
            <Card className="text-left h-full hover:shadow-2xl transition-all duration-300 border-0 bg-white shadow-xl rounded-3xl overflow-hidden group">
              <div className="h-2 bg-primary" />
              <CardHeader className="pt-8 px-8">
                <div className="w-12 h-12 bg-primary/5 rounded-2xl flex items-center justify-center mb-4 group-hover:scale-110 transition-transform">
                  <Users className="w-6 h-6 text-primary" />
                </div>
                <CardTitle className="text-2xl font-bold text-slate-900">
                  Багшийн хэсэг
                </CardTitle>
                <CardDescription className="text-slate-500 text-base">Тест үүсгэх, үр дүн шинжлэх, төлөвлөгөө боловсруулах</CardDescription>
              </CardHeader>
              <CardContent className="px-8 pb-8">
                <p className="text-sm text-slate-600 mb-8 leading-relaxed">
                  Сурагчдын мэдлэгийг Bloom-ын таксономийн 6 түвшнээр үнэлж, 
                  сул тал дээр нь үндэслэн хичээлийн төлөвлөгөө боловсруулаарай.
                </p>
                <div className="grid grid-cols-1 gap-3">
                  <Button variant="outline" className="justify-start h-12 rounded-xl border-2 hover:bg-primary/5 hover:border-primary transition-all" onClick={() => setView('creator')}>
                    <FileText className="mr-2 w-5 h-5 text-primary" />
                    Тест бүтээх
                  </Button>
                  <Button variant="outline" className="justify-start h-12 rounded-xl border-2 hover:bg-primary/5 hover:border-primary transition-all" onClick={() => setView('dashboard')}>
                    <LayoutDashboard className="mr-2 w-5 h-5 text-primary" />
                    Анализ & Дашборд
                  </Button>
                  <Button variant="outline" className="justify-start h-12 rounded-xl border-2 hover:bg-primary/5 hover:border-primary transition-all" onClick={() => setView('teacher-corner')}>
                    <BookOpen className="mr-2 w-5 h-5 text-primary" />
                    Багшийн булан
                  </Button>
                </div>
              </CardContent>
            </Card>
          </motion.div>
        </div>
      </motion.div>
    </div>
);

const RenderInstructions = ({ setView }: any) => (
    <div className="min-h-screen bg-slate-50 p-4 md:p-8">
      <div className="max-w-4xl mx-auto space-y-8">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-3">
            <Info className="w-8 h-8 text-primary" />
            <h1 className="text-3xl font-bold">Хэрэглэх заавар</h1>
          </div>
          <Button variant="outline" onClick={() => setView('landing')}>Буцах</Button>
        </div>

        <div className="grid grid-cols-1 gap-8">
          <Card className="overflow-hidden border-none shadow-md">
            <CardContent className="p-0">
              <div className="bg-gradient-to-r from-blue-600 to-indigo-700 p-6 md:p-8 text-white">
                <div className="flex flex-col md:flex-row items-center gap-8">
                  <div className="bg-white p-3 rounded-2xl shadow-xl flex flex-col items-center gap-2 overflow-hidden shadow-indigo-900/20">
                    <QRCodeSVG 
                      value="https://ais-pre-ttlj6twwse3vuulzzv35sv-26293987261.asia-northeast1.run.app" 
                      size={200}
                      level="H"
                      includeMargin={true}
                      className="w-32 h-32 md:w-40 md:h-40"
                    />
                    <div className="flex items-center gap-1.5 px-3 py-1 bg-blue-50 rounded-full">
                      <div className="w-2 h-2 rounded-full bg-blue-500 animate-pulse" />
                      <span className="text-[10px] font-bold text-blue-600 uppercase tracking-widest">Scan Me</span>
                    </div>
                  </div>
                  <div className="flex-1 space-y-4 text-center md:text-left">
                    <div className="space-y-2">
                      <h3 className="text-2xl font-bold flex items-center justify-center md:justify-start gap-3">
                        <Share2 className="w-7 h-7" />
                        Системийг хуваалцах
                      </h3>
                      <p className="text-blue-100 text-sm md:text-base max-w-xl leading-relaxed">
                        Энэхүү QR кодыг гар утсаараа сканнердаж эсвэл доорх холбоосыг хуулж аван бусад багш, сурагчдад илгээх боломжтой. Сурагчид холбоосоор орж шууд тестээ өгөх боломжтой болно.
                      </p>
                    </div>
                    <div className="flex flex-col sm:flex-row items-center gap-3">
                      <div className="flex-1 w-full flex items-center gap-3 bg-white/10 backdrop-blur-md border border-white/20 p-3 rounded-xl transition-all hover:bg-white/20">
                        <code className="text-xs md:text-sm font-mono text-white flex-1 overflow-hidden truncate select-all">
                          https://ais-pre-ttlj6twwse3vuulzzv35sv-26293987261.asia-northeast1.run.app
                        </code>
                        <Button 
                          variant="ghost" 
                          size="icon"
                          className="h-9 w-9 text-white hover:bg-white/20 hover:text-white rounded-lg transition-all"
                          onClick={() => {
                            navigator.clipboard.writeText("https://ais-pre-ttlj6twwse3vuulzzv35sv-26293987261.asia-northeast1.run.app");
                            alert("Холбоос амжилттай хуулагдлаа!");
                          }}
                        >
                          <Copy className="w-4 h-4" />
                        </Button>
                      </div>
                    </div>
                  </div>
                </div>
              </div>
            </CardContent>
          </Card>

          <Card>
            <CardHeader>
              <CardTitle className="flex items-center gap-2 text-primary">
                <Users className="w-5 h-5" />
                Багш нарт зориулсан заавар
              </CardTitle>
            </CardHeader>
            <CardContent className="space-y-6">
              <div className="space-y-4">
                <div className="flex gap-4">
                  <div className="flex-shrink-0 w-8 h-8 rounded-full bg-primary text-white flex items-center justify-center font-bold">1</div>
                  <div>
                    <h4 className="font-bold">Тест бүтээх</h4>
                    <p className="text-slate-600 text-sm">"Тест бүтээх" цэс рүү орж хичээл, ангиа сонгоно. AI ашиглан автоматаар асуулт үүсгэх эсвэл файлаас (Word, Excel, JSON, PDF) асуулт оруулж болно.</p>
                  </div>
                </div>
                <div className="flex gap-4">
                  <div className="flex-shrink-0 w-8 h-8 rounded-full bg-primary text-white flex items-center justify-center font-bold">2</div>
                  <div>
                    <h4 className="font-bold">Нийтлэх</h4>
                    <p className="text-slate-600 text-sm">Үүсгэсэн асуултуудаа хянаж үзээд "Нийтлэх" товчийг дарна. Ингэснээр сурагчид уг тестийг өгөх боломжтой болно.</p>
                  </div>
                </div>
                <div className="flex gap-4">
                  <div className="flex-shrink-0 w-8 h-8 rounded-full bg-primary text-white flex items-center justify-center font-bold">3</div>
                  <div>
                    <h4 className="font-bold">Анализ хийх</h4>
                    <p className="text-slate-600 text-sm">"Анализ & Дашборд" хэсгээс сурагчдын нийт амжилт, Bloom түвшний гүйцэтгэлийг нэгдсэн байдлаар харна.</p>
                  </div>
                </div>
                <div className="flex gap-4">
                  <div className="flex-shrink-0 w-8 h-8 rounded-full bg-primary text-white flex items-center justify-center font-bold">4</div>
                  <div>
                    <h4 className="font-bold">Хичээлийн төлөвлөгөө</h4>
                    <p className="text-slate-600 text-sm">"Багшийн булан" хэсэгт AI ашиглан Bloom таксономид суурилсан хичээлийн төлөвлөгөөг автоматаар боловсруулж, Word, PDF хэлбэрээр татаж авна.</p>
                  </div>
                </div>
              </div>
            </CardContent>
          </Card>

          <Card>
            <CardHeader>
              <CardTitle className="flex items-center gap-2 text-green-600">
                <GraduationCap className="w-5 h-5" />
                Сурагчдад зориулсан заавар
              </CardTitle>
            </CardHeader>
            <CardContent className="space-y-6">
              <div className="space-y-4">
                <div className="flex gap-4">
                  <div className="flex-shrink-0 w-8 h-8 rounded-full bg-green-600 text-white flex items-center justify-center font-bold">1</div>
                  <div>
                    <h4 className="font-bold">Нэвтрэх</h4>
                    <p className="text-slate-600 text-sm">"Сурагчийн хэсэг" рүү орж өөрийн нэр, анги, хичээлээ сонгоно.</p>
                  </div>
                </div>
                <div className="flex gap-4">
                  <div className="flex-shrink-0 w-8 h-8 rounded-full bg-green-600 text-white flex items-center justify-center font-bold">2</div>
                  <div>
                    <h4 className="font-bold">Тест өгөх</h4>
                    <p className="text-slate-600 text-sm">Багшийн нийтэлсэн тестүүдээс сонгож өгнө. Тест нь Bloom таксономийн 6 түвшний асуултуудаас бүрдэнэ.</p>
                  </div>
                </div>
                <div className="flex gap-4">
                  <div className="flex-shrink-0 w-8 h-8 rounded-full bg-green-600 text-white flex items-center justify-center font-bold">3</div>
                  <div>
                    <h4 className="font-bold">Үр дүнгээ харах</h4>
                    <p className="text-slate-600 text-sm">Тест дууссаны дараа AI таны хариултад анализ хийж, аль түвшний сэтгэлгээ илүү хөгжсөн болохыг диаграммаар харуулна.</p>
                  </div>
                </div>
                <div className="flex gap-4">
                  <div className="flex-shrink-0 w-8 h-8 rounded-full bg-green-600 text-white flex items-center justify-center font-bold">4</div>
                  <div>
                    <h4 className="font-bold">Түүх хянах</h4>
                    <p className="text-slate-600 text-sm">"Миний түүх" хэсгээс өмнө өгсөн бүх тестийн үр дүн, анализыг хүссэн үедээ эргэж харах боломжтой.</p>
                  </div>
                </div>
              </div>
            </CardContent>
          </Card>
        </div>
      </div>
    </div>
);


const RenderStudentSection = ({ 
  studentName, setStudentName, studentGroup, setStudentGroup, grade, setGrade, subject, setSubject, 
  showCustomSubject, setShowCustomSubject, customSubject, setCustomSubject,
  publishedTests, setView, setTestTopic, setQuestions, testHistory,
  setResponses, setAnalysis, setLessonPlan, setCurrentQuestionIndex,
  language, setLanguage, deleteTestResult, setIsTeacherReport
}: any) => {
  const filteredTests = publishedTests.filter((t: any) => 
    t.grade === grade && 
    t.subject === (showCustomSubject ? customSubject : subject) &&
    (t.language === language || !t.language)
  );

  return (
    <div className="min-h-screen bg-[#f8fafc] p-4 md:p-8">
      <div className="max-w-7xl mx-auto space-y-6">
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 bg-white p-6 rounded-2xl shadow-sm border border-slate-100">
          <div className="flex items-center gap-4">
            <div className="bg-primary/10 p-3 rounded-xl">
              <GraduationCap className="w-8 h-8 text-primary" />
            </div>
            <div>
              <h1 className="text-2xl font-bold text-slate-900">Сурагчийн хэсэг</h1>
              <p className="text-sm text-slate-500">Мэдлэгээ сорьж, өөрийгөө хөгжүүл</p>
            </div>
          </div>
          <div className="flex items-center gap-2">
            <AppShareButton variant="ghost" className="text-slate-600 hidden sm:flex" />
            <Button variant="ghost" size="sm" className="text-slate-600" onClick={() => setView('instructions')}>
              <Info className="w-4 h-4 mr-2" />
              Заавар
            </Button>
            <div className="h-6 w-[1px] bg-slate-200 mx-2 hidden md:block" />
            <Button variant="outline" className="rounded-xl" onClick={() => setView('landing')}>
              <ChevronLeft className="w-4 h-4 mr-1" />
              Буцах
            </Button>
          </div>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
          {/* Main Area: Test Selection */}
          <div className="lg:col-span-8 space-y-6">
            <Card className="shadow-sm border-slate-200 overflow-hidden">
               <CardHeader className="bg-slate-50/50 border-b">
                  <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
                    <CardTitle className="text-xl">Тест сонгох</CardTitle>
                    <div className="flex items-center gap-2 text-xs text-slate-400 bg-white px-2 py-1 rounded-md border border-slate-100 shadow-sm">
                      <Save className="w-3 h-3 text-green-500" />
                      Тестүүд хөтөчид хадгалаатай байна
                    </div>
                  </div>
                <CardDescription>Өөрийн анги болон хичээлийг сонгож, нийтлэгдсэн тестүүдээс өгнө үү.</CardDescription>
              </CardHeader>
              <CardContent className="p-6 space-y-6">
                <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                  <div className="space-y-2 col-span-1 md:col-span-2">
                    <label className="text-sm font-medium flex items-center gap-2">
                       <Globe className="w-4 h-4 text-slate-400" />
                       Хэл сонгох
                    </label>
                    <div className="flex border rounded-md overflow-hidden bg-slate-100 p-1">
                      <button 
                        className={cn(
                          "flex-1 py-1.5 text-[10px] font-medium rounded-md transition-all",
                          language === 'Mongolian' ? "bg-white shadow-sm text-primary" : "text-slate-500 hover:text-slate-700"
                        )}
                        onClick={() => setLanguage('Mongolian')}
                      >
                        Монгол
                      </button>
                      <button 
                        className={cn(
                          "flex-1 py-1.5 text-[10px] font-medium rounded-md transition-all",
                          language === 'Kazakh' ? "bg-white shadow-sm text-primary" : "text-slate-500 hover:text-slate-700"
                        )}
                        onClick={() => setLanguage('Kazakh')}
                      >
                        Казах
                      </button>
                      <button 
                        className={cn(
                          "flex-1 py-1.5 text-[10px] font-medium rounded-md transition-all",
                          language === 'TraditionalMongolian' ? "bg-white shadow-sm text-primary" : "text-slate-500 hover:text-slate-700"
                        )}
                        onClick={() => setLanguage('TraditionalMongolian')}
                      >
                        Үндэсний бичиг
                      </button>
                      <button 
                        className={cn(
                          "flex-1 py-1.5 text-[10px] font-medium rounded-md transition-all",
                          language === 'English' ? "bg-white shadow-sm text-primary" : "text-slate-500 hover:text-slate-700"
                        )}
                        onClick={() => setLanguage('English')}
                      >
                        English
                      </button>
                      <button 
                        className={cn(
                          "flex-1 py-1.5 text-[10px] font-medium rounded-md transition-all",
                          language === 'Russian' ? "bg-white shadow-sm text-primary" : "text-slate-500 hover:text-slate-700"
                        )}
                        onClick={() => setLanguage('Russian')}
                      >
                        Русский
                      </button>
                    </div>
                  </div>
                  <div className="space-y-2">
                    <label className="text-sm font-medium flex items-center gap-2">
                      <User className="w-4 h-4 text-slate-400" />
                      Сурагчийн нэр
                    </label>
                    <input 
                      type="text" 
                      placeholder="Нэрээ оруулна уу"
                      className="w-full text-sm p-2 border rounded-md focus:ring-2 focus:ring-primary/20 focus:border-primary outline-none transition-all"
                      value={studentName}
                      onChange={(e) => setStudentName(e.target.value)}
                    />
                  </div>
                  <div className="space-y-2">
                    <label className="text-sm font-medium flex items-center gap-2">
                      <Users className="w-4 h-4 text-slate-400" />
                      Бүлэг
                    </label>
                    <input 
                      type="text" 
                      placeholder="А, Б, В..."
                      className="w-full text-sm p-2 border rounded-md focus:ring-2 focus:ring-primary/20 focus:border-primary outline-none transition-all uppercase"
                      value={studentGroup}
                      onChange={(e) => setStudentGroup(e.target.value.toUpperCase())}
                    />
                  </div>
                  <div className="space-y-2">
                    <label className="text-sm font-medium flex items-center gap-2">
                      <GraduationCap className="w-4 h-4 text-slate-400" />
                      Анги
                    </label>
                    <Select value={grade} onValueChange={setGrade}>
                      <SelectTrigger className="focus:ring-2 focus:ring-primary/20 text-sm h-9"><SelectValue /></SelectTrigger>
                      <SelectContent>
                        {Array.from({ length: 12 }, (_, i) => i + 1).map((g) => (
                          <SelectItem key={g} value={g.toString()}>{g}-р анги</SelectItem>
                        ))}
                      </SelectContent>
                    </Select>
                  </div>
                  <div className="space-y-2">
                    <label className="text-sm font-medium flex items-center gap-2">
                      <BookOpen className="w-4 h-4 text-slate-400" />
                      Хичээл
                    </label>
                    <Select 
                      value={subject} 
                      onValueChange={(val) => {
                        setSubject(val);
                        setShowCustomSubject(val === 'custom');
                        if (val === 'Казах хэл' || val === 'Казах уран зохиол') {
                          setLanguage('Kazakh');
                        } else if (val === 'Үндэсний бичиг' || val === 'Монгол хэл, үндэсний бичиг, уран зохиолын нэгдмэл агуулга') {
                          setLanguage('TraditionalMongolian');
                        } else if (val === 'Монгол хэл' || val === 'Унших' || val === 'Бичиг' || val === 'Уран зохиол') {
                          setLanguage('Mongolian');
                        }
                      }}
                    >
                      <SelectTrigger className="focus:ring-2 focus:ring-primary/20 text-sm h-9"><SelectValue /></SelectTrigger>
                      <SelectContent>
                        <SelectItem value="Монгол хэл, үндэсний бичиг, уран зохиолын нэгдмэл агуулга">Монгол хэл, үндэсний бичиг, уран зохиолын нэгдмэл агуулга</SelectItem>
                        <SelectItem value="Монгол хэл">Монгол хэл</SelectItem>
                        <SelectItem value="Унших">Унших</SelectItem>
                        <SelectItem value="Бичиг">Бичиг</SelectItem>
                        <SelectItem value="Уран зохиол">Уран зохиол</SelectItem>
                        <SelectItem value="Математик">Математик</SelectItem>
                        <SelectItem value="Англи хэл">Англи хэл</SelectItem>
                        <SelectItem value="Орос хэл">Орос хэл</SelectItem>
                        <SelectItem value="Бусад гадаад хэл">Бусад гадаад хэл</SelectItem>
                        <SelectItem value="Хүн ба орчин">Хүн ба орчин</SelectItem>
                        <SelectItem value="Хүн ба нийгэм">Хүн ба нийгэм</SelectItem>
                        <SelectItem value="Түүх">Түүх</SelectItem>
                        <SelectItem value="Газар зүй">Газар зүй</SelectItem>
                        <SelectItem value="Иргэний боловсрол">Иргэний боловсрол</SelectItem>
                        <SelectItem value="Нийгэм судлал">Нийгэм судлал</SelectItem>
                        <SelectItem value="Эдийн засаг">Эдийн засаг</SelectItem>
                        <SelectItem value="Биологи">Биологи</SelectItem>
                        <SelectItem value="Физик">Физик</SelectItem>
                        <SelectItem value="Хими">Хими</SelectItem>
                        <SelectItem value="Мэдээллийн технологи">Мэдээллийн технологи</SelectItem>
                        <SelectItem value="Дизайн технологи (А)">Дизайн технологи (А)</SelectItem>
                        <SelectItem value="Дизайн технологи (Б)">Дизайн технологи (Б)</SelectItem>
                        <SelectItem value="Дүрслэх урлаг">Дүрслэх урлаг</SelectItem>
                        <SelectItem value="Хөгжим">Хөгжим</SelectItem>
                        <SelectItem value="Биеийн тамир">Биеийн тамир</SelectItem>
                        <SelectItem value="Казах хэл">Казах хэл</SelectItem>
                        <SelectItem value="Казах уран зохиол">Казах уран зохиол</SelectItem>
                        <SelectItem value="custom">Бусад...</SelectItem>
                      </SelectContent>
                    </Select>
                  </div>
                </div>

                {showCustomSubject && (
                  <div className="space-y-2">
                    <label className="text-sm font-medium">Хичээлийн нэр</label>
                    <input 
                      type="text" 
                      placeholder="Хичээлийн нэрээ оруулна уу"
                      className="w-full text-sm p-2 border rounded-md"
                      value={customSubject}
                      onChange={(e) => setCustomSubject(e.target.value)}
                    />
                  </div>
                )}

                {studentName && (
                  <motion.div 
                    initial={{ opacity: 0, x: -10 }}
                    animate={{ opacity: 1, x: 0 }}
                    className="p-3 bg-green-50 text-green-700 rounded-lg flex items-center gap-2 text-sm font-medium"
                  >
                    <Sparkles className="w-4 h-4" />
                    Сайн уу, {studentName}! Өөрт тохирох тестийг сонгоод эхлээрэй.
                  </motion.div>
                )}

                <div className="space-y-4 pt-4 border-t">
                  <h3 className="font-bold flex items-center gap-2 text-slate-700">
                    <Play className="w-4 h-4 text-primary fill-primary" />
                    Боломжтой тестүүд
                  </h3>
                  <div className="grid grid-cols-1 gap-3">
                    {filteredTests.map((t: any) => (
                      <Button 
                        key={t.id} 
                        variant="outline" 
                        className="justify-start h-auto py-4 px-5 text-left border overflow-hidden transition-all duration-300 hover:border-primary hover:bg-primary/[0.02] group"
                        onClick={() => {
                          if (!studentName) {
                            alert("Эхлээд нэрээ оруулна уу.");
                            return;
                          }
                          setTestTopic(t.topic);
                          setLanguage(t.language || 'Mongolian');
                          setQuestions(t.questions);
                          setResponses([]);
                          setCurrentQuestionIndex(0);
                          setView('test');
                        }}
                      >
                        <div className="flex items-center justify-between w-full">
                          <div className="space-y-1">
                            <div className="font-bold text-slate-900 group-hover:text-primary transition-colors">{t.topic || t.subject || 'Ерөнхий тест'}</div>
                            <div className="flex items-center gap-3 text-[11px] text-slate-500">
                              <span className="flex items-center gap-1"><HelpCircle className="w-3 h-3" />{t.questions.length} асуулт</span>
                              <span className="flex items-center gap-1"><Calendar className="w-3 h-3" />{new Date(t.createdAt).toLocaleDateString()}</span>
                            </div>
                          </div>
                          <ArrowRight className="w-4 h-4 text-slate-300 group-hover:text-primary group-hover:translate-x-1 transition-all" />
                        </div>
                      </Button>
                    ))}
                    {filteredTests.length === 0 && (
                      <div className="p-10 text-center bg-white rounded-xl border-2 border-dashed border-slate-100">
                        <AlertCircle className="w-8 h-8 text-slate-200 mx-auto mb-2" />
                        <p className="text-slate-400 text-sm">Хичээл болон ангид нийтлэгдсэн тест одоогоор алга.</p>
                      </div>
                    )}
                  </div>
                </div>
              </CardContent>
            </Card>
          </div>

          {/* Sidebar Area: My History */}
          <div className="lg:col-span-4 space-y-4">
            <Card className="shadow-sm border-slate-200 flex flex-col h-full max-h-[800px]">
              <CardHeader className="bg-slate-50/50 border-b py-4">
                <CardTitle className="text-lg flex items-center gap-2">
                  <History className="w-5 h-5 text-slate-400" />
                  Миний түүх
                </CardTitle>
                <CardDescription className="text-xs">Өмнө өгсөн тестийн үр дүнгүүд</CardDescription>
              </CardHeader>
              <CardContent className="p-0 flex-1 overflow-hidden">
                <ScrollArea className="h-full">
                  <div className="p-4 space-y-3">
                    {testHistory.length > 0 ? (
                      [...testHistory].reverse().map((item: any) => (
                        <Card key={item.id} className="shadow-none border border-slate-100 hover:border-primary/20 transition-all group overflow-hidden">
                          <div className="p-3 space-y-2">
                            <div className="flex items-center justify-between">
                               <div className="text-[10px] text-slate-400 font-medium px-1.5 py-0.5 bg-slate-50 rounded border border-slate-100">
                                 {new Date(item.date).toLocaleDateString()}
                               </div>
                               <div className="text-lg font-bold text-primary">{item.score}%</div>
                            </div>
                            <div className="font-bold text-sm text-slate-800 line-clamp-1">{item.topic || item.subject}</div>
                            <div className="text-[10px] text-slate-500 line-clamp-1">{item.subject} | {item.grade} анги</div>
                            <div className="flex items-center justify-between pt-1 gap-2">
                              <Button 
                                variant="ghost" 
                                size="sm" 
                                className="h-7 px-2 text-[10px] text-slate-400 hover:text-red-500 hover:bg-red-50" 
                                onClick={() => deleteTestResult(item.id)}
                              >
                                <Trash2 className="w-3 h-3 mr-1" />
                                Устгах
                              </Button>
                              <Button 
                                variant="outline" 
                                size="sm" 
                                className="h-7 px-3 text-[10px] font-bold border-primary/20 text-primary hover:bg-primary hover:text-white transition-colors"
                                onClick={() => {
                                  setStudentName(item.studentName);
                                  setStudentGroup(item.studentGroup || '');
                                  setSubject(item.subject);
                                  setGrade(item.grade);
                                  setTestTopic(item.topic);
                                  setQuestions(item.questions);
                                  setResponses(item.responses);
                                  setAnalysis(item.analysis);
                                  setLessonPlan(null);
                                  setIsTeacherReport(false);
                                  setView('report');
                                }}
                              >
                                Тайлан
                              </Button>
                            </div>
                          </div>
                        </Card>
                      ))
                    ) : (
                      <div className="py-16 text-center">
                        <Trophy className="w-10 h-10 text-slate-100 mx-auto mb-3" />
                        <p className="text-slate-400 text-xs px-6">Хараахан тест өгөөгүй байна. Тест өгөөд энд үр дүнгээ хараарай.</p>
                      </div>
                    )}
                  </div>
                </ScrollArea>
              </CardContent>
            </Card>
          </div>
        </div>
      </div>
    </div>
  );
};

const AppHeader = ({ view, setView }: { view: string, setView: (v: string) => void }) => {
  if (view === 'landing' || view === 'test') return null;
  
  return (
    <header className="sticky top-0 z-50 w-full border-b bg-white/80 backdrop-blur-md">
      <div className="max-w-7xl mx-auto flex h-16 items-center justify-between px-4 md:px-8">
        <div 
          className="flex items-center gap-2 cursor-pointer group" 
          onClick={() => setView('landing')}
        >
          <div className="bg-primary/10 p-1.5 rounded-lg group-hover:bg-primary/20 transition-colors">
            <Brain className="w-6 h-6 text-primary" />
          </div>
          <span className="text-xl font-bold tracking-tight text-slate-900">BloomEdu</span>
          <Badge variant="outline" className="text-[10px] py-0 px-1.5 h-4 ml-2 border-slate-200 text-slate-400">v2.1 Stable</Badge>
        </div>
        <nav className="hidden md:flex items-center gap-6">
          <Button variant="ghost" size="sm" onClick={() => setView('dashboard')}>Дашборд</Button>
          <Button variant="ghost" size="sm" onClick={() => setView('creator')}>Тест бүтээх</Button>
          <Button variant="ghost" size="sm" onClick={() => setView('teacher-corner')}>Багшийн булан</Button>
        </nav>
        <div className="flex items-center gap-2">
          <AppShareButton variant="ghost" className="h-9" />
          <Button 
            variant="outline" 
            size="sm" 
            className="h-9 rounded-full"
            onClick={() => setView('landing')}
          >
            Гарах
          </Button>
        </div>
      </div>
    </header>
  );
};

const AppFooter = ({ view }: { view: string }) => {
  if (view === 'test') return null;
  
  return (
    <footer className="w-full py-12 border-t bg-white mt-auto">
      <div className="max-w-7xl mx-auto px-4 md:px-8">
        <div className="grid grid-cols-1 md:grid-cols-4 gap-12">
          <div className="col-span-1 md:col-span-2 space-y-4">
            <div className="flex items-center gap-2">
              <Brain className="w-6 h-6 text-primary" />
              <span className="text-xl font-bold">BloomEdu</span>
            </div>
            <p className="text-sm text-slate-500 max-w-sm leading-relaxed">
              BloomEdu бол Монгол Улсын ерөнхий боловсролын сургуулийн багш нарт зориулсан 
              AI-д суурилсан үнэлгээ, төлөвлөлтийн нэгдсэн систем юм. Бид Bloom-ын таксономийн 
              дагуу сурагчдын сэтгэлгээний түвшинг тодорхойлоход тусалдаг.
            </p>
            <div className="flex items-center gap-4 pt-2">
               <div className="bg-blue-50 text-blue-700 text-[10px] px-3 py-1 rounded-full border border-blue-100 font-bold uppercase tracking-wider">
                 medle.mn стандарт
               </div>
               <div className="bg-green-50 text-green-700 text-[10px] px-3 py-1 rounded-full border border-green-100 font-bold uppercase tracking-wider">
                 verified system
               </div>
            </div>
          </div>
          
          <div>
            <h4 className="font-bold text-slate-900 mb-4">Цэс</h4>
            <ul className="space-y-2 text-sm text-slate-500">
              <li><Button variant="link" className="p-0 h-auto text-slate-500 hover:text-primary" onClick={() => window.open('https://medle.mn')}>medle.mn</Button></li>
              <li><Button variant="link" className="p-0 h-auto text-slate-500 hover:text-primary" onClick={() => window.open('https://moe.gov.mn')}>БШУЯ</Button></li>
            </ul>
          </div>
          
          <div>
            <h4 className="font-bold text-slate-900 mb-4">Холбоо барих</h4>
            <ul className="space-y-2 text-sm text-slate-500">
              <li className="flex items-center gap-2">
                <Globe className="w-4 h-4" />
                <span>www.medle.mn</span>
              </li>
              <li className="flex items-center gap-2">
                <HelpCircle className="w-4 h-4" />
                <span>Тусламж & Заавар</span>
              </li>
            </ul>
          </div>
        </div>
        
        <div className="mt-12 pt-8 border-t flex flex-col md:flex-row items-center justify-between gap-4">
          <p className="text-xs text-slate-400">
            © 2026 BloomEdu AI Platform. Бүх эрх хуулиар хамгаалагдсан. | Гэгээрэл Систем
          </p>
          <div className="flex items-center gap-6 text-xs text-slate-400">
            <a href="#" className="hover:text-slate-600">Нууцлалын бодлого</a>
            <a href="#" className="hover:text-slate-600">Үйлчилгээний нөхцөл</a>
          </div>
        </div>
      </div>
    </footer>
  );
};

/**
 * Custom hook to handle state persistence in localStorage to reduce boilerplate
 */
function usePersistedState<T>(key: string, defaultValue: T, isBoolean = false): [T, React.Dispatch<React.SetStateAction<T>>] {
  const [state, setState] = useState<T>(() => {
    const stored = localStorage.getItem(key);
    if (stored === null) return defaultValue;
    if (isBoolean) return (stored === 'true') as unknown as T;
    return stored as unknown as T;
  });

  useEffect(() => {
    localStorage.setItem(key, String(state));
  }, [key, state]);

  return [state, setState];
}

export default function App() {
  const [view, setView] = useState<'landing' | 'test' | 'report' | 'dashboard' | 'creator' | 'teacher-corner' | 'student-section' | 'instructions'>('landing');
  const [grade, setGrade] = usePersistedState('appGrade', '1');
  const [subject, setSubject] = usePersistedState('appSubject', 'Математик');
  const [language, setLanguage] = usePersistedState<Language>('appLanguage', 'Mongolian');
  const [customSubject, setCustomSubject] = usePersistedState('appCustomSubject', '');
  const [showCustomSubject, setShowCustomSubject] = usePersistedState('appShowCustomSubject', false, true);
  const [studentName, setStudentName] = usePersistedState('appStudentName', '');
  const [studentGroup, setStudentGroup] = usePersistedState('appStudentGroup', '');

  const [questions, setQuestions] = useState<Question[]>([]);
  const [createdQuestions, setCreatedQuestions] = useState<Question[]>([]);
  const [currentQuestionIndex, setCurrentQuestionIndex] = useState(0);
  const [responses, setResponses] = useState<StudentResponse[]>([]);
  const [isGenerating, setIsGenerating] = useState(false);
  const [analysis, setAnalysis] = useState<PedagogicalAnalysis | null>(null);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [isTeacherReport, setIsTeacherReport] = useState(false);
  const [lessonTopic, setLessonTopic] = useState('');
  const [lessonPlan, setLessonPlan] = useState<LessonPlan | null>(null);
  const [isGeneratingLesson, setIsGeneratingLesson] = useState(false);
  const [questionCount, setQuestionCount] = useState(12);
  const [testTopic, setTestTopic] = useState('');
  const [publishedTests, setPublishedTests] = useState<PublishedTest[]>([]);
  const [testHistory, setTestHistory] = useState<any[]>([]);

  useEffect(() => {
    // Real-time listener for published tests
    const q = query(collection(db, 'publishedTests'), orderBy('createdAt', 'desc'));
    const unsubscribe = onSnapshot(q, (snapshot) => {
      const tests = snapshot.docs.map(doc => doc.data() as PublishedTest);
      setPublishedTests(tests);
    }, (error) => {
      console.error("Firestore listener error (publishedTests):", error);
    });
    return () => unsubscribe();
  }, []);

  useEffect(() => {
    // Real-time listener for test history
    const q = query(collection(db, 'testHistory'), orderBy('date', 'desc'));
    const unsubscribe = onSnapshot(q, (snapshot) => {
      const history = snapshot.docs.map(doc => doc.data());
      setTestHistory(history);
    }, (error) => {
      console.error("Firestore listener error (testHistory):", error);
    });
    return () => unsubscribe();
  }, []);

  // Migration: ensure all items have IDs
  useEffect(() => {
    let changed = false;
    const migratedHistory = testHistory.map(h => {
      if (!h.id) {
        changed = true;
        return { ...h, id: Math.random().toString(36).substr(2, 9) };
      }
      return h;
    });

    const migratedTests = publishedTests.map(t => {
      if (!t.id) {
        changed = true;
        return { ...t, id: Math.random().toString(36).substr(2, 9) };
      }
      return t;
    });

    if (changed) {
      setTestHistory(migratedHistory);
      setPublishedTests(migratedTests);
    }
  }, []);
  const [isDriveConnected, setIsDriveConnected] = useState(false);
  const [isUploadingToDrive, setIsUploadingToDrive] = useState(false);

  useEffect(() => {
    checkDriveStatus();
    
    const handleMessage = (event: MessageEvent) => {
      if (event.data?.type === 'OAUTH_AUTH_SUCCESS') {
        setIsDriveConnected(true);
      }
    };
    window.addEventListener('message', handleMessage);
    return () => window.removeEventListener('message', handleMessage);
  }, []);

  const checkDriveStatus = async () => {
    try {
      const res = await fetch('/api/auth/status');
      if (!res.ok) {
        throw new Error(`HTTP error! status: ${res.status}`);
      }
      const data = await res.json();
      setIsDriveConnected(!!data.connected);
    } catch (e) {
      // Log error but don't crash or show annoying alerts for background check
      console.warn('Drive status check skipped or failed:', e);
      setIsDriveConnected(false);
    }
  };

  const connectDrive = () => {
    // Open a blank window first to avoid popup blockers
    const authWindow = window.open('about:blank', 'google_auth', 'width=600,height=700');
    
    if (!authWindow) {
      alert('Поп-ап цонх хаагдсан байна. Та хөтчийнхөө тохиргооноос поп-ап цонхыг зөвшөөрнө үү.');
      return;
    }

    // Then fetch the URL and set it
    fetch('/api/auth/google/url')
      .then(async (res) => {
        const data = await res.json();
        if (!res.ok) {
          authWindow.close();
          alert(data.error || 'Холболтын URL авахад алдаа гарлаа.');
          return;
        }
        authWindow.location.href = data.url;
      })
      .catch((e) => {
        console.error('Error connecting to drive', e);
        authWindow.close();
        alert('Сервертэй холбогдоход алдаа гарлаа.');
      });
  };

  const disconnectDrive = async () => {
    if (!window.confirm("Google Drive холболтыг салгахдаа итгэлтэй байна уу?")) return;
    try {
      const res = await fetch('/api/auth/logout');
      if (res.ok) {
        setIsDriveConnected(false);
        alert('Холболтыг амжилттай салгалаа.');
      }
    } catch (e) {
      console.error('Error disconnecting drive', e);
    }
  };

  const uploadToDrive = async (fileName: string, content: string, mimeType: string = 'text/plain') => {
    setIsUploadingToDrive(true);
    try {
      const res = await fetch('/api/drive/upload', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ fileName, content, mimeType })
      });
      const data = await res.json();
      if (data.success) {
        alert('Google Drive-д амжилттай хадгалагдлаа!');
      } else {
        alert('Google Drive-д хадгалахад алдаа гарлаа.');
      }
    } catch (e) {
      console.error('Error uploading to drive', e);
      alert('Google Drive-д хадгалахад алдаа гарлаа.');
    } finally {
      setIsUploadingToDrive(false);
    }
  };

  const deleteTestResult = async (id: string) => {
    if (!id) {
      alert("Уучлаарай, энэ үр дүнд ID байхгүй тул устгах боломжгүй байна.");
      return;
    }
    if (window.confirm("Энэ үр дүнг бүрмөсөн устгахдаа итгэлтэй байна уу?")) {
      try {
        await deleteDoc(doc(db, 'testHistory', id));
      } catch (error) {
        handleFirestoreError(error, OperationType.DELETE, `testHistory/${id}`);
      }
    }
  };

  // Mock data for dashboard
  const [classData] = useState([
    { name: 'Бат', score: 85, level: 'Дээд' },
    { name: 'Сараа', score: 72, level: 'Дунд' },
    { name: 'Болд', score: 94, level: 'Дээд' },
    { name: 'Туяа', score: 58, level: 'Доод' },
    { name: 'Ганбаа', score: 65, level: 'Дунд' },
  ]);

  const startTest = async () => {
    if (!studentName) return;
    setIsGenerating(true);
    try {
      const finalSubject = showCustomSubject ? customSubject : subject;
      
      // Check if there's a published test matching the criteria
      const existingTest = publishedTests.find(t => 
        t.grade === grade && 
        t.subject === finalSubject && 
        t.language === language &&
        (t.topic.toLowerCase() === testTopic.toLowerCase() || !testTopic)
      );

      if (existingTest) {
        setQuestions(existingTest.questions);
        setView('test');
      } else {
        alert("Уучлаарай, энэ хичээл болон ангид тохирох нийтлэгдсэн тест одоогоор байхгүй байна.");
      }
    } catch (error) {
      console.error("Error starting test:", error);
    } finally {
      setIsGenerating(false);
    }
  };

  const publishTest = async () => {
    if (createdQuestions.length === 0) return;
    const finalSubject = showCustomSubject ? customSubject : subject;
    const testId = Math.random().toString(36).substr(2, 9);
    const newTest: PublishedTest = {
      id: testId,
      grade,
      subject: finalSubject,
      topic: testTopic,
      language,
      questions: [...createdQuestions],
      createdAt: new Date().toISOString()
    };
    
    try {
      await setDoc(doc(db, 'publishedTests', testId), newTest);
      alert("Тест амжилттай нийтлэгдлээ! Одоо сурагчид энэ тестийг өгөх боломжтой.");
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, `publishedTests/${testId}`);
      alert("Тест нийтлэхэд алдаа гарлаа. Та дахин оролдоно уу.");
    }
  };

  const handleCreateQuestions = async () => {
    setIsGenerating(true);
    try {
      const finalSubject = showCustomSubject ? customSubject : subject;
      const qs = await generateQuestions(finalSubject, grade, questionCount, testTopic, language);
      setCreatedQuestions(qs);
    } catch (error: any) {
      console.error("Error creating questions:", error);
      const errorMessage = error?.message || String(error);
      if (errorMessage.includes('quota') || errorMessage.includes('429') || errorMessage.includes('limit')) {
        alert("Олон багш зэрэг ашиглаж байгаа тул AI ачаалалтай байна. Сүлжээний хүлээлт үүслээ. Та 30-60 секунд хүлээгээд дахин оролдоно уу. Эсвэл өөрийн файлаар асуултаа оруулж болно.");
      } else if (errorMessage.includes('503') || errorMessage.includes('overloaded') || errorMessage.includes('busy')) {
        alert("Сервер ачаалалтай байна. AI ажиллах боломжгүй байна. Та хэдхэн минутын дараа дахин оролдоно уу.");
      } else if (errorMessage.includes('API_KEY_INVALID') || errorMessage.includes('API key not found')) {
        alert("AI түлхүүр (API Key) тохируулагдаагүй эсвэл буруу байна. Админтай холбогдоно уу.");
      } else {
        alert(`Алдаа гарлаа: ${errorMessage.substring(0, 150)}. Та интернэт холболтоо шалгаад дахин оролдоно уу.`);
      }
    } finally {
      setIsGenerating(false);
    }
  };

  const addManualQuestion = () => {
    const newQ: Question = {
      id: Math.random().toString(36).substr(2, 9),
      text: 'Шинэ асуулт',
      options: ['Хувилбар А', 'Хувилбар Б', 'Хувилбар В', 'Хувилбар Г'],
      correctAnswer: 0,
      bloomLevel: 'Remember',
      subject: showCustomSubject ? customSubject : subject,
      explanation: 'Тайлбар'
    };
    setCreatedQuestions([...createdQuestions, newQ]);
  };

  const updateQuestion = (id: string, updates: Partial<Question>) => {
    setCreatedQuestions(createdQuestions.map(q => q.id === id ? { ...q, ...updates } : q));
  };

  const deleteQuestion = (id: string) => {
    setCreatedQuestions(createdQuestions.filter(q => q.id !== id));
  };

  const downloadCreatedQuestionsAsWord = () => {
    if (createdQuestions.length === 0) return;

    const doc = new Document({
      sections: [{
        properties: {},
        children: [
          new Paragraph({
            text: `${testTopic || subject} - ТЕСТ`,
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
            spacing: { after: 400 },
          }),
          new Paragraph({
            text: `Анги: ${grade}`,
            spacing: { after: 200 },
          }),
          new Paragraph({
            text: `Хичээл: ${showCustomSubject ? customSubject : subject}`,
            spacing: { after: 400 },
          }),
          ...createdQuestions.flatMap((q, idx) => [
            new Paragraph({
              children: [
                new TextRun({ text: `${idx + 1}. `, bold: true }),
                new TextRun({ text: q.text }),
              ],
              spacing: { before: 200, after: 100 },
            }),
            ...q.options.map((opt, oIdx) => 
              new Paragraph({
                text: `${String.fromCharCode(65 + oIdx)}) ${opt}`,
                indent: { left: 720 },
                spacing: { after: 100 },
              })
            ),
            new Paragraph({
              children: [
                new TextRun({ text: `Зөв хариулт: `, bold: true }),
                new TextRun({ text: String.fromCharCode(65 + q.correctAnswer) }),
              ],
              spacing: { before: 100, after: 300 },
            }),
          ]),
        ],
      }],
    });

    Packer.toBlob(doc).then((blob) => {
      saveAs(blob, `${testTopic || subject}_Test.docx`);
    });
  };

  const downloadCreatedQuestionsAsExcel = () => {
    if (createdQuestions.length === 0) return;

    const data = createdQuestions.map((q, idx) => ({
      '№': idx + 1,
      'Асуулт': q.text,
      'Хувилбар А': q.options[0] || '',
      'Хувилбар Б': q.options[1] || '',
      'Хувилбар В': q.options[2] || '',
      'Хувилбар Г': q.options[3] || '',
      'Зөв хариулт (0-3)': q.correctAnswer,
      'Bloom түвшин': q.bloomLevel,
      'Тайлбар': q.explanation || ''
    }));

    const worksheet = XLSX.utils.json_to_sheet(data);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Questions");
    XLSX.writeFile(workbook, `${testTopic || subject}_Test.xlsx`);
  };

  const downloadCreatedQuestionsAsPDF = () => {
    if (createdQuestions.length === 0) return;

    const doc = new jsPDF();
    const title = `${testTopic || subject} - ТЕСТ`;
    
    doc.setFontSize(16);
    doc.text(title, 105, 15, { align: 'center' });
    
    doc.setFontSize(12);
    doc.text(`Анги: ${grade}`, 20, 25);
    doc.text(`Хичээл: ${showCustomSubject ? customSubject : subject}`, 20, 32);

    let yPos = 45;
    createdQuestions.forEach((q, idx) => {
      if (yPos > 270) {
        doc.addPage();
        yPos = 20;
      }

      doc.setFont("helvetica", "bold");
      const splitText = doc.splitTextToSize(`${idx + 1}. ${q.text}`, 170);
      doc.text(splitText, 20, yPos);
      yPos += (splitText.length * 7);

      doc.setFont("helvetica", "normal");
      q.options.forEach((opt, oIdx) => {
        const optText = `${String.fromCharCode(65 + oIdx)}) ${opt}`;
        const splitOpt = doc.splitTextToSize(optText, 160);
        doc.text(splitOpt, 25, yPos);
        yPos += (splitOpt.length * 6);
      });

      doc.setFont("helvetica", "italic");
      doc.text(`Зөв хариулт: ${String.fromCharCode(65 + q.correctAnswer)}`, 25, yPos);
      yPos += 12;
    });

    doc.save(`${testTopic || subject}_Test.pdf`);
  };

  const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setIsGenerating(true);
    try {
      const fileName = file.name.toLowerCase();
      let textContent = "";

      if (fileName.endsWith('.json')) {
        const reader = new FileReader();
        const content = await new Promise<string>((resolve) => {
          reader.onload = (e) => resolve(e.target?.result as string);
          reader.readAsText(file);
        });
        const importedQuestions = JSON.parse(content);
        
        if (Array.isArray(importedQuestions)) {
          const validatedQuestions = importedQuestions.map((q: any) => ({
            id: q.id || Math.random().toString(36).substr(2, 9),
            text: q.text || 'Асуулт байхгүй',
            options: Array.isArray(q.options) ? q.options : ['А', 'Б', 'В', 'Г'],
            correctAnswer: typeof q.correctAnswer === 'number' ? q.correctAnswer : 0,
            bloomLevel: q.bloomLevel || 'Remember',
            subject: q.subject || (showCustomSubject ? customSubject : subject),
            explanation: q.explanation || ''
          }));
          setCreatedQuestions([...createdQuestions, ...validatedQuestions]);
          alert(`${validatedQuestions.length} асуулт амжилттай нэмэгдлээ.`);
        } else {
          alert("Файлын формат буруу байна. JSON массив байх ёстой.");
        }
        setIsGenerating(false);
        return;
      } else if (fileName.endsWith('.docx')) {
        const arrayBuffer = await file.arrayBuffer();
        const result = await mammoth.extractRawText({ arrayBuffer });
        textContent = result.value;
      } else if (fileName.endsWith('.xlsx') || fileName.endsWith('.xls')) {
        const arrayBuffer = await file.arrayBuffer();
        const workbook = XLSX.read(arrayBuffer);
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        textContent = XLSX.utils.sheet_to_txt(worksheet);
      } else if (fileName.endsWith('.pdf')) {
        const arrayBuffer = await file.arrayBuffer();
        const loadingTask = pdfjs.getDocument({ data: arrayBuffer });
        const pdf = await loadingTask.promise;
        let fullText = "";
        for (let i = 1; i <= pdf.numPages; i++) {
          const page = await pdf.getPage(i);
          const textContentObj = await page.getTextContent();
          const pageText = textContentObj.items.map((item: any) => item.str).join(" ");
          fullText += pageText + "\n";
        }
        textContent = fullText;
      } else {
        alert("Дэмжигдээгүй файлын формат. Зөвхөн .json, .docx, .xlsx, .pdf файлууд дэмжигдэнэ.");
        setIsGenerating(false);
        return;
      }

      if (textContent) {
        const finalSubject = showCustomSubject ? customSubject : subject;
        const aiQuestions = await parseQuestionsFromText(textContent, finalSubject, grade, language);
        setCreatedQuestions([...createdQuestions, ...aiQuestions]);
        alert(`${aiQuestions.length} асуултыг AI ашиглан файлаас амжилттай татаж авлаа.`);
      }
    } catch (error: any) {
      console.error("Error parsing file:", error);
      const errorMessage = error.message || "";
      if (errorMessage.includes('quota') || errorMessage.includes('429')) {
        alert("AI-ийн хэрэглээний хязгаар (квот) хэтэрсэн байна. Түр хүлээгээд дахин оролдоно уу.");
      } else {
        alert("Файлыг уншихад алдаа гарлаа. Файл гэмтсэн эсвэл формат нь буруу байж магадгүй.");
      }
    } finally {
      setIsGenerating(false);
      event.target.value = '';
    }
  };

  const handleGenerateLessonPlan = async () => {
    if (!lessonTopic) return;
    setIsGeneratingLesson(true);
    try {
      const plan = await generateLessonPlan(subject, grade, lessonTopic, language);
      setLessonPlan(plan);
    } catch (error: any) {
      console.error("Error generating lesson plan:", error);
      const errorMessage = error.message || "";
      if (errorMessage.includes('quota') || errorMessage.includes('429')) {
        alert("AI-ийн хэрэглээний хязгаар (квот) хэтэрсэн байна. Түр хүлээгээд дахин оролдоно уу.");
      } else {
        alert("Хичээлийн төлөвлөгөө үүсгэхэд алдаа гарлаа.");
      }
    } finally {
      setIsGeneratingLesson(false);
    }
  };

  const downloadLessonPlan = async (format: 'txt' | 'docx' | 'pdf' | 'xlsx' | 'pptx') => {
    if (!lessonPlan) return;

    const fileName = `LessonPlan_${lessonPlan.title.replace(/\s+/g, '_')}`;

    if (format === 'txt') {
      const content = `
ХИЧЭЭЛИЙН ТӨЛӨВЛӨГӨӨ: ${lessonPlan.title}
-------------------------------------------
Анги: ${grade}-р анги
Хичээл: ${subject}
Сэдэв: ${lessonTopic}

СУРАЛЦАХУЙН ЗОРИЛТУУД:
${lessonPlan.objectives.map((obj, i) => `${i + 1}. ${obj}`).join('\n')}

ХИЧЭЭЛИЙН ҮЙЛ АЖИЛЛАГАА (BLOOM ТҮВШНЭЭР):
${lessonPlan.activities.map(act => `
[${BLOOM_LABELS[act.bloomLevel as BloomLevel]}] (${act.duration})
${act.description}`).join('\n')}

ҮНЭЛГЭЭ:
${lessonPlan.assessment}

ХЭРЭГЛЭГДЭХҮҮН:
${lessonPlan.resources.map(res => `- ${res}`).join('\n')}
      `.trim();

      const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
      saveAs(blob, `${fileName}.txt`);
    } 
    else if (format === 'docx') {
      const doc = new Document({
        sections: [{
          properties: {},
          children: [
            new Paragraph({ text: "ХИЧЭЭЛИЙН ТӨЛӨВЛӨГӨӨ", heading: HeadingLevel.HEADING_1, alignment: AlignmentType.CENTER }),
            new Paragraph({ text: lessonPlan.title, heading: HeadingLevel.HEADING_2, alignment: AlignmentType.CENTER }),
            new Paragraph({ children: [new TextRun({ text: `Анги: ${grade}-р анги`, bold: true })] }),
            new Paragraph({ children: [new TextRun({ text: `Хичээл: ${subject}`, bold: true })] }),
            new Paragraph({ children: [new TextRun({ text: `Сэдэв: ${lessonTopic}`, bold: true })] }),
            
            new Paragraph({ text: "СУРАЛЦАХУЙН ЗОРИЛТУУД", heading: HeadingLevel.HEADING_3, spacing: { before: 400 } }),
            ...lessonPlan.objectives.map(obj => new Paragraph({ text: `• ${obj}`, bullet: { level: 0 } })),

            new Paragraph({ text: "ХИЧЭЭЛИЙН ҮЙЛ АЖИЛЛАГАА", heading: HeadingLevel.HEADING_3, spacing: { before: 400 } }),
            ...lessonPlan.activities.flatMap(act => [
              new Paragraph({ children: [new TextRun({ text: `[${BLOOM_LABELS[act.bloomLevel as BloomLevel]}] (${act.duration})`, bold: true, color: "2563eb" })], spacing: { before: 200 } }),
              new Paragraph({ text: act.description })
            ]),

            new Paragraph({ text: "ҮНЭЛГЭЭ", heading: HeadingLevel.HEADING_3, spacing: { before: 400 } }),
            new Paragraph({ text: lessonPlan.assessment }),

            new Paragraph({ text: "ХЭРЭГЛЭГДЭХҮҮН", heading: HeadingLevel.HEADING_3, spacing: { before: 400 } }),
            ...lessonPlan.resources.map(res => new Paragraph({ text: `• ${res}`, bullet: { level: 0 } })),
          ],
        }],
      });

      const blob = await Packer.toBlob(doc);
      saveAs(blob, `${fileName}.docx`);
    }
    else if (format === 'pdf') {
      const doc = new jsPDF();
      
      // Note: Standard fonts in jsPDF don't support Cyrillic well. 
      // In a real app, we'd embed a font. For this demo, we'll use autoTable which handles some basics better 
      // or just accept that it might need a font for full Mongolian support.
      
      doc.setFontSize(18);
      doc.text("ХИЧЭЭЛИЙН ТӨЛӨВЛӨГӨӨ", 105, 20, { align: 'center' });
      doc.setFontSize(14);
      doc.text(lessonPlan.title, 105, 30, { align: 'center' });
      
      doc.setFontSize(10);
      doc.text(`Анги: ${grade}-р анги`, 20, 45);
      doc.text(`Хичээл: ${subject}`, 20, 52);
      doc.text(`Сэдэв: ${lessonTopic}`, 20, 59);

      autoTable(doc, {
        startY: 70,
        head: [['Хэсэг', 'Агуулга']],
        body: [
          ['Зорилтууд', lessonPlan.objectives.join('\n')],
          ['Үнэлгээ', lessonPlan.assessment],
          ['Хэрэглэгдэхүүн', lessonPlan.resources.join('\n')]
        ],
        styles: { font: 'helvetica', fontSize: 10 }, // Helvetica might fail Cyrillic, but it's the default
      });

      const finalY = (doc as any).lastAutoTable.finalY || 150;

      autoTable(doc, {
        startY: finalY + 10,
        head: [['Түвшин', 'Хугацаа', 'Үйл ажиллагаа']],
        body: lessonPlan.activities.map(act => [
          BLOOM_LABELS[act.bloomLevel as BloomLevel],
          act.duration,
          act.description
        ]),
      });

      doc.save(`${fileName}.pdf`);
    }
    else if (format === 'xlsx') {
      const wb = XLSX.utils.book_new();
      
      // Overview Sheet
      const overviewData = [
        ["ХИЧЭЭЛИЙН ТӨЛӨВЛӨГӨӨ", lessonPlan.title],
        ["Анги", `${grade}-р анги`],
        ["Хичээл", subject],
        ["Сэдэв", lessonTopic],
        [],
        ["СУРАЛЦАХУЙН ЗОРИЛТУУД"],
        ...lessonPlan.objectives.map(obj => [obj]),
        [],
        ["ҮНЭЛГЭЭ", lessonPlan.assessment],
        [],
        ["ХЭРЭГЛЭГДЭХҮҮН"],
        ...lessonPlan.resources.map(res => [res])
      ];
      const wsOverview = XLSX.utils.aoa_to_sheet(overviewData);
      XLSX.utils.book_append_sheet(wb, wsOverview, "Ерөнхий");

      // Activities Sheet
      const activitiesData = [
        ["Түвшин", "Хугацаа", "Тайлбар"],
        ...lessonPlan.activities.map(act => [
          BLOOM_LABELS[act.bloomLevel as BloomLevel],
          act.duration,
          act.description
        ])
      ];
      const wsActivities = XLSX.utils.aoa_to_sheet(activitiesData);
      XLSX.utils.book_append_sheet(wb, wsActivities, "Үйл ажиллагаа");

      XLSX.writeFile(wb, `${fileName}.xlsx`);
    }
    else if (format === 'pptx') {
      const pres = new pptxgen();
      
      // Title Slide
      let slide = pres.addSlide();
      slide.addText("ХИЧЭЭЛИЙН ТӨЛӨВЛӨГӨӨ", { x: 1, y: 1, w: 8, h: 1, align: 'center', fontSize: 32, bold: true });
      slide.addText(lessonPlan.title, { x: 1, y: 2, w: 8, h: 1, align: 'center', fontSize: 24 });
      slide.addText(`${grade}-р анги | ${subject}\nСэдэв: ${lessonTopic}`, { x: 1, y: 4, w: 8, h: 1, align: 'center', fontSize: 18 });

      // Objectives Slide
      slide = pres.addSlide();
      slide.addText("Суралцахуйн зорилтууд", { x: 0.5, y: 0.5, w: 9, h: 0.5, fontSize: 24, bold: true });
      slide.addText(lessonPlan.objectives.map(o => `• ${o}`).join('\n'), { x: 0.5, y: 1.2, w: 9, h: 4, fontSize: 16 });

      // Activities Slides
      lessonPlan.activities.forEach((act, idx) => {
        slide = pres.addSlide();
        slide.addText(`Үйл ажиллагаа ${idx + 1}: ${BLOOM_LABELS[act.bloomLevel as BloomLevel]}`, { x: 0.5, y: 0.5, w: 9, h: 0.5, fontSize: 24, bold: true, color: '2563eb' });
        slide.addText(`Хугацаа: ${act.duration}`, { x: 0.5, y: 1.1, w: 9, h: 0.4, fontSize: 14, italic: true });
        slide.addText(act.description, { x: 0.5, y: 1.7, w: 9, h: 3.5, fontSize: 16 });
      });

      // Final Slide
      slide = pres.addSlide();
      slide.addText("Үнэлгээ ба Хэрэглэгдэхүүн", { x: 0.5, y: 0.5, w: 9, h: 0.5, fontSize: 24, bold: true });
      slide.addText("Үнэлгээ:", { x: 0.5, y: 1.2, w: 4, h: 0.4, fontSize: 18, bold: true });
      slide.addText(lessonPlan.assessment, { x: 0.5, y: 1.7, w: 4, h: 3, fontSize: 14 });
      slide.addText("Хэрэглэгдэхүүн:", { x: 5, y: 1.2, w: 4, h: 0.4, fontSize: 18, bold: true });
      slide.addText(lessonPlan.resources.map(r => `• ${r}`).join('\n'), { x: 5, y: 1.7, w: 4, h: 3, fontSize: 14 });

      pres.writeFile({ fileName: `${fileName}.pptx` });
    }
  };

  const handleAnswer = (optionIndex: number) => {
    const question = questions[currentQuestionIndex];
    const isCorrect = optionIndex === question.correctAnswer;
    
    const newResponses = [...responses, {
      questionId: question.id,
      selectedOption: optionIndex,
      isCorrect
    }];
    setResponses(newResponses);

    if (currentQuestionIndex < questions.length - 1) {
      setCurrentQuestionIndex(currentQuestionIndex + 1);
    } else {
      finishTest(newResponses);
    }
  };

  const finishTest = async (finalResponses: StudentResponse[]) => {
    setIsAnalyzing(true);
    setIsTeacherReport(false);
    setView('report');
    
    const performanceByLevel = BLOOM_LEVELS.map(level => {
      const levelQuestions = questions.filter(q => q.bloomLevel === level);
      const levelResponses = finalResponses.filter(r => 
        levelQuestions.some(q => q.id === r.questionId)
      );
      const correct = levelResponses.filter(r => r.isCorrect).length;
      return {
        level,
        total: levelQuestions.length,
        correct,
        percentage: levelQuestions.length > 0 ? (correct / levelQuestions.length) * 100 : 0
      };
    });

    const detailedPerformance = finalResponses.map(r => {
      const q = questions.find(question => question.id === r.questionId);
      return {
        question: q?.text,
        bloomLevel: q?.bloomLevel,
        isCorrect: r.isCorrect,
        studentSelected: q?.options[r.selectedOption],
        correctAnswer: q?.options[q?.correctAnswer || 0]
      };
    });

    const performancePayload = {
      summary: performanceByLevel,
      detailed: detailedPerformance
    };

    let analysisResult = null;
    try {
      analysisResult = await analyzeStudentPerformance(studentName || 'Сурагч', performancePayload, subject, language);
      setAnalysis(analysisResult);
    } catch (error: any) {
      console.error("Error analyzing performance:", error);
      const errorMessage = error.message || "";
      if (errorMessage.includes('quota') || errorMessage.includes('429')) {
        alert("AI-ийн хэрэглээний хязгаар (квот) хэтэрсэн байна. Дүн шинжилгээг хэсэг хугацааны дараа дахин оролдож харна уу.");
      }
    }

    try {
      // Create a deterministic ID to update same record if retaken, but include timestamp for latest check
      // Actually, to support "automatic update" as requested, we can use a student-topic-grade specific ID
      const historyId = `${studentName}_${testTopic}_${grade}`.replace(/[^a-zA-Z0-9]/g, '_');
      const historyItem = {
        id: historyId,
        date: new Date().toISOString(),
        studentName: studentName || 'Сурагч',
        studentGroup,
        subject,
        grade,
        topic: testTopic,
        score: Math.round((finalResponses.filter(r => r.isCorrect).length / questions.length) * 100),
        questions: [...questions],
        responses: [...finalResponses],
        bloomData: performanceByLevel.map(p => ({
          subject: BLOOM_LABELS[p.level as BloomLevel],
          A: p.percentage,
          fullMark: 100,
          level: p.level
        })),
        analysis: analysisResult
      };
      
      await setDoc(doc(db, 'testHistory', historyId), historyItem);
    } catch (error) {
      console.error("Error saving history:", error);
      if (error instanceof Error && error.message.includes('permission-denied')) {
        alert("Өгөгдөл хадгалахад алдаа гарлаа. Таны эрх хүрэлцэхгүй байж магадгүй.");
      }
    } finally {
      setIsAnalyzing(false);
    }
  };

  const bloomData = useMemo(() => {
    if (!questions.length || !responses.length) return [];
    return BLOOM_LEVELS.map(level => {
      const levelQuestions = questions.filter(q => q.bloomLevel === level);
      const levelResponses = responses.filter(r => 
        levelQuestions.some(q => q.id === r.questionId)
      );
      const correct = levelResponses.filter(r => r.isCorrect).length;
      return {
        subject: BLOOM_LABELS[level],
        A: levelQuestions.length > 0 ? (correct / levelQuestions.length) * 100 : 0,
        fullMark: 100,
        level
      };
    });
  }, [questions, responses]);

  return (
    <div className="min-h-screen flex flex-col font-sans bg-slate-50/30">
      <AppHeader view={view} setView={setView} />
      <main className="flex-1">
        {view === 'landing' && (
        <RenderLanding 
          studentName={studentName}
          setStudentName={setStudentName}
          grade={grade}
          setGrade={setGrade}
          subject={subject}
          setSubject={setSubject}
          showCustomSubject={showCustomSubject}
          setShowCustomSubject={setShowCustomSubject}
          customSubject={customSubject}
          setCustomSubject={setCustomSubject}
          publishedTests={publishedTests}
          setView={setView}
          setTestTopic={setTestTopic}
          setQuestions={setQuestions}
          isDriveConnected={isDriveConnected}
          connectDrive={connectDrive}
          disconnectDrive={disconnectDrive}
        />
      )}
      {view === 'student-section' && (
        <RenderStudentSection 
          studentName={studentName}
          setStudentName={setStudentName}
          studentGroup={studentGroup}
          setStudentGroup={setStudentGroup}
          grade={grade}
          setGrade={setGrade}
          subject={subject}
          setSubject={setSubject}
          language={language}
          setLanguage={setLanguage}
          showCustomSubject={showCustomSubject}
          setShowCustomSubject={setShowCustomSubject}
          customSubject={customSubject}
          setCustomSubject={setCustomSubject}
          publishedTests={publishedTests}
          setView={setView}
          setTestTopic={setTestTopic}
          setQuestions={setQuestions}
          testHistory={testHistory}
          setResponses={setResponses}
          setAnalysis={setAnalysis}
          setLessonPlan={setLessonPlan}
          setCurrentQuestionIndex={setCurrentQuestionIndex}
          deleteTestResult={deleteTestResult}
          setIsTeacherReport={setIsTeacherReport}
        />
      )}
      {view === 'test' && (
        <RenderTest 
          questions={questions}
          currentQuestionIndex={currentQuestionIndex}
          subject={subject}
          grade={grade}
          handleAnswer={handleAnswer}
          language={language}
        />
      )}
      {view === 'report' && (
        <RenderReport 
          isAnalyzing={isAnalyzing}
          studentName={studentName}
          studentGroup={studentGroup}
          subject={subject}
          grade={grade}
          setView={setView}
          bloomData={bloomData}
          questions={questions}
          responses={responses}
          lessonPlan={lessonPlan}
          isGeneratingPlan={isGeneratingLesson}
          generateLessonPlan={generateLessonPlan}
          downloadLessonPlan={downloadLessonPlan}
          isDriveConnected={isDriveConnected}
          connectDrive={connectDrive}
          disconnectDrive={disconnectDrive}
          uploadToDrive={uploadToDrive}
          isUploadingToDrive={isUploadingToDrive}
          analysis={analysis}
          showPedagogicalAnalysis={isTeacherReport}
          language={language}
        />
      )}
      {view === 'dashboard' && (
        <RenderDashboard 
          setView={setView}
          publishedTests={publishedTests}
          setPublishedTests={setPublishedTests}
          isDriveConnected={isDriveConnected}
          connectDrive={connectDrive}
          disconnectDrive={disconnectDrive}
          testHistory={testHistory}
          setStudentName={setStudentName}
          setStudentGroup={setStudentGroup}
          setSubject={setSubject}
          setGrade={setGrade}
          setTestTopic={setTestTopic}
          setQuestions={setQuestions}
          setResponses={setResponses}
          setAnalysis={setAnalysis}
          deleteTestResult={deleteTestResult}
          setIsTeacherReport={setIsTeacherReport}
        />
      )}
      {view === 'creator' && (
        <RenderCreator 
          setView={setView}
          grade={grade}
          setGrade={setGrade}
          subject={subject}
          setSubject={setSubject}
          language={language}
          setLanguage={setLanguage}
          customSubject={customSubject}
          setCustomSubject={setCustomSubject}
          showCustomSubject={showCustomSubject}
          setShowCustomSubject={setShowCustomSubject}
          testTopic={testTopic}
          setTestTopic={setTestTopic}
          questionCount={questionCount}
          setQuestionCount={setQuestionCount}
          isGenerating={isGenerating}
          handleCreateQuestions={handleCreateQuestions}
          addManualQuestion={addManualQuestion}
          handleFileUpload={handleFileUpload}
          createdQuestions={createdQuestions}
          publishTest={publishTest}
          setQuestions={setQuestions}
          deleteQuestion={deleteQuestion}
          updateQuestion={updateQuestion}
          downloadAsWord={downloadCreatedQuestionsAsWord}
          downloadAsExcel={downloadCreatedQuestionsAsExcel}
          downloadAsPDF={downloadCreatedQuestionsAsPDF}
        />
      )}
      {view === 'instructions' && (
        <RenderInstructions setView={setView} />
      )}
      {view === 'teacher-corner' && (
        <RenderTeacherCorner 
          setView={setView}
          grade={grade}
          setGrade={setGrade}
          subject={subject}
          setSubject={setSubject}
          lessonTopic={lessonTopic}
          setLessonTopic={setLessonTopic}
          handleGenerateLessonPlan={handleGenerateLessonPlan}
          isGeneratingLesson={isGeneratingLesson}
          lessonPlan={lessonPlan}
          downloadLessonPlan={downloadLessonPlan}
          setLanguage={setLanguage}
        />
      )}
      </main>
      <AppFooter view={view} />
    </div>
  );
}
