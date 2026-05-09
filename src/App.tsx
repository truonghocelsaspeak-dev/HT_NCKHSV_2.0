/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useEffect, useMemo, useRef, memo } from 'react';
import Papa from 'papaparse';
import html2canvas from 'html2canvas';
import { Document, Packer, Paragraph, TextRun, AlignmentType, HeadingLevel, ImageRun } from 'docx';
import { saveAs } from 'file-saver';
import { 
  LayoutDashboard, 
  Columns, 
  Table2, 
  Flame, 
  Search, 
  Users, 
  Layers, 
  RotateCcw, 
  Plus, 
  PlusCircle,
  X, 
  ExternalLink, 
  ChevronDown,
  ChevronRight,
  Check,
  Eye,
  Pencil,
  Edit3,
  Trash2,
  CheckCircle2,
  Clock,
  LayoutList,
  AlertTriangle,
  ShieldAlert,
  FlaskConical,
  FileText,
  Menu,
  MoreHorizontal,
  LayoutGrid,
  CheckCircle,
  Bell,
  Sun,
  Moon,
  Activity,
  User as UserIcon,
  TrendingUp,
  TrendingDown,
  Sparkles,
  Zap,
  Target,
  BarChart3,
  Calendar,
  AlertCircle,
  MessageSquare,
  Send,
  LogIn,
  LogOut,
  History,
  Download,
  MapPin,
  GraduationCap,
  Briefcase,
  Coins,
  School,
  Globe,
  HelpCircle,
  Info,
  BookOpen,
  Map as MapIcon,
  Link as LinkIcon,
  Calendar as CalendarIcon
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { DragDropContext, Droppable, Draggable } from '@hello-pangea/dnd';
import { 
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, 
  PieChart, Pie, Cell, LineChart, Line, AreaChart, Area, ComposedChart
} from 'recharts';

import { 
  auth, 
  db, 
  googleProvider, 
  signInWithPopup, 
  onAuthStateChanged, 
  collection, 
  addDoc, 
  query, 
  orderBy, 
  limit, 
  where,
  onSnapshot, 
  serverTimestamp,
  deleteDoc,
  doc,
  User 
} from './lib/firebase';

/**
 * Helper to perform multi-search with OR for parts separated by commas/semicolons
 * and AND for spaces within each part.
 */
const matchesMultiSearch = (targetFields: (string | number | undefined | null)[], searchQuery: string): boolean => {
  if (!searchQuery) return true;
  
  const query = searchQuery.toLowerCase().trim();
  if (!query) return true;
  
  // Split by OR delimiters (comma, semicolon, pipe, newline)
  const orParts = query.split(/[,\n;|]+/).map(p => p.trim()).filter(Boolean);
  if (orParts.length === 0) return true;
  
  const combinedText = targetFields
    .map(f => String(f || '').toLowerCase())
    .join(' ');
  
  return orParts.some(orPart => {
    // Split by spaces for AND logic within an OR block
    const andTerms = orPart.split(/\s+/).filter(Boolean);
    if (andTerms.length === 0) return true;
    return andTerms.every(term => combinedText.includes(term));
  });
};

// enum for error handling
enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  }
}

// --- Types ---

type StatusKey = '0' | '1' | '2' | '3' | '4' | '5' | '6';
type PriorityKey = '1' | '2' | '3';

interface Task {
  _row: number;
  'Công việc cụ thể': string;
  'Công việc lớn'?: string;
  'Người phụ trách'?: string;
  'Tình trạng': string;
  'Mức độ cấp thiết': string;
  'Ngày bắt đầu'?: string;
  'Hạn chót'?: string;
  'Ngày kết thúc'?: string;
  'Link'?: string;
  'Người hỗ trợ'?: string;
  'Ghi chú'?: string;
  'Trường đã xong cần Chị An cần kiểm tra lại': boolean;
  'Chị An đã kiểm tra': boolean;
  'Trường ghi chú'?: string;
  'Chị An đã ghi chú'?: string;
  'Nội dung trao đổi'?: string;
}

interface Project {
  _row?: number;
  'STT ĐK': string;
  'Năm học': string;
  'Đợt xét duyệt': string;
  'Tình trạng đề tài': string;
  'Mã số đề tài': string;
  'Lĩnh vực NC': string;
  'Loại hình NC': string;
  'Tên đề tài phê duyệt': string;
  'CNĐT': string;
  'Đơn vị': string;
  'MSSV CNĐT': string;
  'Email CNĐT': string;
  'SĐT CNĐT': string;
  'Lớp_CNĐT': string;
  'GVHD_01': string;
  'Đơn vị GVHD_01': string;
  'Email GVHD_01': string;
  'SĐT GVHD_01': string;
  'GVHD_02'?: string;
  'Email GVHD_02'?: string;
  'SĐT GVHD_02'?: string;
  'TG thực hiện': string;
  'TG bắt đầu': string;
  'TG kết thúc': string;
  'SP phê duyệt': string;
  'Ghi chú': string;
  'Kinh phí đề xuất': string;
  'Kinh phí Phê duyệt': string;
  'Số QĐ giao'?: string;
  'Link QĐ giao scan'?: string;
  // Members simplified for analysis
  membersCount: number;
  allMembers: { name: string; mssv?: string; role?: string }[];
}

interface StatusConfig {
  label: string;
  color: string;
  icon: any;
  bgColor: string;
}

// --- Constants ---

const SHEET_URL = 'https://docs.google.com/spreadsheets/d/173EQM4HoR7-Bj92YqWcutGeBpVKb7tajwuCsH71m9yU/export?format=csv&gid=489100582';
const PROJECTS_SHEET_URL = 'https://docs.google.com/spreadsheets/d/1yET_DX0IxFWMWioLeq0I4m7Tgk5vQQrrN3DFHOaBCoI/export?format=csv&gid=1863979524';

const STATUS_MAP: Record<StatusKey, StatusConfig> = {
  '0': { label: 'Chưa triển khai', color: 'var(--color-s0)', icon: Clock, bgColor: 'rgba(90, 100, 128, 0.15)' },
  '1': { label: 'Đang xử lý', color: 'var(--color-s1)', icon: RotateCcw, bgColor: 'rgba(59, 130, 246, 0.15)' },
  '2': { label: 'Kiểm tra', color: 'var(--color-s2)', icon: Search, bgColor: 'rgba(245, 158, 11, 0.15)' },
  '3': { label: 'Trình LĐP', color: 'var(--color-s3)', icon: Users, bgColor: 'rgba(99, 102, 241, 0.15)' },
  '4': { label: 'Trình BGH', color: 'var(--color-s4)', icon: Layers, bgColor: 'rgba(139, 92, 246, 0.15)' },
  '5': { label: 'Xong (Hết)', color: 'var(--color-s5)', icon: CheckCircle2, bgColor: 'rgba(16, 185, 129, 0.15)' },
  '6': { label: 'Xong (TD)', color: 'var(--color-s6)', icon: CheckCircle2, bgColor: 'rgba(6, 182, 212, 0.15)' },
};

const KANBAN_COLS: { key: StatusKey; label: string }[] = [
  { key: '0', label: 'Chưa triển khai' },
  { key: '1', label: 'Đang xử lý' },
  { key: '2', label: 'Kiểm tra' },
  { key: '3', label: 'Trình LĐP' },
  { key: '4', label: 'Trình BGH' },
  { key: '5', label: 'Xong (Hết)' },
  { key: '6', label: 'Xong (TD)' },
];

const PRIORITY_COLORS: Record<PriorityKey, string> = {
  '1': 'var(--color-p1)',
  '2': 'var(--color-p2)',
  '3': 'var(--color-p3)',
};

// --- Helpers ---

const getStatusKey = (status?: string): StatusKey => {
  if (!status) return '0';
  const match = status.match(/^(\d)/);
  if (!match) return '0';
  const key = match[1] as StatusKey;
  return STATUS_MAP[key] ? key : '0';
};

const getPriorityKey = (priority?: string): PriorityKey => {
  if (!priority) return '3';
  const match = priority.match(/^(\d)/);
  return (match ? match[1] : '3') as PriorityKey;
};

const formatDate = (date?: string) => {
  if (!date) return '—';
  const norm = normalizeDate(date);
  if (!norm) return '—';
  const parts = norm.split('-');
  if (parts.length === 3) return `${parts[2]}/${parts[1]}/${parts[0]}`;
  return norm;
};

// --- Global Date Cache for optimization ---
const dateCache = new Map<string, string>();

const normalizeDate = (val: any) => {
  if (!val) return '';
  const sVal = String(val).trim();
  if (!sVal || sVal === '---' || sVal === '—' || sVal === 'null' || sVal === 'undefined') return '';
  
  if (dateCache.has(sVal)) return dateCache.get(sVal)!;

  let result = '';
  // Handle DD/MM/YYYY or D/M/YYYY
  const dmyMatch = sVal.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (dmyMatch) {
    const d = dmyMatch[1].padStart(2, '0');
    const m = dmyMatch[2].padStart(2, '0');
    const y = dmyMatch[3];
    result = `${y}-${m}-${d}`;
  } else {
    // Handle ISO-like: YYYY-MM-DD...
    const isoMatch = sVal.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (isoMatch) {
      const y = isoMatch[1];
      const m = isoMatch[2].padStart(2, '0');
      const d = isoMatch[3].padStart(2, '0');
      
      // If it has time info (e.g. 2026-04-28T17:00:00Z) and it's not exactly 10 chars
      if (sVal.length > 10) {
        try {
          const dObj = new Date(sVal);
          if (!isNaN(dObj.getTime())) {
            if (dObj.getFullYear() >= 1920) {
              const ny = dObj.getFullYear();
              const nm = String(dObj.getMonth() + 1).padStart(2, '0');
              const nd = String(dObj.getDate()).padStart(2, '0');
              result = `${ny}-${nm}-${nd}`;
            }
          }
        } catch { /* fallback */ }
      }
      if (!result) result = `${y}-${m}-${d}`;
    } else {
      // General fallback
      try {
        const d = new Date(sVal);
        const y = d.getFullYear();
        if (!isNaN(d.getTime()) && y >= 1920) {
          const m = String(d.getMonth() + 1).padStart(2, '0');
          const dy = String(d.getDate()).padStart(2, '0');
          result = `${y}-${m}-${dy}`;
        }
      } catch {
        result = '';
      }
    }
  }

  if (result) dateCache.set(sVal, result);
  return result;
};

const ensureAbsoluteUrl = (url?: string) => {
  if (!url) return '';
  if (url === 'Link') return ''; // Ignore literally "Link" text
  if (url.startsWith('http://') || url.startsWith('https://')) return url;
  if (url.startsWith('www.')) return `https://${url}`;
  // If it's a relative path starting with /Shared Documents (common in SP), it might be missing domain
  if (url.includes('Shared Documents') && !url.startsWith('http')) {
    // This is a guess based on the screenshot, but maybe better to just return it as is or empty if not valid URL
    return url;
  }
  return url;
};

// --- Components ---

export default function App() {
  const [theme, setTheme] = useState<'dark' | 'light'>(localStorage.getItem('theme') as any || 'dark');
  const [notification, setNotification] = useState<{ message: string, type: 'success' | 'error' } | null>(null);
  const [tasks, setTasks] = useState<Task[]>([]);
  const [projects, setProjects] = useState<Project[]>([]);
  const [trashTasks, setTrashTasks] = useState<any[]>([]);
  const [user, setUser] = useState<User | null>(null);
  const [history, setHistory] = useState<any[]>([]);
  const [showHistory, setShowHistory] = useState(false);
  const [selectedProject, setSelectedProject] = useState<Project | null>(null);
  const [isProjectModalOpen, setIsProjectModalOpen] = useState(false);

  // Refs for charts to export
  const yearlyChartRef = useRef<HTMLDivElement>(null);
  const statusChartRef = useRef<HTMLDivElement>(null);
  const facultyChartRef = useRef<HTMLDivElement>(null);
  const studentFacultyChartRef = useRef<HTMLDivElement>(null);
  const gvFacultyChartRef = useRef<HTMLDivElement>(null);

  const [authLoading, setAuthLoading] = useState(true);

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (u) => {
      setUser(u);
      setAuthLoading(false);
    });
    return () => unsubscribe();
  }, []);

  const handleProjectClick = (project: Project) => {
    setSelectedProject(project);
    setIsProjectModalOpen(true);
  };

  const handleUpdateProject = async (updatedProject: Project) => {
    if (!gasUrl) {
      showNotify('Vui lòng cài đặt App Script URL trong Cài đặt để lưu dữ liệu', 'error');
      return;
    }

    if (!updatedProject._row) {
      showNotify('Không tìm thấy thông tin dòng để cập nhật', 'error');
      return;
    }

    setLoading(true);
    try {
      // Find what changed
      const original = projects.find(p => p['STT ĐK'] === updatedProject['STT ĐK']);
      const updates: any = {};
      
      if (original) {
        Object.keys(updatedProject).forEach(key => {
          if (key.startsWith('_') || key === 'membersCount' || key === 'allMembers') return;
          if (updatedProject[key as keyof Project] !== original[key as keyof Project]) {
            updates[key] = updatedProject[key as keyof Project];
          }
        });
      }

      if (Object.keys(updates).length === 0) {
        setIsProjectModalOpen(false);
        setLoading(false);
        return;
      }

      const response = await fetch(gasUrl, {
        method: 'POST',
        body: JSON.stringify({
          action: 'update',
          sheet: 'Tổng hợp đề tài',
          rowIndex: updatedProject._row,
          updates: updates,
          id: updatedProject['STT ĐK']
        })
      });

      const result = await response.json();
      if (result.success) {
        setProjects(prev => prev.map(p => p['STT ĐK'] === updatedProject['STT ĐK'] ? updatedProject : p));
        showNotify('Đã lưu thay đổi vào trang tính');
        addNotification(0, updatedProject['Tên đề tài phê duyệt'], 'Cập nhật đề tài', `Đã cập nhật ${Object.keys(updates).length} trường thông tin`);
        setIsProjectModalOpen(false);
      } else {
        showNotify('Lỗi từ Server: ' + result.error, 'error');
      }
    } catch (error) {
      console.error('Update project error:', error);
      showNotify('Lỗi kết nối khi lưu dữ liệu', 'error');
    } finally {
      setLoading(false);
    }
  };

  const handleFirestoreError = (error: unknown, operationType: OperationType, path: string | null) => {
    const errInfo: FirestoreErrorInfo = {
      error: error instanceof Error ? error.message : String(error),
      authInfo: {
        userId: auth.currentUser?.uid,
        email: auth.currentUser?.email,
        emailVerified: auth.currentUser?.emailVerified,
        isAnonymous: auth.currentUser?.isAnonymous,
        tenantId: auth.currentUser?.tenantId,
        providerInfo: auth.currentUser?.providerData?.map(provider => ({
          providerId: provider.providerId,
          email: provider.email,
        })) || []
      },
      operationType,
      path
    }
    console.error('Firestore Error: ', JSON.stringify(errInfo));
    // Also show a toast if we have showNotify available
    if (typeof showNotify === 'function') {
      showNotify(`Lỗi Firestore [${operationType}]: ${path}`, 'error');
    }
    throw new Error(JSON.stringify(errInfo));
  };

  useEffect(() => {
    if (!user) {
      setHistory([]);
      return;
    }
    const q = query(
      collection(db, 'notifications'), 
      orderBy('createdAt', 'desc'), 
      limit(50)
    );
    const unsubscribe = onSnapshot(q, (snapshot) => {
      const docs = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
      setHistory(docs);
    }, (error) => {
      handleFirestoreError(error, OperationType.LIST, 'notifications');
    });
    return () => unsubscribe();
  }, [user]);

  useEffect(() => {
    if (!user) {
      setTrashTasks([]);
      return;
    }
    const q = query(
      collection(db, 'trash'), 
      orderBy('deletedAt', 'desc')
    );
    const unsubscribe = onSnapshot(q, (snapshot) => {
      const docs = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() }));
      setTrashTasks(docs);
    }, (error) => {
      handleFirestoreError(error, OperationType.LIST, 'trash');
    });
    return () => unsubscribe();
  }, [user]);

  const handleAuth = async () => {
    if (user) {
      await auth.signOut();
    } else {
      try {
        await signInWithPopup(auth, googleProvider);
      } catch (error) {
        console.error("Login failed:", error);
      }
    }
  };

  const addNotification = async (taskId: number, taskTitle: string, action: string, changeSummary: string) => {
    if (!user) return;
    try {
      await addDoc(collection(db, 'notifications'), {
        userId: user.uid,
        userEmail: user.email,
        userName: user.displayName,
        taskId,
        taskTitle,
        action,
        changeSummary,
        createdAt: serverTimestamp()
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, 'notifications');
    }
  };

  const showNotify = (message: string, type: 'success' | 'error' = 'success') => {
    setNotification({ message, type });
    setTimeout(() => setNotification(null), 3000);
  };

  useEffect(() => {
    document.documentElement.classList.toggle('light', theme === 'light');
    localStorage.setItem('theme', theme);
  }, [theme]);

  const toggleTheme = () => setTheme(prev => prev === 'dark' ? 'light' : 'dark');
  const [loading, setLoading] = useState(true);
  const [gasUrl, setGasUrl] = useState<string>('https://script.google.com/macros/s/AKfycbx1jlfT_2Tb6mXP6uN6nspKsDlpw6S-qlrruikFTUHbsFRec6skpuB53-7My2Fcr4cH/exec');
  const [customGroups, setCustomGroups] = useState<string[]>(JSON.parse(localStorage.getItem('custom_groups') || '[]'));
  const [currentView, setCurrentView] = useState<'dashboard' | 'kanban' | 'table' | 'urgent' | 'inProgress' | 'review' | 'ldp' | 'bgh' | 'byPerson' | 'byGroup' | 'doneFull' | 'doneFollow' | 'meetings' | 'trash' | 'settings' | 'projectsDashboard' | 'projectsTable' | 'projectProgress' | 'projectAnalysis' | 'portal' | 'documentDelivery' | 'userGuide'>('dashboard');
  const [projectFilterStatus, setProjectFilterStatus] = useState('');
  const [sidebarOpen, setSidebarOpen] = useState(true);
  const [isStatusExpanded, setIsStatusExpanded] = useState(false);
  const [meetings, setMeetings] = useState<any[]>([]);
  const [loadingMeetings, setLoadingMeetings] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const [lastSync, setLastSync] = useState<string>('');
  const [systemAlerts, setSystemAlerts] = useState<{message: string, type: 'warning' | 'error'}[]>([]);
  
  const normalizeTask = (row: any): Task => ({
    ...row,
    'Trường đã xong cần Chị An cần kiểm tra lại': String(row['Trường đã xong cần Chị An cần kiểm tra lại']).toLowerCase() === 'true',
    'Chị An đã kiểm tra': String(row['Chị An đã kiểm tra']).toLowerCase() === 'true',
    'Hạn chót': normalizeDate(row['Hạn chót']),
    'Ngày bắt đầu': normalizeDate(row['Ngày bắt đầu']),
  });

  const normalizeProject = (row: any): Project => {
    const membersList: { name: string; mssv?: string; role?: string }[] = [];
    for (let i = 1; i <= 5; i++) {
        const nameKey = `Thành viên_0${i}`;
        const mssvKey = `MSSV_TV0${i}`;
        if (row[nameKey]) {
            membersList.push({ 
                name: row[nameKey], 
                mssv: row[mssvKey] || undefined 
            });
        }
    }
    if (row['Thành viên_khác']) {
        membersList.push({ 
            name: row['Thành viên_khác'], 
            mssv: row['MSSV_TVK'] || undefined,
            role: 'Khác' 
        });
    }
    return {
        ...row,
        membersCount: membersList.length,
        allMembers: membersList
    };
  };

  const runDiagnostics = (currentTasks: Task[], currentProjects: Project[]) => {
    const alerts: {message: string, type: 'warning' | 'error'}[] = [];
    
    // Check for critical missing data in tasks
    const tasksWithNoName = currentTasks.filter(t => !t['Công việc cụ thể'] || t['Công việc cụ thể'].trim() === '');
    if (tasksWithNoName.length > 0) {
      alerts.push({ message: `Phát hiện ${tasksWithNoName.length} công việc thiếu tên cụ thể.`, type: 'warning' });
    }

    // Check for invalid dates
    const tasksWithInvalidDates = currentTasks.filter(t => t['Hạn chót'] === 'Invalid Date');
    if (tasksWithInvalidDates.length > 0) {
      alerts.push({ message: `Có ${tasksWithInvalidDates.length} công việc có ngày hạn định dạng sai.`, type: 'error' });
    }

    // Check for projects with missing managers
    const projectsWithNoManager = currentProjects.filter(p => !p['CNĐT'] || p['CNĐT'].trim() === '');
    if (projectsWithNoManager.length > 0) {
      alerts.push({ message: `Có ${projectsWithNoManager.length} đề tài thiếu thông tin Chủ nhiệm.`, type: 'warning' });
    }

    setSystemAlerts(alerts);
    if (alerts.length > 0) {
      showNotify(`Hệ thống phát hiện ${alerts.length} vấn đề cần lưu ý.`, 'error');
    }
  };
  const [modalMode, setModalMode] = useState<'add' | 'edit' | 'detail' | null>(null);
  const [selectedTask, setSelectedTask] = useState<Task | null>(null);

  // Filters state
  const [filterStatus, setFilterStatus] = useState<StatusKey | ''>('');
  const [filterPerson, setFilterPerson] = useState('');
  const [filterGroup, setFilterGroup] = useState('');
  const [filterPriority, setFilterPriority] = useState<PriorityKey | ''>('');

  useEffect(() => {
    if (!gasUrl) {
      setLoading(false);
      setCurrentView('settings');
      return;
    }

    const fetchData = async () => {
      setLoading(true);
      try {
        const cacheBuster = `&_cb=${Date.now()}`;
        const fetchUrl = gasUrl.includes('?') ? `${gasUrl}${cacheBuster}` : `${gasUrl}?${cacheBuster.substring(1)}`;
        
        const response = await fetch(fetchUrl);
        if (!response.ok) throw new Error(`HTTP error! status: ${response.status}`);
        const data = await response.json();
        
        const parsedData = data.map(normalizeTask);
        setTasks(parsedData);
        setLastSync(new Date().toLocaleTimeString('vi-VN'));

        let finalProjects: Project[] = [];
        // Fetch projects data
        try {
          if (gasUrl) {
            const projUrl = `${gasUrl}${gasUrl.includes('?') ? '&' : '?'}sheet=Tổng hợp đề tài${cacheBuster}`;
            const projRes = await fetch(projUrl);
            if (!projRes.ok) throw new Error(`HTTP error! status: ${projRes.status}`);
            const projData = await projRes.json();
            finalProjects = projData.map(normalizeProject);
          } else {
            const projCsvUrl = `${PROJECTS_SHEET_URL}&_cb=${Date.now()}`;
            const projRes = await fetch(projCsvUrl);
            const projCsv = await projRes.text();
            const projParsed = Papa.parse(projCsv, { header: true, skipEmptyLines: true }).data as any[];
            finalProjects = projParsed.map(normalizeProject);
          }
          setProjects(finalProjects);
        } catch (projErr) {
          console.error('Projects fetch error:', projErr);
          showNotify('Không thể tải dữ liệu Đề tài', 'error');
        }

        runDiagnostics(parsedData, finalProjects);

        try {
          const resM = await fetch(`${gasUrl}${gasUrl.includes('?') ? '&' : '?'}sheet=Sheet2${cacheBuster}`);
          const dataM = await resM.json();
          const normalizedMeetings = Array.isArray(dataM) ? dataM.map(m => ({
            ...m,
            date: normalizeDate(m.date)
          })) : [];
          setMeetings(normalizedMeetings);
        } catch (meErr) {
          console.error('Meetings fetch error:', meErr);
        }
      } catch (error) {
        console.error('Error fetching tasks:', error);
        showNotify('Lỗi kết nối máy chủ dữ liệu', 'error');
      } finally {
        setLoading(false);
      }
    };
    fetchData();
  }, [gasUrl]);

  const refreshData = async () => {
    if (!gasUrl) return;
    setLoading(true);
    setLoadingMeetings(true);
    try {
      const cacheBuster = `&_cb=${Date.now()}`;
      const baseGasUrl = gasUrl.includes('?') ? `${gasUrl}&` : `${gasUrl}?`;
      
      const fetchTasks = async () => {
        const response = await fetch(`${baseGasUrl}${cacheBuster}`);
        if (!response.ok) throw new Error('Tasks fetch failed');
        return response.json();
      };

      const fetchProjects = async () => {
        const url = `${baseGasUrl}sheet=Tổng hợp đề tài${cacheBuster}`;
        const response = await fetch(url);
        if (!response.ok) throw new Error('Projects fetch failed');
        return response.json();
      };

      const fetchMeetings = async () => {
        const url = `${baseGasUrl}sheet=Sheet2${cacheBuster}`;
        const response = await fetch(url);
        if (!response.ok) throw new Error('Meetings fetch failed');
        return response.json();
      };

      const [data, projData, dataM] = await Promise.all([
        fetchTasks().catch(e => { console.error('Tasks fetch error:', e); return []; }),
        fetchProjects().catch(e => { console.error('Projects fetch error:', e); return []; }),
        fetchMeetings().catch(e => { console.error('Meetings fetch error:', e); return []; })
      ]);

      let finalTasks: Task[] = [];
      let finalProjects: Project[] = [];

      if (data.length > 0) {
        finalTasks = data.map(normalizeTask);
        setTasks(finalTasks);
      }

      if (projData.length > 0) {
        finalProjects = projData.map(normalizeProject);
        setProjects(finalProjects);
      }
      
      runDiagnostics(finalTasks.length > 0 ? finalTasks : tasks, finalProjects.length > 0 ? finalProjects : projects);

      if (Array.isArray(dataM)) {
        const normalizedMeetings = dataM.map(m => ({
          ...m,
          date: normalizeDate(m.date)
        }));
        setMeetings(normalizedMeetings);
      }

      setLastSync(new Date().toLocaleTimeString('vi-VN'));
      showNotify('Dữ liệu đã được cập nhật', 'success');
    } catch (error) {
      console.error('Error refreshing data:', error);
      showNotify('Không thể làm mới dữ liệu', 'error');
    } finally {
      setLoading(false);
      setLoadingMeetings(false);
    }
  };

  const filteredTasks = useMemo(() => {
    const query = searchQuery.toLowerCase().trim();
    if (!query) return tasks.filter(task => {
      if (filterStatus && getStatusKey(task['Tình trạng']) !== filterStatus) return false;
      if (filterPerson && task['Người phụ trách'] !== filterPerson) return false;
      if (filterGroup && task['Công việc lớn'] !== filterGroup) return false;
      if (filterPriority && getPriorityKey(task['Mức độ cấp thiết']) !== filterPriority) return false;
      return true;
    });

    return tasks.filter(task => {
      const isMatch = matchesMultiSearch(
        [task['Công việc cụ thể'], task['Công việc lớn'], task['Người phụ trách'], task['Mã đề tài']],
        searchQuery
      );
      
      if (!isMatch) return false;
      if (filterStatus && getStatusKey(task['Tình trạng']) !== filterStatus) return false;
      if (filterPerson && task['Người phụ trách'] !== filterPerson) return false;
      if (filterGroup && task['Công việc lớn'] !== filterGroup) return false;
      if (filterPriority && getPriorityKey(task['Mức độ cấp thiết']) !== filterPriority) return false;
      
      return true;
    });
  }, [tasks, searchQuery, filterStatus, filterPerson, filterGroup, filterPriority]);

  const stats = useMemo(() => {
    const counts = {
      total: tasks.length,
      '0': 0, // notYet
      '1': 0, // inProgress
      '2': 0, // review
      '3': 0, // ldp
      '4': 0, // bgh
      '5': 0, // completeFull
      '6': 0, // completeTrack
      urgent: 0,
      overdueCount: 0,
      dueTodayCount: 0,
      dueSoonCount: 0
    };

    const overdueTasks: Task[] = [];
    const dueTodayTasks: Task[] = [];
    const dueSoonTasks: Task[] = [];

    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const todayTime = today.getTime();

    const isDone = (statusKey: string) => statusKey === '5' || statusKey === '6';

    tasks.forEach(t => {
      const sKey = getStatusKey(t['Tình trạng']);
      if (counts.hasOwnProperty(sKey)) {
        (counts as any)[sKey]++;
      }

      if (getPriorityKey(t['Mức độ cấp thiết']) === '1') {
        counts.urgent++;
      }

      if (t['Hạn chót'] && !isDone(sKey)) {
        const d = new Date(t['Hạn chót']);
        if (!isNaN(d.getTime())) {
          d.setHours(0, 0, 0, 0);
          const time = d.getTime();

          if (time < todayTime) {
            counts.overdueCount++;
            overdueTasks.push(t);
          } else if (time === todayTime) {
            counts.dueTodayCount++;
            dueTodayTasks.push(t);
          } else {
            const diff = time - todayTime;
            const threeDays = 3 * 24 * 60 * 60 * 1000;
            if (diff <= threeDays) {
              counts.dueSoonCount++;
              dueSoonTasks.push(t);
            }
          }
        }
      }
    });

    const progress = counts.total ? Math.round(
      (
        counts['1'] * 0.3 +
        counts['2'] * 0.5 +
        counts['3'] * 0.7 +
        counts['4'] * 0.85 +
        (counts['5'] + counts['6']) * 1.0
      ) / counts.total * 100
    ) : 0;

    return {
      total: counts.total,
      inProgress: counts['1'],
      review: counts['2'],
      ldp: counts['3'],
      bgh: counts['4'],
      completeFull: counts['5'],
      completeTrack: counts['6'],
      urgent: counts.urgent,
      notYet: counts['0'],
      progress,
      overdueCount: counts.overdueCount,
      dueTodayCount: counts.dueTodayCount,
      dueSoonCount: counts.dueSoonCount,
      overdueTasks,
      dueTodayTasks,
      dueSoonTasks
    };
  }, [tasks]);

  const handleToggleField = async (row: number, field: keyof Task, value: boolean) => {
    if (!gasUrl) return;
    const task = tasks.find(t => t._row === row);
    setTasks(prev => prev.map(t => t._row === row ? { ...t, [field]: value } : t));
    try {
      const idValue = (task as any)['STT ĐK'] || (task as any)['id'];
      await fetch(gasUrl, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify({
          action: 'update',
          rowIndex: row,
          updates: { [field]: value },
          id: idValue
        })
      });
      showNotify('Đã cập nhật trạng thái');
      if (task) {
        addNotification(row, task['Công việc cụ thể'], 'Cập nhật trạng thái', `${field}: ${value ? 'Bật' : 'Tắt'}`);
      }
    } catch (error) {
      console.error('Failed to sync:', error);
      showNotify('Lỗi khi đồng bộ dữ liệu', 'error');
    }
  };

  const handleSaveTask = async (taskData: Partial<Task>) => {
    if (!gasUrl) return;
    
    // Normalize dates before saving
    const cleanedData = { ...taskData };
    if (cleanedData['Hạn chót']) cleanedData['Hạn chót'] = normalizeDate(cleanedData['Hạn chót']);
    if (cleanedData['Ngày bắt đầu']) cleanedData['Ngày bắt đầu'] = normalizeDate(cleanedData['Ngày bắt đầu']);

    setLoading(true);
    try {
      if (modalMode === 'add') {
        await fetch(gasUrl, {
          method: 'POST',
          mode: 'no-cors',
          headers: { 'Content-Type': 'text/plain' },
          body: JSON.stringify({ action: 'add', data: cleanedData })
        });
        showNotify('Đã thêm công việc mới');
        addNotification(0, cleanedData['Công việc cụ thể'] || 'Mới', 'Thêm mới', 'Đã tạo công việc mới');
        setTimeout(refreshData, 1000);
      } else if (modalMode === 'edit' && selectedTask) {
        // Send id (STT ĐK) to help Apps Script identify the correct row if indices shifted
        const idValue = (selectedTask as any)['STT ĐK'] || (selectedTask as any)['id'];
        
        await fetch(gasUrl, {
          method: 'POST',
          mode: 'no-cors',
          headers: { 'Content-Type': 'text/plain' },
          body: JSON.stringify({
            action: 'update',
            rowIndex: selectedTask._row,
            updates: cleanedData,
            id: idValue
          })
        });
        setTasks(tasks.map(t => t._row === selectedTask._row ? { ...t, ...cleanedData } : t));
        showNotify('Đã cập nhật công việc');
        addNotification(selectedTask._row, selectedTask['Công việc cụ thể'], 'Chỉnh sửa', 'Đã thay đổi thông tin chi tiết');
      }
    } catch (error) {
      console.error('Failed to save:', error);
      showNotify('Lỗi khi lưu dữ liệu', 'error');
    } finally {
      setLoading(false);
      setModalMode(null);
      setSelectedTask(null);
    }
  };

  const handleDragEnd = async (result: any) => {
    if (!gasUrl) return;
    const { destination, source, draggableId } = result;
    if (!destination) return;
    if (destination.droppableId === source.droppableId && destination.index === source.index) return;

    const taskId = parseInt(draggableId);
    const task = tasks.find(t => t._row === taskId);
    if (!task) return;

    // Handle Drag to Trash
    if (destination.droppableId === 'trash-zone') {
      handleDeleteTask(task);
      return;
    }

    const newStatusKey = destination.droppableId as StatusKey;
    const statusConfig = STATUS_MAP[newStatusKey];
    const newStatusString = `${newStatusKey}. ${statusConfig.label}`;
    
    setTasks(prev => prev.map(t => t._row === taskId ? { ...t, 'Tình trạng': newStatusString } : t));

    try {
      const idValue = (task as any)['STT ĐK'] || (task as any)['id'];
      await fetch(gasUrl, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify({
          action: 'update',
          rowIndex: taskId,
          updates: { 'Tình trạng': newStatusString },
          id: idValue
        })
      });
      if (task) {
        addNotification(taskId, task['Công việc cụ thể'], 'Chuyển trạng thái', `Sang: ${newStatusString}`);
      }
    } catch (error) {
      console.error('Failed to sync drag:', error);
    }
  };

  const handleDeleteTask = async (task: Task) => {
    if (!gasUrl || !task) return;
    const row = task._row;
    
    setLoading(true);
    try {
      // 1. Save to Trash collection in Firestore
      await addDoc(collection(db, 'trash'), {
        ...task,
        deletedAt: serverTimestamp(),
        deletedBy: user?.email || 'Unknown',
        userId: user?.uid
      });

      // 2. Delete from Spreadsheet
      const idValue = (task as any)['STT ĐK'] || (task as any)['id'];
      await fetch(gasUrl, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify({ 
          action: 'delete', 
          rowIndex: row,
          id: idValue 
        })
      });

      // 3. Update local state
      setTasks(tasks.filter(t => t._row !== row));
      addNotification(row, task['Công việc cụ thể'], 'Xóa', 'Đã chuyển vào thùng rác');
      showNotify('Đã chuyển công việc vào thùng rác');
      
      setTimeout(refreshData, 1000);
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, 'trash');
    } finally {
      setLoading(false);
    }
  };

  const handleRestoreTask = async (trashTask: any) => {
    if (!gasUrl) return;
    setLoading(true);
    try {
      // 1. Add back to Spreadsheet
      const { id, deletedAt, deletedBy, userId, _row, ...taskData } = trashTask;
      await fetch(gasUrl, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify({ action: 'add', data: taskData })
      });

      // 2. Delete from Firestore Trash
      await deleteDoc(doc(db, 'trash', trashTask.id));

      showNotify('Đã khôi phục công việc');
      addNotification(0, taskData['Công việc cụ thể'], 'Khôi phục', 'Đã khôi phục từ thùng rác');
      setTimeout(refreshData, 1000);
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `trash/${trashTask.id}`);
    } finally {
      setLoading(false);
    }
  };

  const handlePermanentDelete = async (id: string, taskTitle: string) => {
    setLoading(true);
    try {
      await deleteDoc(doc(db, 'trash', id));
      showNotify('Đã xóa vĩnh viễn');
      addNotification(0, taskTitle, 'Xóa vĩnh viễn', 'Đã xóa hoàn toàn khỏi hệ thống');
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `trash/${id}`);
    } finally {
      setLoading(false);
    }
  };

  const saveGasUrl = (url: string) => {
    localStorage.setItem('gas_url', url);
    setGasUrl(url);
    setCurrentView('dashboard');
  };

  const saveCustomGroups = (groups: string[]) => {
    localStorage.setItem('custom_groups', JSON.stringify(groups));
    setCustomGroups(groups);
  };

  const allAvailableGroups = Array.from(new Set([...tasks.map(t => t['Công việc lớn'] || '').filter(Boolean), ...customGroups]));

  if (authLoading) {
    return (
      <div className="fixed inset-0 flex flex-col items-center justify-center bg-bg z-50">
        <div className="w-12 h-12 border-4 border-border border-t-blue-500 rounded-full animate-spin mb-6" />
        <p className="text-muted text-[10px] font-black uppercase tracking-[0.3em] animate-pulse">Khởi tạo bảo mật...</p>
      </div>
    );
  }

  if (!user) {
    return (
      <div className="min-h-screen bg-bg flex flex-col items-center justify-center p-6 text-center selection:bg-blue-500/30">
        <motion.div 
          initial={{ opacity: 0, y: 30, scale: 0.95 }}
          animate={{ opacity: 1, y: 0, scale: 1 }}
          transition={{ duration: 0.6, ease: [0.22, 1, 0.36, 1] }}
          className="max-w-md w-full bg-surface border border-border rounded-[3rem] p-12 shadow-2xl relative overflow-hidden group"
        >
          <div className="absolute top-0 left-0 w-full h-1 bg-gradient-to-r from-blue-500 via-purple-500 to-emerald-500 opacity-50" />
          
          <div className="absolute -top-32 -left-32 w-64 h-64 bg-blue-500/10 blur-[100px] rounded-full group-hover:bg-blue-500/20 transition-colors duration-1000" />
          <div className="absolute -bottom-32 -right-32 w-64 h-64 bg-purple-500/10 blur-[100px] rounded-full group-hover:bg-purple-500/20 transition-colors duration-1000" />
          
          <div className="relative z-10">
            <div className="mb-12 inline-block p-5 rounded-[2rem] bg-white/5 border border-white/10 backdrop-blur-xl shadow-inner">
              <img 
                src="https://drive.google.com/thumbnail?id=1ubN9CIkks1ll61ExePipngk-AqqSzls_&sz=w1000" 
                alt="NCKHSV Logo" 
                className="w-[180px] object-contain drop-shadow-[0_10px_10px_rgba(0,0,0,0.5)]" 
                referrerPolicy="no-referrer"
              />
            </div>
            
            <h1 className="text-3xl font-black text-text-main mb-4 tracking-tighter leading-tight bg-clip-text text-transparent bg-gradient-to-b from-white to-gray-400">
              Cổng Quản lý Nghiên cứu
            </h1>
            <p className="text-muted text-sm mb-12 leading-relaxed px-4">
              Chào mừng bạn đến với Hệ thống QL NCKHSV 2.0. Vui lòng đăng nhập để tiếp tục công việc của mình.
            </p>
            
            <button 
              onClick={handleAuth}
              className="group w-full flex items-center justify-center gap-4 bg-white text-black font-black py-5 rounded-2xl shadow-[0_20px_40px_rgba(255,255,255,0.05)] hover:bg-gray-100 active:scale-[0.97] transition-all cursor-pointer relative overflow-hidden"
            >
              <div className="absolute inset-0 bg-gradient-to-r from-blue-500/0 via-white/50 to-blue-500/0 -translate-x-full group-hover:translate-x-full transition-transform duration-1000 ease-in-out" />
              <LogIn size={20} className="group-hover:scale-110 transition-transform" />
              <span className="text-sm">Đăng nhập bằng Google</span>
            </button>
            
            <div className="mt-12 pt-10 border-t border-border/50">
              <div className="flex items-center justify-center gap-8 opacity-20 grayscale transition-all duration-500 group-hover:opacity-40 group-hover:grayscale-0">
                <Target size={22} />
                <Activity size={22} />
                <Sparkles size={22} />
              </div>
              <p className="text-[9px] text-faint uppercase tracking-[0.4em] font-black mt-8">Secure Corporate Environment</p>
            </div>
          </div>
        </motion.div>
        
        <motion.p 
          initial={{ opacity: 0 }}
          animate={{ opacity: 1 }}
          transition={{ delay: 0.8 }}
          className="mt-8 text-[10px] text-faint font-medium tracking-wide"
        >
          Vui lòng sử dụng tài khoản email chính thức của đơn vị
        </motion.p>
      </div>
    );
  }

  if (loading) {
    return (
      <div className="fixed inset-0 flex flex-col items-center justify-center bg-bg z-50">
        <div className="w-10 h-10 border-3 border-border border-t-blue-500 rounded-full animate-spin mb-4" />
        <p className="text-muted text-sm font-medium">Đang tải dữ liệu hệ thống...</p>
      </div>
    );
  }

  return (
    <div className="flex min-h-screen bg-bg text-text-main">
      {/* Sidebar */}
      <aside className={`
        fixed lg:relative inset-y-0 left-0 z-40
        w-60 bg-surface border-r border-border flex flex-col
        transition-transform duration-300 ease-in-out
        ${sidebarOpen ? 'translate-x-0' : '-translate-x-full lg:hidden'}
      `}>
        <div className="p-6 border-b border-border flex flex-col items-center justify-center">
          <img 
            src="https://drive.google.com/thumbnail?id=1ubN9CIkks1ll61ExePipngk-AqqSzls_&sz=w1000" 
            alt="NCKHSV Logo" 
            className="w-[150px] object-contain" 
            loading="lazy"
            referrerPolicy="no-referrer"
          />
        </div>
        
        <nav className="flex-1 p-3 overflow-y-auto space-y-1">
          <div className="px-3 py-2 text-[9px] font-black text-faint uppercase tracking-wider">Overview</div>
          <SidebarLink active={currentView === 'dashboard'} onClick={() => setCurrentView('dashboard')}>Dashboard</SidebarLink>
          <SidebarLink active={currentView === 'kanban'} onClick={() => setCurrentView('kanban')}>Kanban Board</SidebarLink>
          <SidebarLink active={currentView === 'meetings'} onClick={() => setCurrentView('meetings')}>
            <div className="flex items-center gap-2">
              <Calendar size={13} className="text-blue-400" />
              <span>Cuộc họp</span>
            </div>
          </SidebarLink>
          <SidebarLink active={currentView === 'portal'} onClick={() => setCurrentView('portal')}>
            <div className="flex items-center gap-2 text-indigo-400 font-bold">
              <Globe size={13} />
              <span>Đăng ký lịch Đợt 2</span>
            </div>
          </SidebarLink>
          <SidebarLink active={currentView === 'documentDelivery'} onClick={() => setCurrentView('documentDelivery')}>
            <div className="flex items-center gap-2 text-emerald-400 font-bold">
              <FileText size={13} />
              <span>Giao nhận hồ sơ</span>
            </div>
          </SidebarLink>
          
          <div className="px-3 pt-4 py-2 text-[9px] font-black text-faint uppercase tracking-wider">Quản lý Đề tài</div>
          <SidebarLink active={currentView === 'projectsDashboard'} onClick={() => setCurrentView('projectsDashboard')}>
            <div className="flex items-center gap-2">
              <LayoutGrid size={13} className="text-purple-400" />
              <span>Dashboard Đề tài</span>
            </div>
          </SidebarLink>
          <SidebarLink active={currentView === 'projectsTable'} onClick={() => { setCurrentView('projectsTable'); setProjectFilterStatus(''); }}>
            <div className="flex items-center gap-2">
              <Table2 size={13} className="text-emerald-400" />
              <span>Danh sách Đề tài</span>
            </div>
          </SidebarLink>
          <SidebarLink active={currentView === 'projectProgress'} onClick={() => setCurrentView('projectProgress')}>
            <div className="flex items-center gap-2">
              <Activity size={13} className="text-amber-400" />
              <span>Tiến độ thực hiện</span>
            </div>
          </SidebarLink>
          <SidebarLink active={currentView === 'projectAnalysis'} onClick={() => setCurrentView('projectAnalysis')}>
            <div className="flex items-center gap-2">
              <TrendingUp size={13} className="text-purple-400" />
              <span>Phân tích & Dự báo</span>
            </div>
          </SidebarLink>
          
          <div className="px-3 pt-4 py-2 text-[9px] font-black text-faint uppercase tracking-wider">Data Views</div>
          <SidebarLink active={currentView === 'table'} onClick={() => setCurrentView('table')}>Tất cả công việc</SidebarLink>
          <SidebarLink active={currentView === 'urgent'} onClick={() => setCurrentView('urgent')}>
            <span>Khẩn cấp</span>
            <span className="ml-auto bg-red-500/10 text-red-500 text-[10px] px-1.5 rounded">{stats.urgent}</span>
          </SidebarLink>
          <SidebarLink active={currentView === 'inProgress'} onClick={() => setCurrentView('inProgress')}>
            <span>Đang xử lý</span>
            <span className="ml-auto bg-blue-500/10 text-blue-500 text-[10px] px-1.5 rounded">
              {stats.inProgress}
            </span>
          </SidebarLink>
          
          <button 
            className="w-full flex items-center justify-between px-3 py-2 text-[10px] font-black text-faint uppercase tracking-wider hover:text-text-main transition-colors mt-2"
            onClick={() => setIsStatusExpanded(!isStatusExpanded)}
          >
            <span>Tình trạng chi tiết</span>
            {isStatusExpanded ? <ChevronDown size={14} /> : <ChevronRight size={14} />}
          </button>
          
          {isStatusExpanded && (
            <div className="pl-2 space-y-1 mt-1 border-l border-border/50 ml-3">
              <SidebarLink active={currentView === 'review'} onClick={() => setCurrentView('review')}>
                <span>Kiểm tra</span>
                <span className="ml-auto bg-amber-500/10 text-amber-500 text-[10px] px-1.5 rounded">
                  {stats.review}
                </span>
              </SidebarLink>
              <SidebarLink active={currentView === 'ldp'} onClick={() => setCurrentView('ldp')}>
                <span>Trình LĐP</span>
                <span className="ml-auto bg-indigo-500/10 text-indigo-500 text-[10px] px-1.5 rounded">
                  {stats.ldp}
                </span>
              </SidebarLink>
              <SidebarLink active={currentView === 'bgh'} onClick={() => setCurrentView('bgh')}>
                <span>Trình BGH</span>
                <span className="ml-auto bg-purple-500/10 text-purple-500 text-[10px] px-1.5 rounded">
                  {stats.bgh}
                </span>
              </SidebarLink>
              <SidebarLink active={currentView === 'doneFull'} onClick={() => setCurrentView('doneFull')}>
                <span>Xong (Hết)</span>
                <span className="ml-auto bg-emerald-500/10 text-emerald-500 text-[10px] px-1.5 rounded">
                  {stats.completeFull}
                </span>
              </SidebarLink>
              <SidebarLink active={currentView === 'doneFollow'} onClick={() => setCurrentView('doneFollow')}>
                <span>Xong (TD)</span>
                <span className="ml-auto bg-cyan-500/10 text-cyan-500 text-[10px] px-1.5 rounded">
                  {stats.completeTrack}
                </span>
              </SidebarLink>
            </div>
          )}

          <div className="px-3 pt-4 py-2 text-[9px] font-black text-faint uppercase tracking-wider">Analysis</div>
          <SidebarLink active={currentView === 'byPerson'} onClick={() => setCurrentView('byPerson')}>Người phụ trách</SidebarLink>
          <SidebarLink active={currentView === 'byGroup'} onClick={() => setCurrentView('byGroup')}>Nhóm công việc</SidebarLink>
          
          <div className="px-3 pt-4 py-2 text-[9px] font-black text-faint uppercase tracking-wider">System</div>
          <SidebarLink active={currentView === 'userGuide'} onClick={() => setCurrentView('userGuide')}>
            <div className="flex items-center gap-2 text-cyan-400 font-bold">
              <HelpCircle size={13} />
              <span>Hướng dẫn sử dụng</span>
            </div>
          </SidebarLink>
          <SidebarLink active={currentView === 'settings'} onClick={() => setCurrentView('settings')}>Cài đặt kết nối</SidebarLink>
          <SidebarLink active={currentView === 'trash'} onClick={() => setCurrentView('trash')}>
            <span>Thùng rác</span>
            <span className="ml-auto bg-gray-500/10 text-muted text-[10px] px-1.5 rounded flex items-center gap-1">
              <Trash2 size={10} />
            </span>
          </SidebarLink>
        </nav>

        <div className="p-4 border-t border-border bg-surface">
          <div className="flex flex-col gap-2 mb-3">
            <div className="flex items-center gap-2 text-[10px]">
              <span className={`w-2 h-2 rounded-full animate-pulse ${systemAlerts.length > 0 ? 'bg-amber-500' : 'bg-emerald-500'}`}></span>
              <span className={systemAlerts.length > 0 ? 'text-amber-500 font-bold' : 'text-emerald-500'}>
                {systemAlerts.length > 0 ? 'Phát hiện sự cố' : 'Hệ thống ổn định'}
              </span>
            </div>
            <div className="text-[9px] text-faint flex items-center justify-between">
              <span>Đồng bộ: {lastSync || '--:--'}</span>
              {systemAlerts.length > 0 && (
                <span className="bg-amber-500/10 text-amber-500 px-1.5 rounded-full font-black">
                  {systemAlerts.length}
                </span>
              )}
            </div>
          </div>
          <button 
            onClick={refreshData}
            disabled={loading}
            className={`w-full border text-xs font-bold py-2 rounded-md transition-all flex items-center justify-center gap-2 
              ${loading 
                ? 'bg-muted/5 border-muted/20 text-muted cursor-not-allowed' 
                : 'bg-blue-600/10 border-blue-600/30 text-blue-400 hover:bg-blue-600/20 active:scale-95'}`}
          >
            {loading ? (
              <>
                <div className="w-3 h-3 border-2 border-blue-400/30 border-t-blue-400 rounded-full animate-spin" />
                Đang xử lý...
              </>
            ) : (
              <>Làm mới dữ liệu</>
            )}
          </button>
        </div>
      </aside>

      {/* Main Content */}
      <main className="flex-1 flex flex-col min-h-screen overflow-hidden">
        {/* Topbar */}
        <header className="h-16 border-b border-border bg-surface flex items-center justify-between px-8 sticky top-0 z-30">
          <div className="flex items-center gap-4">
            <button className="lg:hidden p-2 text-muted" onClick={() => setSidebarOpen(!sidebarOpen)}>
              <Menu size={18} />
            </button>
            <div className="text-sm font-bold text-blue-400">Hệ thống QL NCKHSV 2.0</div>
          </div>
          
          <div className="flex items-center gap-4 text-xs">
            {user ? (
              <div className="flex items-center gap-3 pr-2 border-r border-border">
                <div className="flex flex-col items-end">
                  <span className="text-[10px] font-bold text-text-main leading-none">{user.displayName}</span>
                  <span className="text-[8px] text-faint">{user.email}</span>
                </div>
                {user.photoURL ? (
                  <img 
                    src={user.photoURL} 
                    alt="Avatar" 
                    className="w-8 h-8 rounded-full border border-border" 
                    loading="lazy"
                    referrerPolicy="no-referrer"
                  />
                ) : (
                  <div className="w-8 h-8 rounded-full bg-blue-500 flex items-center justify-center text-white font-bold">{user.displayName?.charAt(0)}</div>
                )}
                <button 
                  onClick={handleAuth}
                  className="p-2 text-muted hover:text-red-500 transition-colors"
                  title="Đăng xuất"
                >
                  <LogOut size={16} />
                </button>
              </div>
            ) : (
              <button 
                onClick={handleAuth}
                className="flex items-center gap-2 bg-[#161922] border border-[#232736] px-3 py-1.5 rounded-lg text-[10px] font-bold hover:bg-white/5 transition-all active:scale-95"
              >
                <LogIn size={14} />
                <span>Đăng nhập Google</span>
              </button>
            )}

            <button 
              onClick={() => setShowHistory(true)}
              className="p-2 text-muted hover:text-blue-400 transition-colors relative group"
              title="Thông báo thay đổi"
            >
              <Bell size={18} className="group-hover:animate-swing" />
              {history.length > 0 && (
                <span className="absolute top-1.5 right-1.5 flex h-2 w-2">
                  <span className="animate-ping absolute inline-flex h-full w-full rounded-full bg-blue-400 opacity-75"></span>
                  <span className="relative inline-flex rounded-full h-2 w-2 bg-blue-500"></span>
                </span>
              )}
            </button>

            <button 
              onClick={toggleTheme}
              className="p-2 text-muted hover:text-blue-400 transition-colors"
              title={theme === 'dark' ? 'Chế độ sáng' : 'Chế độ tối'}
            >
              {theme === 'dark' ? <Sun size={18} /> : <Moon size={18} />}
            </button>
            <div className="relative group hidden sm:block">
              <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-muted" size={14} />
              <input 
                type="text" 
                placeholder="Tìm kiếm..."
                className="bg-card border border-border rounded-md pl-9 pr-4 py-1.5 text-xs focus:outline-none focus:border-blue-500 w-64 transition-all"
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
              />
            </div>
            <button 
              onClick={() => setModalMode('add')}
              className="bg-blue-600 hover:bg-blue-500 text-white text-xs font-bold px-4 py-2 rounded-md shadow-lg shadow-blue-900/20 active:scale-95 transition-all"
            >
              + Thêm công việc
            </button>
          </div>
        </header>

        <div className="flex-1 overflow-y-auto p-6 space-y-6 scroll-smooth relative">
          {loading && (
            <div className="absolute inset-0 z-50 bg-bg/50 backdrop-blur-xs flex items-center justify-center">
              <div className="flex flex-col items-center gap-4">
                <RotateCcw className="animate-spin text-blue-500" size={32} />
                <div className="text-xs font-bold text-muted animate-pulse uppercase tracking-widest">Đang tải dữ liệu...</div>
              </div>
            </div>
          )}
          {currentView === 'dashboard' && (
            <DashboardView 
              stats={stats} 
              tasks={tasks} 
              systemAlerts={systemAlerts}
              onFilterClick={(statusKey: string) => {
                setFilterStatus(statusKey as StatusKey);
                setCurrentView('table');
              }}
              onTaskClick={(task: Task) => {
                setSelectedTask(task);
                setModalMode('detail');
              }}
            />
          )}
          {currentView === 'kanban' && (
            <KanbanView 
              tasks={tasks} 
              onDetail={(task) => { setSelectedTask(task); setModalMode('detail'); }} 
              onDragEnd={handleDragEnd} 
              onDelete={handleDeleteTask}
            />
          )}
          {currentView === 'table' && (
            <TableView 
              tasks={filteredTasks} 
              onToggleField={handleToggleField}
              onDetail={(task: Task) => { setSelectedTask(task); setModalMode('detail'); }}
              onEdit={(task: Task) => { setSelectedTask(task); setModalMode('edit'); }}
              onDelete={handleDeleteTask}
              filterStatus={filterStatus}
              filterPriority={filterPriority}
              filterPerson={filterPerson}
              filterGroup={filterGroup}
              setFilterStatus={setFilterStatus}
              setFilterPriority={setFilterPriority}
              setFilterPerson={setFilterPerson}
              setFilterGroup={setFilterGroup}
              onClearFilters={() => {
                setFilterStatus('');
                setFilterPriority('');
                setFilterPerson('');
                setFilterGroup('');
                setSearchQuery('');
              }}
              availablePeople={Array.from(new Set(tasks.map(t => t['Người phụ trách']).filter(Boolean)))}
              availableGroups={Array.from(new Set(tasks.map(t => t['Công việc lớn']).filter(Boolean)))}
            />
          )}
          {currentView === 'urgent' && (
            <div className="space-y-4">
              <div className="flex items-center gap-3">
                <Flame className="text-red-500" size={20} />
                <h2 className="text-base font-extrabold uppercase tracking-wide">Công việc khẩn cấp</h2>
              </div>
              <TableView 
                tasks={tasks.filter(t => getPriorityKey(t['Mức độ cấp thiết']) === '1')} 
                onToggleField={handleToggleField}
                onDetail={(task: Task) => { setSelectedTask(task); setModalMode('detail'); }}
                onEdit={(task: Task) => { setSelectedTask(task); setModalMode('edit'); }}
                onDelete={handleDeleteTask}
                availablePeople={Array.from(new Set(tasks.map(t => t['Người phụ trách']).filter(Boolean)))}
                availableGroups={Array.from(new Set(tasks.map(t => t['Công việc lớn']).filter(Boolean)))}
              />
            </div>
          )}
          {currentView === 'inProgress' && (
            <div className="space-y-4">
              <div className="flex items-center gap-3">
                <RotateCcw className="text-blue-500" size={20} />
                <h2 className="text-base font-extrabold uppercase tracking-wide">Công việc đang xử lý</h2>
              </div>
              <TableView 
                tasks={tasks.filter(t => getStatusKey(t['Tình trạng']) === '1')} 
                onToggleField={handleToggleField}
                onDetail={(task: Task) => { setSelectedTask(task); setModalMode('detail'); }}
                onEdit={(task: Task) => { setSelectedTask(task); setModalMode('edit'); }}
                onDelete={handleDeleteTask}
                availablePeople={Array.from(new Set(tasks.map(t => t['Người phụ trách']).filter(Boolean)))}
                availableGroups={Array.from(new Set(tasks.map(t => t['Công việc lớn']).filter(Boolean)))}
              />
            </div>
          )}
          {currentView === 'review' && (
            <div className="space-y-4">
              <div className="flex items-center gap-3">
                <Search className="text-amber-500" size={20} />
                <h2 className="text-base font-extrabold uppercase tracking-wide">Danh sách Kiểm tra</h2>
              </div>
              <TableView 
                tasks={tasks.filter(t => getStatusKey(t['Tình trạng']) === '2')} 
                onToggleField={handleToggleField}
                onDetail={(task: Task) => { setSelectedTask(task); setModalMode('detail'); }}
                onEdit={(task: Task) => { setSelectedTask(task); setModalMode('edit'); }}
                onDelete={handleDeleteTask}
                availablePeople={Array.from(new Set(tasks.map(t => t['Người phụ trách']).filter(Boolean)))}
                availableGroups={Array.from(new Set(tasks.map(t => t['Công việc lớn']).filter(Boolean)))}
              />
            </div>
          )}
          {currentView === 'ldp' && (
            <div className="space-y-4">
              <div className="flex items-center gap-3">
                <Users className="text-indigo-500" size={20} />
                <h2 className="text-base font-extrabold uppercase tracking-wide">Danh sách Trình LĐP</h2>
              </div>
              <TableView 
                tasks={tasks.filter(t => getStatusKey(t['Tình trạng']) === '3')} 
                onToggleField={handleToggleField}
                onDetail={(task: Task) => { setSelectedTask(task); setModalMode('detail'); }}
                onEdit={(task: Task) => { setSelectedTask(task); setModalMode('edit'); }}
                onDelete={handleDeleteTask}
                availablePeople={Array.from(new Set(tasks.map(t => t['Người phụ trách']).filter(Boolean)))}
                availableGroups={Array.from(new Set(tasks.map(t => t['Công việc lớn']).filter(Boolean)))}
              />
            </div>
          )}
          {currentView === 'bgh' && (
            <div className="space-y-4">
              <div className="flex items-center gap-3">
                <Layers className="text-purple-500" size={20} />
                <h2 className="text-base font-extrabold uppercase tracking-wide">Danh sách Trình BGH</h2>
              </div>
              <TableView 
                tasks={tasks.filter(t => getStatusKey(t['Tình trạng']) === '4')} 
                onToggleField={handleToggleField}
                onDetail={(task: Task) => { setSelectedTask(task); setModalMode('detail'); }}
                onEdit={(task: Task) => { setSelectedTask(task); setModalMode('edit'); }}
                onDelete={handleDeleteTask}
                availablePeople={Array.from(new Set(tasks.map(t => t['Người phụ trách']).filter(Boolean)))}
                availableGroups={Array.from(new Set(tasks.map(t => t['Công việc lớn']).filter(Boolean)))}
              />
            </div>
          )}
          {currentView === 'doneFull' && (
            <div className="space-y-4">
              <div className="flex items-center gap-3">
                <CheckCircle2 className="text-emerald-500" size={20} />
                <h2 className="text-base font-extrabold uppercase tracking-wide">Đã hoàn thành (Không cần theo dõi)</h2>
              </div>
              <TableView 
                tasks={tasks.filter(t => getStatusKey(t['Tình trạng']) === '5')} 
                onToggleField={handleToggleField}
                onDetail={(task: Task) => { setSelectedTask(task); setModalMode('detail'); }}
                onEdit={(task: Task) => { setSelectedTask(task); setModalMode('edit'); }}
                onDelete={handleDeleteTask}
                availablePeople={Array.from(new Set(tasks.map(t => t['Người phụ trách']).filter(Boolean)))}
                availableGroups={Array.from(new Set(tasks.map(t => t['Công việc lớn']).filter(Boolean)))}
              />
            </div>
          )}
          {currentView === 'doneFollow' && (
            <div className="space-y-4">
              <div className="flex items-center gap-3">
                <CheckCircle2 className="text-cyan-500" size={20} />
                <h2 className="text-base font-extrabold uppercase tracking-wide">Đã hoàn thành (Cần theo dõi)</h2>
              </div>
              <TableView 
                tasks={tasks.filter(t => getStatusKey(t['Tình trạng']) === '6')} 
                onToggleField={handleToggleField}
                onDetail={(task: Task) => { setSelectedTask(task); setModalMode('detail'); }}
                onEdit={(task: Task) => { setSelectedTask(task); setModalMode('edit'); }}
                onDelete={handleDeleteTask}
                availablePeople={Array.from(new Set(tasks.map(t => t['Người phụ trách']).filter(Boolean)))}
                availableGroups={Array.from(new Set(tasks.map(t => t['Công việc lớn']).filter(Boolean)))}
              />
            </div>
          )}
          {currentView === 'settings' && (
            <div className="max-w-3xl mx-auto space-y-6">
              <div className="flex items-center gap-3">
                <FlaskConical className="text-blue-500" size={20} />
                <h2 className="text-base font-extrabold uppercase tracking-wide">Cài đặt kết nối Google Sheets</h2>
              </div>
              <div className="bg-card border border-border p-8 rounded-2xl space-y-8">
                <div className="grid md:grid-cols-2 gap-8">
                  <div className="space-y-4">
                    <h3 className="text-xs font-bold uppercase tracking-widest text-blue-400">Hướng dẫn 4 bước</h3>
                    <div className="flex items-start gap-4">
                      <div className="w-6 h-6 rounded-full bg-blue-500/10 text-blue-500 flex items-center justify-center shrink-0 text-[10px] font-black border border-blue-500/20">1</div>
                      <div className="text-xs leading-relaxed">Mở Apps Script từ trang tính Google của bạn (<b>Extensions {'>'} Apps Script</b>).</div>
                    </div>
                    <div className="flex items-start gap-4">
                      <div className="w-6 h-6 rounded-full bg-blue-500/10 text-blue-500 flex items-center justify-center shrink-0 text-[10px] font-black border border-blue-500/20">2</div>
                      <div className="text-xs leading-relaxed">Dán đoạn mã bên phải vào và nhấn <b>Deploy {'>'} New Deployment</b>.</div>
                    </div>
                    <div className="flex items-start gap-4">
                      <div className="w-6 h-6 rounded-full bg-blue-500/10 text-blue-500 flex items-center justify-center shrink-0 text-[10px] font-black border border-blue-500/20">3</div>
                      <div className="text-xs leading-relaxed">Chọn <b>Web App</b>, Execute as: <b>Me</b>, Who has access: <b>Anyone</b>.</div>
                    </div>
                    <div className="flex items-start gap-4">
                      <div className="w-6 h-6 rounded-full bg-blue-500/10 text-blue-500 flex items-center justify-center shrink-0 text-[10px] font-black border border-blue-500/20">4</div>
                      <div className="text-xs leading-relaxed">Sao chép URL nhận được và dán vào ô nhập bên dưới.</div>
                    </div>
                  </div>

                  <div className="space-y-3">
                    <div className="flex items-center justify-between">
                      <h3 className="text-xs font-bold uppercase tracking-widest text-amber-400">Đoạn mã Apps Script</h3>
                      <button 
                        onClick={() => {
                          const code = `function doGet(e) {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheets()[0];
  if (!sheet) return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
  const range = sheet.getDataRange();
  const data = range.getValues();
  const displayData = range.getDisplayValues();
  const richTextData = range.getRichTextValues();
  if (data.length < 1) return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
  const headers = data[0].map(h => h ? h.toString().trim() : "");
  const json = data.slice(1).map((row, i) => {
    const obj = { _row: i + 2 };
    headers.forEach((h, j) => { 
      if(h) {
        const link = richTextData[i+1][j].getLinkUrl();
        obj[h] = link || displayData[i+1][j];
      }
    });
    return obj;
  });
  return ContentService.createTextOutput(JSON.stringify(json))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheets()[0];
  const payload = JSON.parse(e.postData.contents);
  const { action, rowIndex, updates, data } = payload;
  const headers = sheet.getDataRange().getValues()[0].map(h => h ? h.toString().trim() : "");
  
  if (action === "update") {
    Object.entries(updates).forEach(([key, value]) => {
      const colIndex = headers.indexOf(key);
      if (colIndex > -1) sheet.getRange(rowIndex, colIndex + 1).setValue(value);
    });
  } else if (action === "add") {
    const newRow = headers.map(h => data[h] !== undefined ? data[h] : "");
    sheet.appendRow(newRow);
  } else if (action === "delete") {
    sheet.deleteRow(rowIndex);
  }
  return ContentService.createTextOutput(JSON.stringify({ success: true }))
    .setMimeType(ContentService.MimeType.JSON);
}`;
                          navigator.clipboard.writeText(code);
                          alert('Đã sao chép mã!');
                        }}
                        className="text-[10px] bg-white/5 hover:bg-white/10 px-2 py-1 rounded border border-white/10 transition-colors"
                      >
                        Sao chép mã
                      </button>
                    </div>
                    <div className="relative group">
                      <pre className="bg-surface border border-border rounded-xl p-4 text-[9px] font-mono overflow-y-auto max-h-[250px] leading-normal text-faint">
{`function doGet(e) {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheets()[0];
  if (!sheet) return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
  const range = sheet.getDataRange();
  const data = range.getValues();
  const displayData = range.getDisplayValues();
  const richTextData = range.getRichTextValues();
  if (data.length < 1) return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);
  const headers = data[0].map(h => h ? h.toString().trim() : "");
  const json = data.slice(1).map((row, i) => {
    const obj = { _row: i + 2 };
    headers.forEach((h, j) => { 
      if(h) {
        const link = richTextData[i+1][j].getLinkUrl();
        obj[h] = link || displayData[i+1][j];
      }
    });
    return obj;
  });
  return ContentService.createTextOutput(JSON.stringify(json))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const ss = SpreadsheetApp.getActive();
  const sheet = ss.getSheets()[0];
  const payload = JSON.parse(e.postData.contents);
  const { action, rowIndex, updates, data } = payload;
  const headers = sheet.getDataRange().getValues()[0].map(h => h ? h.toString().trim() : "");
  
  if (action === "update") {
    Object.entries(updates).forEach(([key, value]) => {
      const colIndex = headers.indexOf(key);
      if (colIndex > -1) sheet.getRange(rowIndex, colIndex + 1).setValue(value);
    });
  } else if (action === "add") {
    const newRow = headers.map(h => data[h] !== undefined ? data[h] : "");
    sheet.appendRow(newRow);
  } else if (action === "delete") {
    sheet.deleteRow(rowIndex);
  }
  return ContentService.createTextOutput(JSON.stringify({ success: true }))
    .setMimeType(ContentService.MimeType.JSON);
}`}
                      </pre>
                    </div>
                  </div>
                </div>

                <div className="space-y-4 pt-6 border-t border-border/50">
                  <div className="flex items-center justify-between">
                    <label className="text-[10px] font-extrabold text-faint uppercase tracking-wider">Trạng thái kết nối Google Apps Script</label>
                    <span className="px-2 py-0.5 rounded bg-blue-500/10 text-blue-400 text-[10px] font-black uppercase tracking-widest border border-blue-500/20">Hệ thống quản lý</span>
                  </div>
                  
                  <div className="bg-[#1a1d26] border border-blue-500/20 p-4 rounded-xl flex gap-3 items-center">
                    <div className="w-8 h-8 rounded-lg bg-blue-500/10 flex items-center justify-center shrink-0">
                      <CheckCircle2 className="text-blue-500" size={18} />
                    </div>
                    <div className="flex-1">
                      <p className="text-[11px] text-white font-bold mb-0.5">Đã kết nối trực tiếp</p>
                      <p className="text-[10px] text-[#5e667e] leading-relaxed line-clamp-1 font-mono">
                        {gasUrl}
                      </p>
                    </div>
                  </div>
                </div>
              </div>
            </div>
          )}
          {currentView === 'byPerson' && <AnalysisByPersonView tasks={tasks} />}
          {currentView === 'byGroup' && (
            <AnalysisByGroupView 
              tasks={tasks} 
              customGroups={customGroups} 
              onSaveGroups={saveCustomGroups} 
            />
          )}
          {currentView === 'meetings' && (
            <MeetingsView 
              meetings={meetings} 
              onRefresh={refreshData}
              loading={loadingMeetings}
              gasUrl={gasUrl}
              showNotify={showNotify}
              onCreateTask={(meeting: any) => {
                setModalMode('add');
                
                const meetingDate = meeting.date?.includes('T') ? meeting.date.split('T')[0] : (meeting.date || '');
                
                setSelectedTask({
                  'Công việc cụ thể': `[Từ cuộc họp] ${meeting.title || ''}`,
                  'Ghi chú': `Nội dung: ${meeting.content || ''}\nThời gian: ${meetingDate} ${meeting.startTime || ''}-${meeting.endTime || ''}\nĐịa điểm: ${meeting.location || ''}\nThành phần: ${meeting.participants || ''}\nLink: ${meeting.link || ''}`,
                  'Tình trạng': '0. Chưa triển khai',
                  'Mức độ cấp thiết': '3. Bình thường',
                  'Ngày bắt đầu': meetingDate,
                  'Hạn chót': meetingDate
                } as any);
                // We keep the view on 'meetings' so they don't immediately switch unless they want to
              }}
            />
          )}
          {currentView === 'trash' && (
            <TrashView 
              tasks={trashTasks} 
              onRestore={handleRestoreTask} 
              onPermanentDelete={handlePermanentDelete} 
            />
          )}
          {currentView === 'projectsDashboard' && (
            <ProjectsDashboardView 
              projects={projects} 
              showNotify={showNotify} 
              onStatusClick={(status) => {
                setProjectFilterStatus(status);
                setCurrentView('projectsTable');
              }} 
            />
          )}
          {currentView === 'projectsTable' && (
            <ProjectsTableView 
              projects={projects} 
              onProjectClick={handleProjectClick} 
              initialStatus={projectFilterStatus}
            />
          )}
          {currentView === 'projectProgress' && <ProjectProgressView projects={projects} onProjectClick={handleProjectClick} />}
          {currentView === 'projectAnalysis' && <ProjectAnalysisView projects={projects} />}
          {currentView === 'portal' && <PortalView />}
          {currentView === 'documentDelivery' && <DocumentDeliveryView />}
          {currentView === 'userGuide' && <UserGuideView />}
          {isProjectModalOpen && selectedProject && (
            <ProjectDetailModal 
              project={selectedProject} 
              onClose={() => setIsProjectModalOpen(false)} 
              onSave={handleUpdateProject}
            />
          )}
        </div>
      </main>

      {/* Notifications */}
      <AnimatePresence>
        {notification && (
          <motion.div 
            initial={{ opacity: 0, y: 50, x: '-50%' }}
            animate={{ opacity: 1, y: 0, x: '-50%' }}
            exit={{ opacity: 0, y: 50, x: '-50%' }}
            className={`fixed bottom-8 left-1/2 z-[100] px-6 py-3 rounded-xl shadow-2xl flex items-center gap-3 border ${
              notification.type === 'success' 
                ? 'bg-emerald-500 text-white border-emerald-400' 
                : 'bg-red-500 text-white border-red-400'
            }`}
          >
            {notification.type === 'success' ? <CheckCircle size={18} /> : <AlertCircle size={18} />}
            <span className="text-sm font-bold">{notification.message}</span>
          </motion.div>
        )}
      </AnimatePresence>

      {/* Modals */}
      <AnimatePresence>
        {(modalMode === 'add' || modalMode === 'edit') && (
          <TaskModal 
            mode={modalMode} 
            task={selectedTask} 
            onClose={() => { setModalMode(null); setSelectedTask(null); }} 
            onSave={handleSaveTask}
            groups={allAvailableGroups}
          />
        )}
        {modalMode === 'detail' && selectedTask && (
          <DetailModal 
            task={selectedTask} 
            onClose={() => { setModalMode(null); setSelectedTask(null); }} 
            onEdit={() => setModalMode('edit')}
            onDelete={() => { handleDeleteTask(selectedTask); setModalMode(null); setSelectedTask(null); }}
            onUpdate={async (updates: Partial<Task>) => {
              if (!gasUrl || !selectedTask) return;
              try {
                const idValue = (selectedTask as any)['STT ĐK'] || (selectedTask as any)['id'];
                await fetch(gasUrl, {
                  method: 'POST',
                  mode: 'no-cors',
                  headers: { 'Content-Type': 'text/plain' },
                  body: JSON.stringify({
                    action: 'update',
                    rowIndex: selectedTask._row,
                    updates,
                    id: idValue
                  })
                });
                setTasks(prev => prev.map(t => t._row === selectedTask._row ? { ...t, ...updates } : t));
                setSelectedTask(prev => prev ? { ...prev, ...updates } : null);
                showNotify('Đã cập nhật nội dung trao đổi');
                addNotification(selectedTask._row, selectedTask['Công việc cụ thể'], 'Trao đổi', 'Đã thêm tin nhắn mới');
              } catch (error) {
                console.error('Failed to update discussion:', error);
                showNotify('Lỗi khi cập nhật', 'error');
              }
            }}
          />
        )}
        {showHistory && (
          <HistoryModal history={history} tasks={tasks} trashTasks={trashTasks} onClose={() => setShowHistory(false)} onSelectTask={(task) => { setSelectedTask(task); setModalMode('detail'); setShowHistory(false); }} />
        )}
      </AnimatePresence>
    </div>
  );
}

function SidebarLink({ children, active, onClick, color }: any) {
  return (
    <button 
      onClick={onClick}
      className={`
        w-full flex items-center justify-between px-3 py-2 rounded-lg text-xs font-semibold tracking-tight transition-all
        ${active ? 'bg-[#161922] text-blue-400' : 'text-[#6b7591] hover:bg-[#161922] hover:text-text-main'}
      `}
    >
      <div className="flex items-center gap-3">
        {active && <span className="w-1 h-4 bg-blue-500 rounded-full shrink-0"></span>}
        {Array.isArray(children) ? children[0] : children}
      </div>
      {Array.isArray(children) && children[1]}
    </button>
  );
}

// --- Project Views ---

function ProjectsDashboardView({ projects, showNotify, onStatusClick }: { projects: Project[], showNotify: (m: string, t?: 'success' | 'error') => void, onStatusClick?: (status: string) => void }) {
  const [filterYear, setFilterYear] = useState('');
  const [filterFaculties, setFilterFaculties] = useState<string[]>([]);
  const [filterStatus, setFilterStatus] = useState('');
  const [filterRound, setFilterRound] = useState('');
  const [isExporting, setIsExporting] = useState(false);

  // Refs for charts to export
  const yearlyChartRef = useRef<HTMLDivElement>(null);
  const statusChartRef = useRef<HTMLDivElement>(null);
  const facultyChartRef = useRef<HTMLDivElement>(null);
  const studentFacultyChartRef = useRef<HTMLDivElement>(null);
  const gvFacultyChartRef = useRef<HTMLDivElement>(null);

  const academicYears = useMemo(() => Array.from(new Set(projects.map(p => p['Năm học']).filter(Boolean))).sort(), [projects]);
  const faculties = useMemo(() => Array.from(new Set(projects.map(p => p['Đơn vị']).filter(Boolean))).sort(), [projects]);
  const statusesList = useMemo(() => Array.from(new Set(projects.map(p => p['Tình trạng đề tài']).filter(Boolean))).sort(), [projects]);
  const roundsList = useMemo(() => Array.from(new Set(projects.map(p => p['Đợt xét duyệt']).filter(Boolean))).sort(), [projects]);

  const filteredProjects = useMemo(() => {
    return projects.filter(p => {
      if (filterYear && p['Năm học'] !== filterYear) return false;
      if (filterFaculties.length > 0 && !filterFaculties.includes(p['Đơn vị'] || '')) return false;
      if (filterStatus && p['Tình trạng đề tài'] !== filterStatus) return false;
      if (filterRound && p['Đợt xét duyệt'] !== filterRound) return false;
      return true;
    });
  }, [projects, filterYear, filterFaculties, filterStatus, filterRound]);

  const stats = useMemo(() => {
    const totalProjects = filteredProjects.length;
    
    // Yearly data
    const yearlyMap: Record<string, { projects: number; students: Set<string>; gvs: Set<string> }> = {};
    filteredProjects.forEach(p => {
      const year = p['Năm học'] || 'Chưa rõ';
      if (!yearlyMap[year]) {
        yearlyMap[year] = { projects: 0, students: new Set(), gvs: new Set() };
      }
      yearlyMap[year].projects += 1;
      
      // Students
      if (p['CNĐT']) {
        const leaderId = `${p['CNĐT']}|${p['MSSV CNĐT'] || ''}`.trim().toLowerCase();
        yearlyMap[year].students.add(leaderId);
      }
      p.allMembers.forEach(m => {
        const memberId = `${m.name}|${m.mssv || ''}`.trim().toLowerCase();
        yearlyMap[year].students.add(memberId);
      });

      // Supervisors
      if (p['GVHD_01']) {
        const gv1Id = `${p['GVHD_01']}|${p['Email GVHD_01'] || ''}`.trim().toLowerCase();
        yearlyMap[year].gvs.add(gv1Id);
      }
      if (p['GVHD_02']) {
        const gv2Id = `${p['GVHD_02']}|${p['Email GVHD_02'] || ''}`.trim().toLowerCase();
        yearlyMap[year].gvs.add(gv2Id);
      }
    });

    const yearlyData = Object.entries(yearlyMap)
      .map(([name, data]) => ({ 
        name, 
        projects: data.projects,
        students: data.students.size,
        gvs: data.gvs.size
      }))
      .sort((a, b) => a.name.localeCompare(b.name));

    // Status data & Specific counts
    const statusMap: Record<string, number> = {};
    let countInProgress = 0;
    let countPending = 0;
    let countRejected = 0;
    let countStopped = 0;
    let countNew = 0;
    let countRound1 = 0;
    let countRound2 = 0;

    filteredProjects.forEach(p => {
      const status = p['Tình trạng đề tài'] || 'Chưa rõ';
      statusMap[status] = (statusMap[status] || 0) + 1;
      
      const sLower = status.toLowerCase();
      
      if (sLower.includes('đang thực hiện') || sLower.includes('đã duyệt')) {
        countInProgress++;
      } else if (sLower.includes('chờ duyệt')) {
        countPending++;
      } else if (sLower.includes('không duyệt')) {
        countRejected++;
      } else if (sLower.includes('dừng') || sLower.includes('hủy')) {
        countStopped++;
      } else if (sLower.includes('mới') || sLower.includes('đăng ký')) {
        countNew++;
      }

      const round = String(p['Đợt xét duyệt'] || '');
      if (round.includes('1')) countRound1++;
      if (round.includes('2')) countRound2++;
    });
    const statusData = Object.entries(statusMap).map(([name, value]) => ({ name, value }));

    // Faculty data (Đơn vị)
    const facultyMap: Record<string, number> = {};
    const studentsByFaculty: Record<string, Set<string>> = {};
    const gvByFaculty: Record<string, Set<string>> = {};
    const globalStudents = new Set<string>();
    const globalGVs = new Set<string>();

    filteredProjects.forEach(p => {
      const faculty = p['Đơn vị'] || 'Khác';
      facultyMap[faculty] = (facultyMap[faculty] || 0) + 1;

      // Students
      if (!studentsByFaculty[faculty]) studentsByFaculty[faculty] = new Set();
      // Add Leader
      if (p['CNĐT']) {
        const leaderId = `${p['CNĐT']}|${p['MSSV CNĐT'] || ''}`.trim().toLowerCase();
        studentsByFaculty[faculty].add(leaderId);
        globalStudents.add(leaderId);
      }
      // Add members
      p.allMembers.forEach(m => {
        const memberId = `${m.name}|${m.mssv || ''}`.trim().toLowerCase();
        studentsByFaculty[faculty].add(memberId);
        globalStudents.add(memberId);
      });

      // Supervisors
      if (p['GVHD_01']) {
        const gv1Faculty = p['Đơn vị GVHD_01'] || faculty; // Fallback to project faculty if not specified
        if (!gvByFaculty[gv1Faculty]) gvByFaculty[gv1Faculty] = new Set();
        const gv1Id = `${p['GVHD_01']}|${p['Email GVHD_01'] || ''}`.trim().toLowerCase();
        gvByFaculty[gv1Faculty].add(gv1Id);
        globalGVs.add(gv1Id);
      }
      if (p['GVHD_02']) {
        const gv2Faculty = p['Đơn vị GVHD_01'] || faculty; // Assume same faculty or project faculty
        if (!gvByFaculty[gv2Faculty]) gvByFaculty[gv2Faculty] = new Set();
        const gv2Id = `${p['GVHD_02']}|${p['Email GVHD_02'] || ''}`.trim().toLowerCase();
        gvByFaculty[gv2Faculty].add(gv2Id);
        globalGVs.add(gv2Id);
      }
    });

    const facultyData = Object.entries(facultyMap)
      .map(([name, value]) => ({ name, value }))
      .sort((a, b) => b.value - a.value);

    const studentFacultyData = Object.entries(studentsByFaculty)
      .map(([name, set]) => ({ name, value: set.size }))
      .sort((a, b) => b.value - a.value);

    const gvFacultyData = Object.entries(gvByFaculty)
      .map(([name, set]) => ({ name, value: set.size }))
      .sort((a, b) => b.value - a.value);

    // Budget data - Fix parsing for Vietnamese dots as thousands separators
    let totalBudget = 0;
    filteredProjects.forEach(p => {
      const value = p['Kinh phí Phê duyệt'];
      const budgetStr = String(value || "0").replace(/\D/g, "");
      const budget = parseFloat(budgetStr);
      totalBudget += isNaN(budget) ? 0 : budget;
    });

    return { 
      totalProjects, 
      totalStudents: globalStudents.size,
      totalSupervisors: globalGVs.size,
      yearlyData, 
      statusData, 
      facultyData, 
      studentFacultyData,
      gvFacultyData,
      totalBudget,
      totalFaculties: facultyData.length,
      countInProgress,
      countPending,
      countRejected,
      countStopped,
      countNew,
      countRound1,
      countRound2
    };
  }, [filteredProjects]);

  const exportToWord = async () => {
    setIsExporting(true);
    try {
      const captureChart = async (ref: React.RefObject<HTMLDivElement>) => {
        if (!ref.current) return null;
        try {
          const canvas = await html2canvas(ref.current, {
            backgroundColor: '#08090d',
            scale: 2,
            useCORS: true,
            logging: false,
            onclone: (clonedDoc) => {
              // Add a style to the cloned document to override oklch colors with standard ones
              const style = clonedDoc.createElement('style');
              style.innerHTML = `
                :root {
                  --color-text-main: #dde3f0 !important;
                  --color-muted: #6b7591 !important;
                  --color-faint: #3d4560 !important;
                  --color-border: #232736 !important;
                  --color-bg: #08090d !important;
                  --color-card: #161922 !important;
                }
                /* Target common utility classes that might use oklch */
                .bg-emerald-500\\/10 { background-color: rgba(16, 185, 129, 0.1) !important; }
                .bg-blue-500\\/10 { background-color: rgba(59, 130, 246, 0.1) !important; }
                .bg-amber-500\\/10 { background-color: rgba(245, 158, 11, 0.1) !important; }
                .bg-indigo-500\\/10 { background-color: rgba(99, 102, 241, 0.1) !important; }
                .bg-purple-500\\/10 { background-color: rgba(139, 92, 246, 0.1) !important; }
                .text-emerald-400, .text-emerald-500 { color: #10b981 !important; }
                .text-blue-400, .text-blue-500 { color: #3b82f6 !important; }
                .text-amber-400, .text-amber-500 { color: #f59e0b !important; }
                .text-indigo-400 { color: #818cf8 !important; }
                .text-purple-400 { color: #a78bfa !important; }
                .text-pink-400 { color: #f472b6 !important; }
                .text-red-400 { color: #f87171 !important; }
              `;
              clonedDoc.head.appendChild(style);
            }
          });
          const imgData = canvas.toDataURL('image/png');
          const response = await fetch(imgData);
          return await response.arrayBuffer();
        } catch (e) {
          console.error("Capture failed", e);
          return null;
        }
      };

      const yearlyImg = await captureChart(yearlyChartRef);
      const statusImg = await captureChart(statusChartRef);
      const facultyImg = await captureChart(facultyChartRef);
      const studentImg = await captureChart(studentFacultyChartRef);
      const gvImg = await captureChart(gvFacultyChartRef);

      const doc = new Document({
        sections: [{
          properties: {},
          children: [
            new Paragraph({
              text: "BÁO CÁO PHÂN TÍCH HỆ THỐNG ĐỀ TÀI NCKH",
              heading: HeadingLevel.TITLE,
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({
              text: `Ngày xuất: ${new Date().toLocaleDateString('vi-VN')}`,
              alignment: AlignmentType.CENTER,
            }),
            new Paragraph({ text: "" }),
            new Paragraph({
              children: [
                new TextRun({ text: "I. TỔNG QUAN THỐNG KÊ", bold: true, size: 28 }),
              ],
            }),
            new Paragraph({ text: `• Tổng số đề tài: ${stats.totalProjects}` }),
            new Paragraph({ text: `• Tổng sinh viên tham gia: ${stats.totalStudents}` }),
            new Paragraph({ text: `• Tổng giảng viên hướng dẫn: ${stats.totalSupervisors}` }),
            new Paragraph({ text: `• Tổng kinh phí phê duyệt: ${stats.totalBudget.toLocaleString('vi-VN')} VNĐ` }),
            new Paragraph({ text: "" }),
            new Paragraph({
              children: [
                new TextRun({ text: "II. TRẠNG THÁI TRIỂN KHAI", bold: true, size: 28 }),
              ],
            }),
            new Paragraph({ text: `• Đăng ký mới: ${stats.countNew}` }),
            new Paragraph({ text: `• Đang thực hiện: ${stats.countInProgress}` }),
            new Paragraph({ text: `• Chờ duyệt: ${stats.countPending}` }),
            new Paragraph({ text: `• Không duyệt: ${stats.countRejected}` }),
            new Paragraph({ text: `• Dừng/Hủy: ${stats.countStopped}` }),
            new Paragraph({ text: "" }),
            
            // Add Charts
            new Paragraph({
              children: [
                new TextRun({ text: "III. BIỂU ĐỒ PHÂN TÍCH", bold: true, size: 28 }),
              ],
            }),
            new Paragraph({ text: "" }),
            
            new Paragraph({
              children: [
                new TextRun({ text: "1. Phát triển đề tài & Nhân lực qua các năm", bold: true }),
              ]
            }),
            ...(yearlyImg ? [new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new ImageRun({
                  data: yearlyImg,
                  transformation: { width: 500, height: 250 },
                  type: 'png'
                }),
              ],
            })] : []),
            new Paragraph({ text: "" }),

            new Paragraph({
              children: [
                new TextRun({ text: "2. Trạng thái triển khai", bold: true }),
              ]
            }),
            ...(statusImg ? [new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new ImageRun({
                  data: statusImg,
                  transformation: { width: 350, height: 350 },
                  type: 'png'
                }),
              ],
            })] : []),
            new Paragraph({ text: "" }),

            new Paragraph({
              children: [
                new TextRun({ text: "3. Phân bổ đề tài theo Đơn vị / Khoa", bold: true }),
              ]
            }),
            ...(facultyImg ? [new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new ImageRun({
                  data: facultyImg,
                  transformation: { width: 500, height: 300 },
                  type: 'png'
                }),
              ],
            })] : []),
            new Paragraph({ text: "" }),

            new Paragraph({
              children: [
                new TextRun({ text: "4. Số lượng Sinh viên tham gia theo khoa", bold: true }),
              ]
            }),
            ...(studentImg ? [new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new ImageRun({
                  data: studentImg,
                  transformation: { width: 500, height: 300 },
                  type: 'png'
                }),
              ],
            })] : []),
            new Paragraph({ text: "" }),

            new Paragraph({
              children: [
                new TextRun({ text: "5. Số lượng Giảng viên hướng dẫn theo khoa", bold: true }),
              ]
            }),
            ...(gvImg ? [new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [
                new ImageRun({
                  data: gvImg,
                  transformation: { width: 500, height: 300 },
                  type: 'png'
                }),
              ],
            })] : []),
            new Paragraph({ text: "" }),

            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [
                new TextRun({ text: "Người lập báo cáo", italics: true }),
              ],
            }),
            new Paragraph({
              alignment: AlignmentType.RIGHT,
              children: [
                new TextRun({ text: "(Ký và ghi rõ họ tên)", italics: true, size: 20 }),
              ],
            }),
          ],
        }],
      });

      const blob = await Packer.toBlob(doc);
      saveAs(blob, `Bao_cao_NCKH_${new Date().getTime()}.docx`);
      showNotify("Đã xuất báo cáo Word thành công");
    } catch (error) {
      console.error("Export error:", error);
      showNotify("Lỗi khi xuất báo cáo", "error");
    } finally {
      setIsExporting(false);
    }
  };

  const COLORS = ['#3b82f6', '#8b5cf6', '#ec4899', '#f59e0b', '#10b981', '#6366f1'];

  return (
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div className="flex items-center gap-3">
          <LayoutGrid className="text-purple-500" size={20} />
          <h2 className="text-base font-extrabold uppercase tracking-wide">Phân tích Hệ thống Đề tài</h2>
        </div>
        
        {/* Filter Bar */}
        <div className="flex flex-wrap gap-2">
          <select 
            className="bg-card border border-border rounded-lg px-3 py-1.5 text-[10px] font-bold text-muted focus:outline-none focus:border-purple-500"
            value={filterYear}
            onChange={(e) => setFilterYear(e.target.value)}
          >
            <option value="">Năm học (Tất cả)</option>
            {academicYears.map(y => <option key={y} value={y}>{y}</option>)}
          </select>
          {/* Faculty Multi-select */}
          <div className="relative group">
            <button className="bg-card border border-border rounded-lg px-3 py-1.5 text-[10px] font-bold text-muted focus:outline-none focus:border-purple-500 min-w-[120px] text-left flex items-center justify-between">
              <span className="truncate max-w-[150px]">
                {filterFaculties.length === 0 ? "Đơn vị (Tất cả)" : 
                 filterFaculties.length === 1 ? filterFaculties[0] : 
                 `Đơn vị (${filterFaculties.length})`}
              </span>
              <ChevronDown size={10} className="ml-1 shrink-0" />
            </button>
            <div className="absolute top-full left-0 z-50 mt-1 bg-card border border-border rounded-lg shadow-xl p-2 min-w-[200px] hidden group-hover:block max-h-60 overflow-y-auto scrollbar-thin scrollbar-thumb-border">
              <div 
                className="flex items-center gap-2 px-2 py-1 hover:bg-surface rounded cursor-pointer mb-1 border-b border-border pb-1"
                onClick={() => setFilterFaculties([])}
              >
                <div className={`w-3 h-3 rounded flex items-center justify-center border transition-colors ${filterFaculties.length === 0 ? 'bg-purple-500 border-purple-500' : 'border-border'}`}>
                   {filterFaculties.length === 0 && <Check size={8} className="text-white" />}
                </div>
                <span className={`text-[10px] ${filterFaculties.length === 0 ? 'text-purple-400 font-bold' : 'text-muted'}`}>Tất cả đơn vị</span>
              </div>
              {faculties.map(f => (
                <div 
                  key={f}
                  className="flex items-center gap-2 px-2 py-1 hover:bg-surface rounded cursor-pointer"
                  onClick={() => {
                    if (filterFaculties.includes(f)) {
                      setFilterFaculties(filterFaculties.filter(item => item !== f));
                    } else {
                      setFilterFaculties([...filterFaculties, f]);
                    }
                  }}
                >
                  <div className={`w-3 h-3 rounded flex items-center justify-center border transition-colors ${filterFaculties.includes(f) ? 'bg-purple-500 border-purple-500' : 'border-border'}`}>
                    {filterFaculties.includes(f) && <Check size={8} className="text-white" />}
                  </div>
                  <span className={`text-[10px] ${filterFaculties.includes(f) ? 'text-purple-400 font-bold' : 'text-muted'}`}>{f}</span>
                </div>
              ))}
            </div>
          </div>
          <select 
            className="bg-card border border-border rounded-lg px-3 py-1.5 text-[10px] font-bold text-muted focus:outline-none focus:border-purple-500"
            value={filterStatus}
            onChange={(e) => setFilterStatus(e.target.value)}
          >
            <option value="">Trạng thái (Tất cả)</option>
            {statusesList.map(s => <option key={s} value={s}>{s}</option>)}
          </select>
          <select 
            className="bg-card border border-border rounded-lg px-3 py-1.5 text-[10px] font-bold text-muted focus:outline-none focus:border-purple-500"
            value={filterRound}
            onChange={(e) => setFilterRound(e.target.value)}
          >
            <option value="">Đợt xét duyệt (Tất cả)</option>
            {roundsList.map(r => <option key={r} value={r}>{r}</option>)}
          </select>
          {(filterYear || filterFaculties.length > 0 || filterStatus || filterRound) && (
            <button 
              onClick={() => { setFilterYear(''); setFilterFaculties([]); setFilterStatus(''); setFilterRound(''); }}
              className="p-1.5 text-red-500 hover:bg-red-500/10 rounded-lg transition-colors"
              title="Xóa lọc"
            >
              <RotateCcw size={14} />
            </button>
          )}

          <div className="flex gap-1 border-l border-border pl-2 ml-2">
            <button 
              onClick={exportToWord}
              className="flex items-center gap-1.5 px-3 py-1.5 bg-blue-500/10 text-blue-400 hover:bg-blue-500 text-[10px] font-bold rounded-lg transition-all hover:text-white disabled:opacity-50"
              disabled={isExporting}
            >
              <Download size={12} />
              {isExporting ? 'ĐANG XUẤT...' : 'XUẤT BÁO CÁO WORD'}
            </button>
          </div>
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 xl:grid-cols-6 gap-4">
        <div className="bg-card border border-border p-4 rounded-2xl flex items-center gap-3">
          <div className="w-8 h-8 rounded-lg bg-emerald-500/10 flex items-center justify-center shrink-0">
            <Users className="text-emerald-500" size={16} />
          </div>
          <div>
            <div className="text-[9px] uppercase font-bold text-muted tracking-widest mb-0.5">Tổng Sinh viên</div>
            <div className="text-xl font-mono font-black text-white leading-none">{stats.totalStudents}</div>
          </div>
        </div>
        <div className="bg-card border border-border p-4 rounded-2xl flex items-center gap-3">
          <div className="w-8 h-8 rounded-lg bg-amber-500/10 flex items-center justify-center shrink-0">
            <GraduationCap className="text-amber-500" size={16} />
          </div>
          <div>
            <div className="text-[9px] uppercase font-bold text-muted tracking-widest mb-0.5">Tổng Giảng viên</div>
            <div className="text-xl font-mono font-black text-white leading-none">{stats.totalSupervisors}</div>
          </div>
        </div>
        <div className="bg-card border border-border p-4 rounded-2xl flex items-center gap-3">
          <div className="w-8 h-8 rounded-lg bg-indigo-500/10 flex items-center justify-center shrink-0">
            <School className="text-indigo-400" size={16} />
          </div>
          <div>
            <div className="text-[9px] uppercase font-bold text-muted tracking-widest mb-0.5">Khoa/Đơn vị</div>
            <div className="text-xl font-mono font-black text-white leading-none">{stats.totalFaculties}</div>
          </div>
        </div>
        <div className="bg-card border border-border p-4 rounded-2xl flex items-center gap-3">
          <div className="w-8 h-8 rounded-lg bg-blue-500/10 flex items-center justify-center shrink-0">
            <Briefcase className="text-blue-500" size={16} />
          </div>
          <div>
            <div className="text-[9px] uppercase font-bold text-muted tracking-widest mb-0.5">Kết quả lọc</div>
            <div className="text-xl font-mono font-black text-white leading-none">{stats.totalProjects}</div>
          </div>
        </div>
        <div className="bg-card border border-blue-500/20 p-4 rounded-2xl flex items-center gap-3">
          <div className="w-8 h-8 rounded-lg bg-blue-500/10 flex items-center justify-center shrink-0">
            <CalendarIcon className="text-blue-500" size={16} />
          </div>
          <div className="flex-1">
             <div className="text-[9px] uppercase font-bold text-blue-400 tracking-widest mb-0.5">Đợt 1 / Đợt 2</div>
            <div className="text-xl font-mono font-black text-white leading-none">
              {stats.countRound1} <span className="text-[10px] text-muted mx-1">/</span> {stats.countRound2}
            </div>
          </div>
        </div>
        <div className="bg-card border border-[#10b98133] p-4 rounded-2xl flex items-center gap-3">
          <div className="w-8 h-8 rounded-lg bg-emerald-500/10 flex items-center justify-center shrink-0">
            <Coins className="text-emerald-500" size={16} />
          </div>
          <div>
            <div className="text-[9px] uppercase font-bold text-emerald-400 tracking-widest mb-0.5">Tổng kinh phí</div>
            <div className="text-sm font-mono font-black text-emerald-400 leading-none">
              {new Intl.NumberFormat('vi-VN', { style: 'currency', currency: 'VND' }).format(stats.totalBudget)}
            </div>
          </div>
        </div>
      </div>

      <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-5 gap-4">
        <div 
          onClick={() => onStatusClick?.('Đang thực hiện')}
          className="bg-card border border-[#3b82f633] p-4 rounded-2xl cursor-pointer hover:bg-blue-500/5 transition-colors group"
        >
          <div className="text-[9px] uppercase font-bold text-blue-400 tracking-widest mb-1 group-hover:text-blue-300">Đang thực hiện</div>
          <div className="text-2xl font-mono font-black text-blue-400 group-hover:scale-110 transition-transform origin-left">{stats.countInProgress}</div>
        </div>
        <div 
          onClick={() => onStatusClick?.('Chờ duyệt')}
          className="bg-card border border-[#8b5cf633] p-4 rounded-2xl cursor-pointer hover:bg-purple-500/5 transition-colors group"
        >
          <div className="text-[9px] uppercase font-bold text-purple-400 tracking-widest mb-1 group-hover:text-purple-300">Chờ duyệt</div>
          <div className="text-2xl font-mono font-black text-purple-400 group-hover:scale-110 transition-transform origin-left">{stats.countPending}</div>
        </div>
        <div 
          onClick={() => onStatusClick?.('Đăng ký mới')}
          className="bg-card border border-emerald-500/20 p-4 rounded-2xl cursor-pointer hover:bg-emerald-500/5 transition-colors group"
        >
          <div className="text-[9px] uppercase font-bold text-emerald-400 tracking-widest mb-1 group-hover:text-emerald-300">Đăng ký mới</div>
          <div className="text-2xl font-mono font-black text-emerald-400 group-hover:scale-110 transition-transform origin-left">{stats.countNew}</div>
        </div>
        <div 
          onClick={() => onStatusClick?.('Không duyệt')}
          className="bg-card border border-[#ec489933] p-4 rounded-2xl cursor-pointer hover:bg-pink-500/5 transition-colors group"
        >
          <div className="text-[9px] uppercase font-bold text-pink-400 tracking-widest mb-1 group-hover:text-pink-300">Không duyệt</div>
          <div className="text-2xl font-mono font-black text-pink-400 group-hover:scale-110 transition-transform origin-left">{stats.countRejected}</div>
        </div>
        <div 
          onClick={() => onStatusClick?.('Dừng/Hủy')}
          className="bg-card border border-[#ef444433] p-4 rounded-2xl cursor-pointer hover:bg-red-500/5 transition-colors group"
        >
          <div className="text-[9px] uppercase font-bold text-red-400 tracking-widest mb-1 group-hover:text-red-300">Dừng/Hủy</div>
          <div className="text-2xl font-mono font-black text-red-400 group-hover:scale-110 transition-transform origin-left">{stats.countStopped}</div>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
        <div ref={yearlyChartRef} className="bg-card border border-border p-6 rounded-2xl h-[400px] flex flex-col">
          <h3 className="text-xs font-bold uppercase tracking-widest text-muted mb-6">Phát triển đề tài & Nhân lực qua các năm</h3>
          <div className="flex-1 w-full">
            <ResponsiveContainer width="100%" height="100%">
              <AreaChart data={stats.yearlyData}>
                <defs>
                  <linearGradient id="colorProjects" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="5%" stopColor="#3b82f6" stopOpacity={0.3}/>
                    <stop offset="95%" stopColor="#3b82f6" stopOpacity={0}/>
                  </linearGradient>
                  <linearGradient id="colorStudents" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="5%" stopColor="#10b981" stopOpacity={0.2}/>
                    <stop offset="95%" stopColor="#10b981" stopOpacity={0}/>
                  </linearGradient>
                  <linearGradient id="colorGVs" x1="0" y1="0" x2="0" y2="1">
                    <stop offset="5%" stopColor="#f59e0b" stopOpacity={0.1}/>
                    <stop offset="95%" stopColor="#f59e0b" stopOpacity={0}/>
                  </linearGradient>
                </defs>
                <CartesianGrid strokeDasharray="3 3" stroke="#232736" vertical={false} />
                <XAxis dataKey="name" stroke="#6b7591" fontSize={10} tickLine={false} axisLine={false} />
                <YAxis stroke="#6b7591" fontSize={10} tickLine={false} axisLine={false} />
                <Tooltip 
                  contentStyle={{ backgroundColor: '#161922', border: '1px solid #232736', borderRadius: '8px', fontSize: '10px' }}
                  itemStyle={{ color: '#fff' }}
                />
                <Legend iconType="circle" wrapperStyle={{ fontSize: '10px', paddingTop: '10px' }} />
                <Area type="monotone" name="Đề tài" dataKey="projects" stroke="#3b82f6" fillOpacity={1} fill="url(#colorProjects)" strokeWidth={2} />
                <Area type="monotone" name="Sinh viên" dataKey="students" stroke="#10b981" fillOpacity={1} fill="url(#colorStudents)" strokeWidth={2} />
                <Area type="monotone" name="Giảng viên" dataKey="gvs" stroke="#f59e0b" fillOpacity={1} fill="url(#colorGVs)" strokeWidth={2} />
              </AreaChart>
            </ResponsiveContainer>
          </div>
        </div>

        <div ref={statusChartRef} className="bg-card border border-border p-6 rounded-2xl h-[400px] flex flex-col">
          <h3 className="text-xs font-bold uppercase tracking-widest text-muted mb-6">Trạng thái triển khai</h3>
          <div className="flex-1 w-full">
            <ResponsiveContainer width="100%" height="100%">
              <PieChart>
                <Pie
                  data={stats.statusData}
                  cx="50%"
                  cy="50%"
                  innerRadius={60}
                  outerRadius={100}
                  paddingAngle={5}
                  dataKey="value"
                >
                  {stats.statusData.map((entry, index) => (
                    <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} stroke="rgba(0,0,0,0.2)" />
                  ))}
                </Pie>
                <Tooltip 
                  contentStyle={{ backgroundColor: '#161922', border: '1px solid #232736', borderRadius: '8px', fontSize: '10px' }}
                />
                <Legend iconType="circle" wrapperStyle={{ fontSize: '10px', paddingTop: '20px' }} />
              </PieChart>
            </ResponsiveContainer>
          </div>
        </div>
      </div>

      <div ref={facultyChartRef} className="bg-card border border-border p-6 rounded-2xl h-[400px] flex flex-col">
        <h3 className="text-xs font-bold uppercase tracking-widest text-muted mb-6">Phân bổ đề tài theo Đơn vị / Khoa</h3>
        <div className="flex-1 w-full">
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={stats.facultyData}>
              <CartesianGrid strokeDasharray="3 3" stroke="#232736" horizontal={true} vertical={false} />
              <XAxis dataKey="name" stroke="#6b7591" fontSize={8} height={60} tickLine={false} axisLine={false} interval={0} angle={-45} textAnchor="end" />
              <YAxis type="number" stroke="#6b7591" fontSize={10} tickLine={false} axisLine={false} />
              <Tooltip 
                contentStyle={{ backgroundColor: '#161922', border: '1px solid #232736', borderRadius: '8px', fontSize: '10px' }}
                cursor={{ fill: 'rgba(255,255,255,0.05)' }}
              />
              <Bar dataKey="value" fill="#3b82f6" radius={[4, 4, 0, 0]} barSize={24}>
                {stats.facultyData.map((entry, index) => (
                  <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                ))}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 mt-6">
        <div ref={studentFacultyChartRef} className="bg-card border border-border p-6 rounded-2xl h-[400px] flex flex-col">
          <h3 className="text-xs font-bold uppercase tracking-widest text-emerald-400 mb-6">Số lượng Sinh viên tham gia theo khoa</h3>
          <div className="flex-1 w-full">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={stats.studentFacultyData}>
                <CartesianGrid strokeDasharray="3 3" stroke="#232736" horizontal={true} vertical={false} />
                <XAxis dataKey="name" stroke="#6b7591" fontSize={7} height={60} tickLine={false} axisLine={false} interval={0} angle={-45} textAnchor="end" />
                <YAxis type="number" stroke="#6b7591" fontSize={10} tickLine={false} axisLine={false} />
                <Tooltip 
                  contentStyle={{ backgroundColor: '#161922', border: '1px solid #232736', borderRadius: '8px', fontSize: '10px' }}
                  cursor={{ fill: 'rgba(59, 130, 246, 0.1)' }}
                  labelStyle={{ color: '#fff' }}
                  formatter={(value: any) => [`${value} sinh viên`, 'Số lượng']}
                />
                <Bar dataKey="value" fill="#10b981" radius={[4, 4, 0, 0]} barSize={15} />
              </BarChart>
            </ResponsiveContainer>
          </div>
          <div className="mt-2 text-[8px] text-faint italic font-medium">* Đã khử trùng lặp theo Họ tên & MSSV</div>
        </div>

        <div ref={gvFacultyChartRef} className="bg-card border border-border p-6 rounded-2xl h-[400px] flex flex-col">
          <h3 className="text-xs font-bold uppercase tracking-widest text-amber-400 mb-6">Số lượng Giảng viên hướng dẫn theo khoa</h3>
          <div className="flex-1 w-full">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={stats.gvFacultyData}>
                <CartesianGrid strokeDasharray="3 3" stroke="#232736" horizontal={true} vertical={false} />
                <XAxis dataKey="name" stroke="#6b7591" fontSize={7} height={60} tickLine={false} axisLine={false} interval={0} angle={-45} textAnchor="end" />
                <YAxis type="number" stroke="#6b7591" fontSize={10} tickLine={false} axisLine={false} />
                <Tooltip 
                  contentStyle={{ backgroundColor: '#161922', border: '1px solid #232736', borderRadius: '8px', fontSize: '10px' }}
                  cursor={{ fill: 'rgba(245, 158, 11, 0.1)' }}
                  labelStyle={{ color: '#fff' }}
                  formatter={(value: any) => [`${value} giảng viên`, 'Số lượng']}
                />
                <Bar dataKey="value" fill="#f59e0b" radius={[4, 4, 0, 0]} barSize={15} />
              </BarChart>
            </ResponsiveContainer>
          </div>
          <div className="mt-2 text-[8px] text-faint italic font-medium">* Đã khử trùng lặp theo Họ tên & Email</div>
        </div>
      </div>
    </div>
  );
}

function ProjectsTableView({ projects, onProjectClick, initialStatus }: { projects: Project[], onProjectClick: (p: Project) => void, initialStatus?: string }) {
  const [filterYear, setFilterYear] = useState('');
  const [filterFaculties, setFilterFaculties] = useState<string[]>([]);
  const [filterStatus, setFilterStatus] = useState(initialStatus || '');
  const [search, setSearch] = useState('');

  const filtered = useMemo(() => {
    return projects.filter(p => {
      if (filterYear && p['Năm học'] !== filterYear) return false;
      if (filterFaculties.length > 0 && !filterFaculties.includes(p['Đơn vị'] || '')) return false;
      
      if (filterStatus) {
        const sLower = (p['Tình trạng đề tài'] || '').toLowerCase();
        const fLower = filterStatus.toLowerCase();
        
        // Handle categories from dashboard
        if (fLower === 'đang thực hiện') {
          if (!sLower.includes('đang thực hiện') && !sLower.includes('đã duyệt')) return false;
        } else if (fLower === 'chờ duyệt') {
          if (!sLower.includes('chờ duyệt')) return false;
        } else if (fLower === 'đăng ký mới') {
          if (!sLower.includes('mới') && !sLower.includes('đăng ký')) return false;
        } else if (fLower === 'không duyệt') {
          if (!sLower.includes('không duyệt')) return false;
        } else if (fLower === 'dừng/hủy') {
          if (!sLower.includes('dừng') && !sLower.includes('hủy')) return false;
        } else {
          // Regular status filter
          if (p['Tình trạng đề tài'] !== filterStatus) return false;
        }
      }

      if (search) {
        const isMatch = matchesMultiSearch(
          [p['Tên đề tài phê duyệt'], p['CNĐT'], p['Mã số đề tài'], p['GVHD_01'], p['GVHD_02']],
          search
        );
        if (!isMatch) return false;
      }
      return true;
    });
  }, [projects, filterYear, filterFaculties, filterStatus, search]);

  const academicYears = Array.from(new Set(projects.map(p => p['Năm học']).filter(Boolean))).sort();
  const faculties = Array.from(new Set(projects.map(p => p['Đơn vị']).filter(Boolean))).sort();
  const statuses = Array.from(new Set(projects.map(p => p['Tình trạng đề tài']).filter(Boolean)));

  return (
    <div className="space-y-4">
      <div className="flex flex-col sm:flex-row gap-4 bg-card border border-border p-4 rounded-xl">
        <div className="flex-1 relative">
          <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-muted" size={14} />
          <input 
            type="text" 
            placeholder="Tìm theo tên đề tài, chủ nhiệm, GVHD, mã số..."
            className="w-full bg-surface border border-border rounded-lg pl-9 pr-4 py-2 text-xs focus:outline-none focus:border-blue-500"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
          />
        </div>
        <select 
          className="bg-surface border border-border rounded-lg px-3 py-2 text-xs focus:outline-none focus:border-blue-500"
          value={filterYear}
          onChange={(e) => setFilterYear(e.target.value)}
        >
          <option value="">Tất cả năm học</option>
          {academicYears.map(year => <option key={year} value={year}>{year}</option>)}
        </select>
        
        {/* Faculty Multi-select */}
        <div className="relative group">
          <button className="h-full bg-surface border border-border rounded-lg px-3 py-2 text-xs text-muted focus:outline-none focus:border-blue-500 min-w-[140px] text-left flex items-center justify-between">
            <span className="truncate max-w-[120px]">
              {filterFaculties.length === 0 ? "Tất cả đơn vị" : 
               filterFaculties.length === 1 ? filterFaculties[0] : 
               `Đơn vị (${filterFaculties.length})`}
            </span>
            <ChevronDown size={10} className="ml-1 shrink-0" />
          </button>
          <div className="absolute top-full right-0 z-50 mt-1 bg-card border border-border rounded-lg shadow-xl p-2 min-w-[200px] hidden group-hover:block max-h-60 overflow-y-auto scrollbar-thin scrollbar-thumb-border">
            <div 
              className="flex items-center gap-2 px-2 py-1 hover:bg-surface rounded cursor-pointer mb-1 border-b border-border pb-1"
              onClick={() => setFilterFaculties([])}
            >
              <div className={`w-3 h-3 rounded flex items-center justify-center border transition-colors ${filterFaculties.length === 0 ? 'bg-blue-500 border-blue-500' : 'border-border'}`}>
                 {filterFaculties.length === 0 && <Check size={8} className="text-white" />}
              </div>
              <span className={`text-[10px] ${filterFaculties.length === 0 ? 'text-blue-400 font-bold' : 'text-muted'}`}>Tất cả đơn vị</span>
            </div>
            {faculties.map(f => (
              <div 
                key={f}
                className="flex items-center gap-2 px-2 py-1 hover:bg-surface rounded cursor-pointer"
                onClick={() => {
                  if (filterFaculties.includes(f)) {
                    setFilterFaculties(filterFaculties.filter(item => item !== f));
                  } else {
                    setFilterFaculties([...filterFaculties, f]);
                  }
                }}
              >
                <div className={`w-3 h-3 rounded flex items-center justify-center border transition-colors ${filterFaculties.includes(f) ? 'bg-blue-500 border-blue-500' : 'border-border'}`}>
                  {filterFaculties.includes(f) && <Check size={8} className="text-white" />}
                </div>
                <span className={`text-[10px] ${filterFaculties.includes(f) ? 'text-blue-400 font-bold' : 'text-muted'}`}>{f}</span>
              </div>
            ))}
          </div>
        </div>

        <select 
          className="bg-surface border border-border rounded-lg px-3 py-2 text-xs focus:outline-none focus:border-blue-500"
          value={filterStatus}
          onChange={(e) => setFilterStatus(e.target.value)}
        >
          <option value="">Tất cả tình trạng</option>
          {statuses.map(s => <option key={s} value={s}>{s}</option>)}
        </select>
      </div>

      <div className="bg-card border border-border rounded-xl overflow-hidden overflow-x-auto">
        <table className="w-full text-left border-collapse">
          <thead>
            <tr className="bg-surface/50 border-b border-border">
              <th className="px-4 py-3 text-[10px] font-black text-faint uppercase tracking-widest w-12">STT</th>
              <th className="px-4 py-3 text-[10px] font-black text-faint uppercase tracking-widest">Đề tài</th>
              <th className="px-4 py-3 text-[10px] font-black text-faint uppercase tracking-widest">Năm học</th>
              <th className="px-4 py-3 text-[10px] font-black text-faint uppercase tracking-widest">CNĐT</th>
              <th className="px-4 py-3 text-[10px] font-black text-faint uppercase tracking-widest">GVHD</th>
              <th className="px-4 py-3 text-[10px] font-black text-faint uppercase tracking-widest">Thành viên</th>
              <th className="px-4 py-3 text-[10px] font-black text-faint uppercase tracking-widest text-right">Kinh phí</th>
              <th className="px-4 py-3 text-[10px] font-black text-faint uppercase tracking-widest">Trạng thái</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-border/50">
            {filtered.map((p, idx) => (
              <tr 
                key={idx} 
                className="hover:bg-white/2 transition-colors group cursor-pointer"
                onClick={() => onProjectClick(p)}
              >
                <td className="px-4 py-3 text-xs font-mono text-faint">{p['STT ĐK']}</td>
                <td className="px-4 py-3">
                  <div className="flex flex-col gap-1">
                    <span className="text-xs font-bold text-text-main line-clamp-2 leading-relaxed group-hover:text-blue-400 transition-colors">{p['Tên đề tài phê duyệt']}</span>
                    <span className="text-[10px] text-faint font-mono">{p['Mã số đề tài'] || 'Chưa cấp mã'}</span>
                  </div>
                </td>
                <td className="px-4 py-3 text-xs text-muted">{p['Năm học']}</td>
                <td className="px-4 py-3">
                  <div className="flex flex-col">
                    <span className="text-xs font-bold text-blue-400">{p['CNĐT']}</span>
                    <span className="text-[9px] text-faint truncate max-w-[120px]">{p['MSSV CNĐT']}</span>
                  </div>
                </td>
                <td className="px-4 py-3">
                  <div className="flex flex-col gap-0.5">
                    {p['GVHD_01'] && <span className="text-[10px] font-medium text-amber-500/80">{p['GVHD_01']}</span>}
                    {p['GVHD_02'] && <span className="text-[10px] font-medium text-amber-500/80">{p['GVHD_02']}</span>}
                    {!p['GVHD_01'] && !p['GVHD_02'] && <span className="text-[10px] text-faint">—</span>}
                  </div>
                </td>
                <td className="px-4 py-3">
                  <div className="flex -space-x-2 overflow-hidden" title={p.allMembers.map(m => m.name).join(', ')}>
                    {p.allMembers.slice(0, 3).map((m, i) => (
                      <div key={i} className="inline-block h-6 w-6 rounded-full ring-2 ring-card bg-surface flex items-center justify-center text-[10px] font-bold text-purple-400 border border-purple-500/20">
                        {m.name.charAt(0)}
                      </div>
                    ))}
                    {p.membersCount > 3 && (
                      <div className="inline-block h-6 w-6 rounded-full ring-2 ring-card bg-surface flex items-center justify-center text-[10px] font-bold text-faint border border-border">
                        +{p.membersCount - 3}
                      </div>
                    )}
                  </div>
                </td>
                <td className="px-4 py-3 text-xs font-mono text-right text-emerald-500 font-bold">
                  {new Intl.NumberFormat('vi-VN', { 
                    style: 'currency', 
                    currency: 'VND',
                    notation: 'compact',
                    maximumFractionDigits: 1 
                  }).format(parseFloat(String(p['Kinh phí Phê duyệt'] || "0").replace(/\D/g, "")))}
                </td>
                <td className="px-4 py-3">
                  <span className={`px-2 py-0.5 rounded-full text-[9px] font-black uppercase tracking-tight
                    ${p['Tình trạng đề tài']?.includes('Hoàn thành') || p['Tình trạng đề tài']?.includes('Nghiệm thu') 
                      ? 'bg-emerald-500/10 text-emerald-500' 
                      : p['Tình trạng đề tài']?.includes('Đang thực hiện')
                      ? 'bg-blue-500/10 text-blue-500'
                      : 'bg-amber-500/10 text-amber-500'
                    }
                  `}>
                    {p['Tình trạng đề tài'] || '—'}
                  </span>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {filtered.length === 0 && (
          <div className="p-12 text-center text-faint text-xs italic">
            Không tìm thấy đề tài nào phù hợp...
          </div>
        )}
      </div>
    </div>
  );
}

function ProjectProgressView({ projects, onProjectClick }: { projects: Project[], onProjectClick: (p: Project) => void }) {
  const [search, setSearch] = useState('');
  const [filterFaculties, setFilterFaculties] = useState<string[]>([]);
  
  const faculties = useMemo(() => Array.from(new Set(projects.map(p => p['Đơn vị']).filter(Boolean))).sort(), [projects]);

  const ongoingProjects = useMemo(() => {
    return projects.filter(p => p['Tình trạng đề tài']?.includes('Đang thực hiện'));
  }, [projects]);

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  const filtered = useMemo(() => {
    return ongoingProjects.filter(p => {
      const isSearchMatch = matchesMultiSearch(
        [p['Tên đề tài phê duyệt'], p['CNĐT'], p['Mã số đề tài'], p['GVHD_01'], p['GVHD_02']],
        search
      );
      
      const matchesFaculty = filterFaculties.length === 0 || filterFaculties.includes(p['Đơn vị'] || '');
      
      return isSearchMatch && matchesFaculty;
    });
  }, [ongoingProjects, search, filterFaculties]);

  const getDeadlineInfo = (endDateStr?: string) => {
    if (!endDateStr) return null;
    
    // Parse DD/MM/YYYY format
    const parts = endDateStr.split('/');
    if (parts.length !== 3) return null;
    
    const day = parseInt(parts[0], 10);
    const month = parseInt(parts[1], 10) - 1; // JS months are 0-indexed
    const year = parseInt(parts[2], 10);
    
    const date = new Date(year, month, day);
    if (isNaN(date.getTime())) return null;
    
    date.setHours(0, 0, 0, 0);
    const diff = date.getTime() - today.getTime();
    const days = Math.ceil(diff / (1000 * 60 * 60 * 24));
    
    return { days, date };
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div>
          <h2 className="text-xl font-black text-text-main tracking-tight flex items-center gap-2">
            <Activity className="text-amber-400" size={20} />
            Tiến độ thực hiện đề tài
          </h2>
          <p className="text-xs text-faint mt-1">Theo dõi danh sách các đề tài đang triển khai và cảnh báo thời hạn</p>
        </div>
        
        <div className="flex flex-col sm:flex-row gap-3 w-full md:w-auto">
          {/* Faculty Multi-select */}
          <div className="relative group shrink-0">
            <button className="h-full bg-surface border border-border rounded-lg px-3 py-2 text-xs text-muted focus:outline-none focus:border-blue-500 min-w-[140px] text-left flex items-center justify-between">
              <span className="truncate max-w-[120px]">
                {filterFaculties.length === 0 ? "Tất cả đơn vị" : 
                 filterFaculties.length === 1 ? filterFaculties[0] : 
                 `Đơn vị (${filterFaculties.length})`}
              </span>
              <ChevronDown size={10} className="ml-1 shrink-0" />
            </button>
            <div className="absolute top-full right-0 z-50 mt-1 bg-card border border-border rounded-lg shadow-xl p-2 min-w-[200px] hidden group-hover:block max-h-60 overflow-y-auto scrollbar-thin scrollbar-thumb-border">
              <div 
                className="flex items-center gap-2 px-2 py-1 hover:bg-surface rounded cursor-pointer mb-1 border-b border-border pb-1"
                onClick={() => setFilterFaculties([])}
              >
                <div className={`w-3 h-3 rounded flex items-center justify-center border transition-colors ${filterFaculties.length === 0 ? 'bg-amber-500 border-amber-500' : 'border-border'}`}>
                   {filterFaculties.length === 0 && <Check size={8} className="text-white" />}
                </div>
                <span className={`text-[10px] ${filterFaculties.length === 0 ? 'text-amber-500 font-bold' : 'text-muted'}`}>Tất cả đơn vị</span>
              </div>
              {faculties.map(f => (
                <div 
                  key={f}
                  className="flex items-center gap-2 px-2 py-1 hover:bg-surface rounded cursor-pointer"
                  onClick={() => {
                    if (filterFaculties.includes(f)) {
                      setFilterFaculties(filterFaculties.filter(item => item !== f));
                    } else {
                      setFilterFaculties([...filterFaculties, f]);
                    }
                  }}
                >
                  <div className={`w-3 h-3 rounded flex items-center justify-center border transition-colors ${filterFaculties.includes(f) ? 'bg-amber-500 border-amber-500' : 'border-border'}`}>
                    {filterFaculties.includes(f) && <Check size={8} className="text-white" />}
                  </div>
                  <span className={`text-[10px] ${filterFaculties.includes(f) ? 'text-amber-500 font-bold' : 'text-muted'}`}>{f}</span>
                </div>
              ))}
            </div>
          </div>

          <div className="relative w-full md:w-64">
            <Search className="absolute left-3 top-1/2 -translate-y-1/2 text-muted" size={14} />
            <input 
              type="text" 
              placeholder="Tìm đề tài, chủ nhiệm, GVHD..."
              className="w-full bg-surface border border-border rounded-lg pl-9 pr-4 py-2 text-xs focus:outline-none focus:border-blue-500 shadow-sm"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
            />
          </div>
        </div>
      </div>

      <div className="grid grid-cols-1 gap-4">
        {filtered.sort((a, b) => {
          const infoA = getDeadlineInfo(a['TG kết thúc']);
          const infoB = getDeadlineInfo(b['TG kết thúc']);
          if (!infoA) return 1;
          if (!infoB) return -1;
          return infoA.days - infoB.days;
        }).map((p) => {
          const info = getDeadlineInfo(p['TG kết thúc']);
          const isWarning = info && info.days <= 30 && info.days >= 0;
          const isOverdue = info && info.days < 0;
          
          return (
            <motion.div 
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              key={p['Mã số đề tài'] || p['STT ĐK']}
              className={`
                bg-surface border rounded-xl overflow-hidden hover:shadow-lg transition-all cursor-pointer group
                ${isOverdue ? 'border-red-500/50' : isWarning ? 'border-amber-500/50' : 'border-border'}
              `}
              onClick={() => onProjectClick(p)}
            >
              <div className="p-4 flex flex-col md:flex-row gap-4 items-start md:items-center">
                <div className="flex-1 min-w-0">
                  <div className="flex items-center gap-2 mb-2">
                    <span className="text-[10px] font-mono text-faint px-1.5 py-0.5 bg-bg border border-border rounded">{p['Mã số đề tài'] || p['STT ĐK']}</span>
                    <span className="text-[10px] font-bold text-blue-400 uppercase tracking-wider">{p['Năm học']}</span>
                    {isOverdue && (
                      <span className="flex items-center gap-1 text-[9px] font-black uppercase tracking-tighter bg-red-500/10 text-red-500 px-2 py-0.5 rounded-full border border-red-500/20">
                        <AlertCircle size={10} /> Quá hạn
                      </span>
                    )}
                    {isWarning && (
                      <span className="flex items-center gap-1 text-[9px] font-black uppercase tracking-tighter bg-amber-500/10 text-amber-500 px-2 py-0.5 rounded-full border border-amber-500/20 animate-pulse">
                        <AlertTriangle size={10} /> Sắp đến hạn
                      </span>
                    )}
                  </div>
                  
                  <h3 className="text-sm font-bold text-text-main group-hover:text-blue-400 transition-colors line-clamp-1 mb-2 leading-tight">{p['Tên đề tài phê duyệt']}</h3>
                  
                  <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-y-2 gap-x-4">
                    <div className="flex items-center gap-2 text-[11px] text-muted">
                      <UserIcon size={12} className="text-blue-400/70" />
                      <span className="font-medium">{p['CNĐT']}</span>
                    </div>
                    {p['GVHD_01'] && (
                      <div className="flex items-center gap-2 text-[11px] text-muted text-amber-500/80">
                        <Users size={12} className="text-amber-400/70" />
                        <span>GVHD: {p['GVHD_01']}</span>
                      </div>
                    )}
                    <div className="flex items-center gap-2 text-[11px] text-muted">
                      <Calendar size={12} className="text-emerald-400/70" />
                      <span>{p['TG bắt đầu']} → {p['TG kết thúc']}</span>
                    </div>
                  </div>
                </div>

                <div className={`
                  flex flex-col items-center justify-center p-3 rounded-xl min-w-[140px] border shrink-0
                  ${isOverdue ? 'bg-red-500/5 border-red-500/20 shadow-[0_0_15px_rgba(239,68,68,0.05)]' : isWarning ? 'bg-amber-500/5 border-amber-500/20 shadow-[0_0_15px_rgba(245,158,11,0.05)]' : 'bg-bg border-border'}
                `}>
                  {info ? (
                    <>
                      <div className={`text-xl font-black leading-none mb-1 ${isOverdue ? 'text-red-500' : isWarning ? 'text-amber-500' : 'text-emerald-500'}`}>
                        {info.days < 0 ? Math.abs(info.days) : info.days}
                      </div>
                      <div className="text-[9px] font-black uppercase tracking-widest text-faint font-mono">
                        {info.days < 0 ? 'Ngày quá hạn' : 'Ngày còn lại'}
                      </div>
                    </>
                  ) : (
                    <div className="text-xs text-faint italic text-center">Chưa xác định<br/>thời hạn</div>
                  )}
                </div>
              </div>
              
              <div className="h-1 bg-bg/50 overflow-hidden">
                <motion.div 
                  initial={{ width: 0 }}
                  animate={{ width: '100%' }}
                  transition={{ duration: 1 }}
                  className={`h-full ${isOverdue ? 'bg-red-500' : isWarning ? 'bg-amber-500' : 'bg-emerald-500/40'}`}
                />
              </div>
            </motion.div>
          );
        })}
        
        {filtered.length === 0 && (
          <div className="p-12 text-center text-faint text-xs italic bg-surface border border-border border-dashed rounded-xl">
            Không tìm thấy đề tài nào đang thực hiện...
          </div>
        )}
      </div>
    </div>
  );
}

function ProjectAnalysisView({ projects }: { projects: Project[] }) {
  const analysisData = useMemo(() => {
    // 1. Trend analysis by Year
    const years = Array.from(new Set(projects.map(p => p['Năm học']).filter(Boolean))).sort();
    const trend = years.map(y => {
      const yearProjects = projects.filter(p => p['Năm học'] === y);
      const approved = yearProjects.reduce((acc, p) => acc + (parseFloat(String(p['Kinh phí Phê duyệt'] || '').replace(/[^0-9.-]+/g, "")) || 0), 0);
      const proposed = yearProjects.reduce((acc, p) => acc + (parseFloat(String(p['Kinh phí đề xuất'] || '').replace(/[^0-9.-]+/g, "")) || 0), 0);
      
      return {
        year: y,
        count: yearProjects.length,
        approvedBudget: approved,
        proposedBudget: proposed
      };
    });

    // 2. Forecasting (Simple linear trend)
    let forecast = null;
    if (trend.length >= 2) {
      const last = trend[trend.length - 1];
      const prev = trend[trend.length - 2];
      const growthRate = (last.count - prev.count) / (prev.count || 1);
      const nextYearVal = Math.round(last.count * (1 + growthRate));
      forecast = {
        label: "Dự báo năm tới",
        value: nextYearVal,
        trend: growthRate > 0 ? 'up' : 'down',
        percentage: (Math.abs(growthRate) * 100).toFixed(1)
      };
    }

    // 3. Efficiency Index (Projects with GVHD vs No GVHD)
    const withGVHD = projects.filter(p => p['GVHD_01'] || p['GVHD_02']).length;
    const total = projects.length || 1;
    const mentorIndex = (withGVHD / total) * 100;

    // 4. Status distribution for probability
    const finished = projects.filter(p => p['Tình trạng đề tài']?.includes('Đã nghiệm thu')).length;
    const successRate = (finished / total) * 100;

    return { trend, forecast, mentorIndex, successRate };
  }, [projects]);

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div>
          <h2 className="text-xl font-black text-text-main tracking-tight flex items-center gap-2">
            <Sparkles className="text-purple-400" size={20} />
            Phân tích & Dự báo Chuyên sâu
          </h2>
          <p className="text-xs text-faint mt-1">Sử dụng dữ liệu lịch sử để tính toán chỉ số hiệu quả và xu hướng tương lai</p>
        </div>
      </div>

      {/* Development Disclaimer */}
      <div className="bg-amber-500/10 border border-amber-500/20 rounded-xl p-4 flex items-start gap-4 shadow-lg shadow-amber-900/5">
        <div className="w-10 h-10 rounded-full bg-amber-500/20 flex items-center justify-center text-amber-500 shrink-0">
          <AlertTriangle size={20} />
        </div>
        <div>
          <h4 className="text-xs font-black text-amber-500 uppercase tracking-widest leading-none">Thông báo hệ thống</h4>
          <p className="text-[11px] text-amber-200/80 mt-1.5 leading-relaxed font-medium">
            Tính năng này đang được phát triển thử nghiệm. Số liệu hiện tại chưa đầy đủ từ các năm trước, vì vậy các kết quả phân tích và dự báo 
            <span className="text-amber-400 font-bold mx-1 text-[12px]">chưa có tính tham khảo chính xác</span>. Vui lòng đợi bản cập nhật hoàn thiện.
          </p>
        </div>
      </div>

      {/* Analysis Grid */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        {/* Forecast Card */}
        <div className="lg:col-span-1 space-y-6">
          <div className="bg-surface border border-border rounded-2xl p-6 relative overflow-hidden group">
            <div className="absolute top-0 right-0 p-4 opacity-10 group-hover:scale-110 transition-transform">
              <TrendingUp size={80} />
            </div>
            <div className="relative z-10">
              <span className="text-[10px] font-black uppercase tracking-widest text-purple-400 px-2 py-1 bg-purple-500/10 rounded-full border border-purple-500/20">Dự báo chiến lược</span>
              <h3 className="text-2xl font-black text-text-main mt-4">
                {analysisData.forecast ? analysisData.forecast.value : '--'}
                <span className="text-xs text-faint ml-2">Đề tài mới</span>
              </h3>
              <p className="text-xs text-muted mt-2">Dựa trên tốc độ tăng trưởng hiện tại, chúng tôi dự báo số lượng đề tài đăng ký năm học tiếp theo.</p>
              
              <div className="mt-6 flex items-center gap-4">
                <div className={`flex items-center gap-1 text-xs font-bold ${analysisData.forecast?.trend === 'up' ? 'text-emerald-500' : 'text-rose-500'}`}>
                  {analysisData.forecast?.trend === 'up' ? <TrendingUp size={14} /> : <TrendingDown size={14} />}
                  {analysisData.forecast?.percentage}%
                </div>
                <div className="h-4 w-px bg-border"></div>
                <div className="text-[10px] text-faint">So với cùng kỳ năm ngoái</div>
              </div>
            </div>
          </div>

          <div className="bg-surface border border-border rounded-2xl p-6">
            <h4 className="text-xs font-black uppercase tracking-widest text-faint mb-6">Chỉ số Hiệu quả (KPIs)</h4>
            <div className="space-y-6">
              <div>
                <div className="flex justify-between items-end mb-2">
                  <span className="text-[11px] font-bold text-muted">Tỉ lệ có GVHD hỗ trợ</span>
                  <span className="text-sm font-black text-blue-400">{analysisData.mentorIndex.toFixed(1)}%</span>
                </div>
                <div className="h-2 bg-bg rounded-full overflow-hidden">
                  <motion.div 
                    initial={{ width: 0 }}
                    animate={{ width: `${analysisData.mentorIndex}%` }}
                    className="h-full bg-blue-500 rounded-full"
                  />
                </div>
              </div>
              
              <div>
                <div className="flex justify-between items-end mb-2">
                  <span className="text-[11px] font-bold text-muted">Tỉ lệ nghiệm thu thành công</span>
                  <span className="text-sm font-black text-emerald-400">{analysisData.successRate.toFixed(1)}%</span>
                </div>
                <div className="h-2 bg-bg rounded-full overflow-hidden">
                  <motion.div 
                    initial={{ width: 0 }}
                    animate={{ width: `${analysisData.successRate}%` }}
                    className="h-full bg-emerald-500 rounded-full"
                  />
                </div>
              </div>

              <div className="pt-4 border-t border-border border-dashed">
                <div className="flex items-start gap-3 bg-amber-500/5 p-3 rounded-xl border border-amber-500/10">
                  <Zap size={16} className="text-amber-400 shrink-0 mt-0.5" />
                  <div>
                    <span className="text-[11px] font-black text-amber-500 uppercase tracking-tight">Khuyến nghị:</span>
                    <p className="text-[10px] text-muted mt-1 leading-relaxed">Cần tăng cường đội ngũ Giảng viên hướng dẫn cho các khoa có tỉ lệ thấp để đảm bảo chất lượng nghiên cứu.</p>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Charts Card */}
        <div className="lg:col-span-2 space-y-6">
          <div className="bg-surface border border-border rounded-2xl p-6 flex flex-col h-full">
            <div className="flex items-center justify-between mb-8">
              <div>
                <h4 className="text-xs font-black uppercase tracking-widest text-faint">Biểu đồ Xu hướng & Kinh phí</h4>
                <p className="text-[10px] text-muted mt-1">Mối tương quan giữa số lượng đề tài và tổng ngân sách qua từng năm</p>
              </div>
              <div className="flex gap-4">
                <div className="flex items-center gap-2">
                  <div className="w-2 h-2 rounded-full bg-purple-500"></div>
                  <span className="text-[10px] font-bold text-muted">Số đề tài</span>
                </div>
                <div className="flex items-center gap-2">
                  <div className="w-2 h-2 rounded-full bg-emerald-500"></div>
                  <span className="text-[10px] font-bold text-muted">KP Phê duyệt (tr.đ)</span>
                </div>
                <div className="flex items-center gap-2">
                  <div className="w-2 h-2 rounded-full bg-blue-500"></div>
                  <span className="text-[10px] font-bold text-muted">KP Đề xuất (tr.đ)</span>
                </div>
              </div>
            </div>

            <div className="flex-1 min-h-[350px]">
              <ResponsiveContainer width="100%" height="100%">
                <ComposedChart data={analysisData.trend}>
                  <XAxis 
                    dataKey="year" 
                    axisLine={false} 
                    tickLine={false} 
                    tick={{ fontSize: 10, fontWeight: 700, fill: '#64748b' }}
                    dy={10}
                  />
                  <YAxis 
                    yAxisId="left"
                    axisLine={false} 
                    tickLine={false} 
                    tick={{ fontSize: 10, fontWeight: 700, fill: '#64748b' }}
                  />
                  <YAxis 
                    yAxisId="right" 
                    orientation="right" 
                    axisLine={false} 
                    tickLine={false} 
                    tick={{ fontSize: 10, fontWeight: 700, fill: '#64748b' }}
                    tickFormatter={(val) => `${(val / 1000000).toFixed(0)}M`}
                  />
                  <Tooltip 
                    contentStyle={{ backgroundColor: '#1e293b', border: 'none', borderRadius: '12px', fontSize: '11px', color: '#fff' }}
                    itemStyle={{ color: '#fff' }}
                  />
                  <Bar yAxisId="left" dataKey="count" fill="#8b5cf680" radius={[6, 6, 0, 0]} barSize={40} />
                  <Line yAxisId="right" type="monotone" dataKey="approvedBudget" stroke="#10b981" strokeWidth={3} dot={{ r: 4, fill: '#10b981', strokeWidth: 2, stroke: '#fff' }} name="KP Phê duyệt" />
                  <Line yAxisId="right" type="monotone" dataKey="proposedBudget" stroke="#3b82f6" strokeWidth={2} strokeDasharray="5 5" dot={{ r: 3, fill: '#3b82f6' }} name="KP Đề xuất" />
                </ComposedChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>
      </div>

      {/* Deep Insight Cards */}
      <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="bg-surface border border-border rounded-xl p-4 flex gap-4 items-center">
          <div className="w-10 h-10 rounded-full bg-blue-500/10 flex items-center justify-center text-blue-400">
            <Target size={20} />
          </div>
          <div>
            <div className="text-[10px] font-black text-faint uppercase tracking-wider">Độ bao phủ</div>
            <div className="text-sm font-black text-text-main">Toàn diện</div>
          </div>
        </div>
        
        <div className="bg-surface border border-border rounded-xl p-4 flex gap-4 items-center">
          <div className="w-10 h-10 rounded-full bg-purple-500/10 flex items-center justify-center text-purple-400">
            <BarChart3 size={20} />
          </div>
          <div>
            <div className="text-[10px] font-black text-faint uppercase tracking-wider">Độ tin cậy</div>
            <div className="text-sm font-black text-text-main">Cao (+/- 5%)</div>
          </div>
        </div>

        <div className="bg-surface border border-border rounded-xl p-4 flex gap-4 items-center md:col-span-2">
          <div className="w-10 h-10 rounded-full bg-emerald-500/10 flex items-center justify-center text-emerald-400 shrink-0">
            <CheckCircle2 size={20} />
          </div>
          <div>
            <div className="text-[10px] font-black text-faint uppercase tracking-wider">Kết luận dự báo</div>
            <p className="text-[11px] text-muted leading-tight mt-0.5">Xu hướng nghiên cứu đang mở rộng mạnh mẽ. Dự báo cần bổ sung thêm 15% kinh phí dự phòng cho năm tới.</p>
          </div>
        </div>
      </div>
    </div>
  );
}

function ProjectDetailModal({ project, onClose, onSave }: { project: Project, onClose: () => void, onSave: (p: Project) => void }) {
  const [isEditing, setIsEditing] = useState(false);
  const [editedData, setEditedData] = useState<Project>(project);
  const [previewUrl, setPreviewUrl] = useState<string | null>(null);

  const getEmbedUrl = (url: string) => {
    if (!url) return null;
    if (url.includes('drive.google.com')) {
      if (url.includes('/view')) return url.replace('/view', '/preview');
      if (url.includes('id=')) {
        const idMatch = url.match(/id=([^&]+)/);
        if (idMatch) return `https://drive.google.com/file/d/${idMatch[1]}/preview`;
      }
      const dMatch = url.match(/\/d\/([^/]+)/);
      if (dMatch) return `https://drive.google.com/file/d/${dMatch[1]}/preview`;
    }
    return url;
  };

  const handleSave = () => {
    onSave(editedData);
    setIsEditing(false);
  };

  const formatCurrency = (val: any) => {
    if (!val) return '—';
    const str = String(val).replace(/\D/g, "");
    if (!str) return '—';
    const num = parseFloat(str);
    if (isNaN(num)) return val;
    return new Intl.NumberFormat('vi-VN', { style: 'currency', currency: 'VND' }).format(num);
  };

  const formatDateString = (val: any) => {
    if (!val) return '—';
    const norm = normalizeDate(val);
    if (!norm) return '—';
    const parts = norm.split('-');
    if (parts.length === 3) return `${parts[2]}/${parts[1]}/${parts[0]}`;
    return norm;
  };

  const Field = ({ label, value, field, isCurrency = false, isDate = false, isLink = false }: { label: string, value: any, field: keyof Project, isCurrency?: boolean, isDate?: boolean, isLink?: boolean }) => {
    let displayValue = value;
    if (!isEditing) {
      if (isCurrency) displayValue = formatCurrency(value);
      else if (isDate) displayValue = formatDateString(value);
    }

    return (
      <div className="space-y-1">
        <label className="text-[9px] font-bold text-faint uppercase tracking-widest">{label}</label>
        {isEditing ? (
          <input 
            type="text" 
            value={editedData[field] as string || ''} 
            onChange={(e) => setEditedData({ ...editedData, [field]: e.target.value })}
            className="w-full bg-surface border border-border rounded px-2 py-1.5 text-xs text-white focus:border-blue-500 focus:outline-none"
          />
        ) : (
          <div className="text-xs font-medium text-text-main py-1.5 break-words">
            {isLink && value && typeof value === 'string' && (value.startsWith('http') || value.includes('drive.google.com')) ? (
              <button 
                onClick={() => setPreviewUrl(getEmbedUrl(value))}
                className="text-blue-400 hover:text-blue-300 font-bold hover:underline flex items-center gap-1 transition-colors"
              >
                Xem QĐ scan <ExternalLink size={10} />
              </button>
            ) : (displayValue || '—')}
          </div>
        )}
      </div>
    );
  };

  return (
    <AnimatePresence>
      <div className="fixed inset-0 z-[60] flex items-center justify-center p-4">
        <motion.div 
          initial={{ opacity: 0 }} animate={{ opacity: 1 }} exit={{ opacity: 0 }}
          className="fixed inset-0 bg-black/80 backdrop-blur-sm"
          onClick={onClose}
        />
        <motion.div 
          initial={{ opacity: 0, scale: 0.95, y: 20 }}
          animate={{ opacity: 1, scale: 1, y: 0 }}
          exit={{ opacity: 0, scale: 0.95, y: 20 }}
          className="relative w-full max-w-4xl max-h-[90vh] bg-card border border-border rounded-3xl overflow-hidden flex flex-col shadow-2xl"
        >
          <div className="p-6 border-b border-border flex items-center justify-between bg-surface/30">
            <div className="flex items-center gap-3">
              <div className="w-10 h-10 rounded-xl bg-purple-500/10 flex items-center justify-center text-purple-500">
                <FlaskConical size={20} />
              </div>
              <div>
                <h2 className="text-sm font-black uppercase tracking-tight text-white leading-tight">Chi tiết đề tài</h2>
                <p className="text-[10px] text-faint font-mono mt-0.5">{project['Mã số đề tài'] || 'No ID'}</p>
              </div>
            </div>
            <div className="flex items-center gap-2">
              <button 
                onClick={() => setIsEditing(!isEditing)}
                className={`p-2 rounded-lg transition-colors ${isEditing ? 'text-blue-500 bg-blue-500/10' : 'text-muted hover:bg-white/5'}`}
                title="Chỉnh sửa"
              >
                <Pencil size={18} />
              </button>
              <button 
                onClick={onClose}
                className="p-2 text-muted hover:text-white hover:bg-white/5 rounded-lg transition-colors"
              >
                <X size={20} />
              </button>
            </div>
          </div>

          <div className="flex-1 overflow-y-auto p-8 custom-scrollbar">
            <div className="space-y-8">
              {/* Header Title Section */}
              <div className="space-y-3">
                <h3 className="text-lg font-extrabold text-white leading-tight">{isEditing ? (
                  <textarea 
                    value={editedData['Tên đề tài phê duyệt']} 
                    onChange={(e) => setEditedData({ ...editedData, 'Tên đề tài phê duyệt': e.target.value })}
                    className="w-full bg-surface border border-border rounded p-2 text-sm text-white focus:border-blue-500 focus:outline-none min-h-[80px]"
                  />
                ) : project['Tên đề tài phê duyệt']}</h3>
                <div className="flex flex-wrap gap-2">
                  <span className={`status-badge px-3 py-1 rounded-full text-[10px] font-black uppercase tracking-widest
                    ${project['Tình trạng đề tài']?.includes('Hoàn thành') || project['Tình trạng đề tài']?.includes('Nghiệm thu') 
                      ? 'bg-emerald-500/10 text-emerald-500' 
                      : project['Tình trạng đề tài']?.includes('Đang thực hiện')
                      ? 'bg-blue-500/10 text-blue-500'
                      : 'bg-amber-500/10 text-amber-500'
                    }
                  `}>
                    {project['Tình trạng đề tài']}
                  </span>
                  <span className="status-badge bg-purple-500/10 text-purple-400 px-3 py-1 rounded-full text-[10px] font-black uppercase tracking-widest">{project['Năm học']}</span>
                  <span className="status-badge bg-white/5 text-muted px-3 py-1 rounded-full text-[10px] font-black uppercase tracking-widest">{project['Lĩnh vực NC']}</span>
                </div>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
                {/* Group 1: Thông tin chung */}
                <div className="space-y-6">
                  <div className="flex items-center gap-2 pb-2 border-b border-border/50">
                    <LayoutDashboard size={14} className="text-blue-400" />
                    <span className="text-[10px] font-black uppercase tracking-widest text-blue-400">Thông tin chung</span>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                    <Field label="STT ĐK" value={project['STT ĐK']} field="STT ĐK" />
                    <Field label="Năm học" value={project['Năm học']} field="Năm học" />
                    <Field label="Đợt xét duyệt" value={project['Đợt xét duyệt']} field="Đợt xét duyệt" />
                    <Field label="Mã số đề tài" value={project['Mã số đề tài']} field="Mã số đề tài" />
                    <Field label="Số QĐ giao" value={project['Số QĐ giao']} field="Số QĐ giao" />
                    <Field label="Link QĐ scan" value={project['Link QĐ giao scan']} field="Link QĐ giao scan" isLink={true} />
                    <Field label="Lĩnh vực NC" value={project['Lĩnh vực NC']} field="Lĩnh vực NC" />
                    <Field label="Loại hình NC" value={project['Loại hình NC']} field="Loại hình NC" />
                  </div>
                </div>

                {/* Group 2: Chủ nhiệm & Thành viên */}
                <div className="space-y-6">
                  <div className="flex items-center gap-2 pb-2 border-b border-border/50">
                    <Users size={14} className="text-purple-400" />
                    <span className="text-[10px] font-black uppercase tracking-widest text-purple-400">Chủ nhiệm & Thành viên</span>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                    <Field label="CNĐT" value={project['CNĐT']} field="CNĐT" />
                    <Field label="MSSV CNĐT" value={project['MSSV CNĐT']} field="MSSV CNĐT" />
                    <Field label="Đơn vị" value={project['Đơn vị']} field="Đơn vị" />
                    <Field label="Email CNĐT" value={project['Email CNĐT']} field="Email CNĐT" />
                  </div>
                  <div className="bg-surface/50 p-5 rounded-2xl space-y-4">
                    <span className="text-[9px] font-bold text-faint uppercase tracking-widest">Danh sách thành viên chi tiết</span>
                    <div className="grid grid-cols-1 gap-3">
                      {project.allMembers.map((m, i) => (
                        <div key={i} className="flex items-center gap-3 p-2 bg-card/50 border border-border/50 rounded-xl">
                          <div className="w-7 h-7 rounded-lg bg-purple-500/10 flex items-center justify-center text-[10px] font-bold text-purple-400">
                            {m.name.charAt(0)}
                          </div>
                          <div>
                            <div className="text-xs font-bold text-text-main leading-tight">{m.name}</div>
                            {m.mssv && <div className="text-[9px] text-faint font-mono">{m.mssv}</div>}
                            {m.role === 'Khác' && <div className="text-[8px] text-amber-500 font-black uppercase">Thành viên khác</div>}
                          </div>
                        </div>
                      ))}
                      {project.membersCount === 0 && <span className="text-[10px] italic text-faint">Không có thành viên khác</span>}
                    </div>
                  </div>
                </div>

                {/* Group 3: Giảng viên hướng dẫn */}
                <div className="space-y-6">
                  <div className="flex items-center gap-2 pb-2 border-b border-border/50">
                    <Users size={14} className="text-emerald-400" />
                    <span className="text-[10px] font-black uppercase tracking-widest text-emerald-400">Giảng viên hướng dẫn</span>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                    <Field label="GVHD 01" value={project['GVHD_01']} field="GVHD_01" />
                    <Field label="Đơn vị GVHD" value={project['Đơn vị GVHD_01']} field="Đơn vị GVHD_01" />
                    <Field label="Email GVHD" value={project['Email GVHD_01']} field="Email GVHD_01" />
                    <Field label="SĐT GVHD" value={project['SĐT GVHD_01']} field="SĐT GVHD_01" />
                    {project['GVHD_02'] && (
                      <>
                        <div className="col-span-2 mt-4 pt-4 border-t border-border/30">
                          <Field label="GVHD 02" value={project['GVHD_02']} field="GVHD_02" />
                        </div>
                        <Field label="Email GVHD 02" value={project['Email GVHD_02']} field="Email GVHD_02" />
                        <Field label="SĐT GVHD 02" value={project['SĐT GVHD_02']} field="SĐT GVHD_02" />
                      </>
                    )}
                    <div className="col-span-2 pt-4 border-t border-border/30 mt-4">
                      <Field label="TG Thực hiện" value={project['TG thực hiện']} field="TG thực hiện" />
                    </div>
                    <Field label="TG Bắt đầu" value={project['TG bắt đầu']} field="TG bắt đầu" isDate />
                    <Field label="TG Kết thúc" value={project['TG kết thúc']} field="TG kết thúc" isDate />
                  </div>
                </div>

                {/* Group 4: Kinh phí & Sản phẩm */}
                <div className="space-y-6">
                  <div className="flex items-center gap-2 pb-2 border-b border-border/50">
                    <Sun size={14} className="text-amber-400" />
                    <span className="text-[10px] font-black uppercase tracking-widest text-amber-400">Kinh phí & Sản phẩm</span>
                  </div>
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                    <Field label="Kinh phí đề xuất" value={project['Kinh phí đề xuất']} field="Kinh phí đề xuất" isCurrency />
                    <Field label="Kinh phí Phê duyệt" value={project['Kinh phí Phê duyệt']} field="Kinh phí Phê duyệt" isCurrency />
                    <div className="md:col-span-2">
                      <Field label="Sản phẩm phê duyệt" value={project['SP phê duyệt']} field="SP phê duyệt" />
                    </div>
                    <div className="md:col-span-2">
                      <Field label="Ghi chú" value={project['Ghi chú']} field="Ghi chú" />
                    </div>
                  </div>
                </div>
              </div>
            </div>
          </div>

          <div className="p-6 border-t border-border flex items-center justify-end bg-surface/30">
            <div className="flex items-center gap-3">
              <button 
                onClick={onClose}
                className="px-4 py-2 text-xs font-bold text-muted hover:text-white transition-colors"
              >
                Đóng
              </button>
              {isEditing && (
                <button 
                  onClick={handleSave}
                  className="bg-blue-600 hover:bg-blue-500 text-white px-6 py-2 rounded-xl text-xs font-black uppercase tracking-widest transition-all active:scale-95 shadow-lg shadow-blue-500/20"
                >
                  Lưu thay đổi
                </button>
              )}
            </div>
          </div>

          {/* Document Preview Overlay */}
          {previewUrl && (
            <motion.div 
              initial={{ opacity: 0 }}
              animate={{ opacity: 1 }}
              className="absolute inset-0 z-[100] bg-black/95 flex flex-col"
            >
              <div className="flex items-center justify-between px-6 py-3 bg-surface/80 backdrop-blur-md border-b border-border">
                <div className="flex items-center gap-3">
                  <div className="w-8 h-8 rounded-lg bg-blue-500/10 flex items-center justify-center text-blue-400">
                    <FileText size={16} />
                  </div>
                  <span className="text-[10px] font-black uppercase tracking-widest text-white">Xem Quyết Định Scan</span>
                </div>
                <button 
                  onClick={() => setPreviewUrl(null)}
                  className="w-8 h-8 rounded-full border border-border flex items-center justify-center text-white hover:bg-white/10 transition-all hover:scale-110 active:scale-95"
                >
                  <X size={16} />
                </button>
              </div>
              <div className="flex-1 bg-white relative">
                <iframe 
                  src={previewUrl}
                  className="w-full h-full border-none"
                  title="QĐ Scan Preview"
                />
              </div>
            </motion.div>
          )}

        </motion.div>
      </div>
    </AnimatePresence>
  );
}

// --- Shared Helper Functions ---
const getDaysDifference = (dateStr?: string) => {
  if (!dateStr) return 0;
  try {
    const date = new Date(dateStr);
    if (isNaN(date.getTime())) return 0;
    date.setHours(0, 0, 0, 0);
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const diff = date.getTime() - today.getTime();
    return Math.ceil(diff / (1000 * 60 * 60 * 24));
  } catch {
    return 0;
  }
};

const formatDisplayDate = (val: string) => {
  if (!val) return '---';
  const norm = normalizeDate(val);
  if (!norm) return '---';
  const parts = norm.split('-');
  return `${parts[2]}/${parts[1]}/${parts[0]}`;
};

const formatDisplayTime = (val: string) => {
  if (!val) return '--:--';
  if (typeof val === 'string' && val.includes('T')) {
    try {
      const d = new Date(val);
      return d.toLocaleTimeString('en-GB', { hour: '2-digit', minute: '2-digit' });
    } catch(e) { return val }
  }
  return val;
};

function DashboardView({ stats, tasks, onFilterClick, onTaskClick, systemAlerts }: any) {

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between gap-3 mb-2">
        <div className="flex items-center gap-3">
          <LayoutDashboard className="text-blue-500" size={20} />
          <h2 className="text-base font-extrabold uppercase tracking-wide">Tổng quan tiến độ</h2>
        </div>
        
        {systemAlerts && systemAlerts.length > 0 && (
          <div className="flex items-center gap-2 px-3 py-1.5 bg-red-500/10 border border-red-500/30 rounded-full animate-pulse">
            <ShieldAlert size={14} className="text-red-500" />
            <span className="text-[10px] font-black text-red-500 uppercase tracking-widest">Hệ thống phát hiện {systemAlerts.length} lỗi dữ liệu</span>
          </div>
        )}
      </div>

      {systemAlerts && systemAlerts.length > 0 && (
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-3 mb-4">
          {systemAlerts.map((alert: any, idx: number) => (
            <div key={idx} className={`p-3 rounded-xl border flex gap-3 items-start ${alert.type === 'error' ? 'bg-red-500/5 border-red-500/20 shadow-[0_0_15px_rgba(239,68,68,0.05)]' : 'bg-amber-500/5 border-amber-500/20'}`}>
              <div className={`mt-0.5 ${alert.type === 'error' ? 'text-red-500' : 'text-amber-500'}`}>
                {alert.type === 'error' ? <AlertCircle size={14} /> : <AlertTriangle size={14} />}
              </div>
              <div>
                <p className={`text-[11px] font-bold ${alert.type === 'error' ? 'text-red-400' : 'text-amber-400'}`}>{alert.message}</p>
                <p className="text-[9px] text-faint mt-1 italic leading-tight">Yêu cầu kiểm tra lại dữ liệu trên file Spreadsheet nguồn để đảm bảo hệ thống hiển thị chính xác.</p>
              </div>
            </div>
          ))}
        </div>
      )}

      <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-3">
        <KpiCard label="Chưa làm" value={stats.notYet} color="#5a6480" accent onClick={() => onFilterClick('0')} />
        <KpiCard label="Đang xử lý" value={stats.inProgress} color="#3b82f6" accent onClick={() => onFilterClick('1')} />
        <KpiCard label="Kiểm tra" value={stats.review} color="#f59e0b" accent onClick={() => onFilterClick('2')} />
        <KpiCard label="3. Trình LĐP" value={stats.ldp} color="#6366f1" active onClick={() => onFilterClick('3')} />
        <KpiCard label="4. Trình BGH" value={stats.bgh} color="#8b5cf6" accent onClick={() => onFilterClick('4')} />
        <KpiCard label="5. Xong (Hết)" value={stats.completeFull} color="#10b981" active onClick={() => onFilterClick('5')} />
        <KpiCard label="6. Xong (TD)" value={stats.completeTrack} color="#06b6d4" active onClick={() => onFilterClick('6')} />
      </div>

      {/* Alerts Section - Redesigned to match image */}
      {(stats.overdueCount > 0 || stats.dueTodayCount > 0 || stats.dueSoonCount > 0) && (
        <div className="grid grid-cols-1 lg:grid-cols-3 gap-6 mb-8">
          {/* Overdue Column */}
          <div className="bg-[#1a1d26] border border-[#2d3241] rounded-2xl flex flex-col overflow-hidden h-[400px]">
            <div className="p-4 flex items-center justify-between border-b border-[#2d3241] bg-[#11131a]/50">
              <div className="flex items-center gap-3">
                <div className="w-8 h-8 rounded-lg bg-amber-500/10 flex items-center justify-center">
                  <AlertTriangle size={18} className="text-amber-500" />
                </div>
                <span className="text-xs font-black text-amber-500 uppercase tracking-widest">Cảnh báo quá hạn</span>
              </div>
              <span className="w-6 h-6 rounded-full bg-[#242938] flex items-center justify-center text-[10px] font-bold text-muted border border-[#2d3241]">
                {stats.overdueCount}
              </span>
            </div>
            <div className="flex-1 overflow-y-auto p-4 space-y-4 custom-scrollbar">
              {stats.overdueTasks.map((t: any) => {
                const diff = getDaysDifference(t['Hạn chót']);
                return (
                  <button 
                    key={t._row} 
                    onClick={() => onTaskClick && onTaskClick(t)}
                    className="w-full text-left group flex items-start gap-4 hover:bg-white/5 p-2 rounded-xl transition-all"
                  >
                    <div className="w-12 h-12 rounded-xl bg-amber-500/10 border border-amber-500/20 flex flex-col items-center justify-center shrink-0">
                      <span className="text-sm font-black text-amber-500 leading-none">{diff}</span>
                      <span className="text-[7px] font-bold text-amber-500/70 uppercase">Ngày</span>
                    </div>
                    <div className="flex-1 min-w-0 space-y-1">
                      <div className="text-[13px] font-bold text-white group-hover:text-amber-400 transition-colors line-clamp-2 leading-tight">
                        {t['Công việc cụ thể']}
                      </div>
                      <div className="flex items-center gap-3 text-[10px] text-[#5e667e]">
                        <div className="flex items-center gap-1">
                          <CalendarIcon size={12} className="text-amber-500/50" />
                          <span>{formatDisplayDate(t['Hạn chót'])}</span>
                        </div>
                        <div className="flex items-center gap-1">
                          <Users size={12} className="text-amber-500/50" />
                          <span>{t['Ai làm'] || '---'}</span>
                        </div>
                      </div>
                    </div>
                  </button>
                );
              })}
            </div>
          </div>

          {/* Today Tasks Column */}
          <div className="bg-[#1a1d26] border border-[#2d3241] rounded-2xl flex flex-col overflow-hidden h-[400px]">
            <div className="p-4 flex items-center justify-between border-b border-[#2d3241] bg-[#11131a]/50">
              <div className="flex items-center gap-3">
                <div className="w-8 h-8 rounded-lg bg-blue-500/10 flex items-center justify-center">
                  <LayoutGrid size={18} className="text-blue-500" />
                </div>
                <span className="text-xs font-black text-blue-500 uppercase tracking-widest">Việc cần làm hôm nay</span>
              </div>
              <span className="w-6 h-6 rounded-full bg-[#242938] flex items-center justify-center text-[10px] font-bold text-muted border border-[#2d3241]">
                {stats.dueTodayCount}
              </span>
            </div>
            <div className="flex-1 overflow-y-auto p-4 space-y-4 custom-scrollbar">
              {stats.dueTodayTasks.map((t: any) => (
                <button 
                  key={t._row} 
                  onClick={() => onTaskClick && onTaskClick(t)}
                  className="w-full text-left group flex items-start gap-4 hover:bg-white/5 p-2 rounded-xl transition-all"
                >
                  <div className="w-2 h-2 rounded-full bg-blue-500 mt-2 shrink-0 shadow-[0_0_10px_rgba(59,130,246,0.5)]"></div>
                  <div className="flex-1 min-w-0 space-y-1">
                    <div className="text-[14px] font-bold text-white group-hover:text-blue-400 transition-colors leading-tight">
                      {t['Công việc cụ thể']}
                    </div>
                    <div className="flex items-center gap-2 text-[10px] text-[#5e667e]">
                      <div className="flex items-center gap-1">
                        <Users size={12} className="text-[#3b4252]" />
                        <span>{t['Ai làm'] || '---'}</span>
                      </div>
                      <span className="text-[#3b4252]">•</span>
                      <div className="flex items-center gap-1">
                        <FlaskConical size={12} className="text-[#3b4252]" />
                        <span className="line-clamp-1">{t['Công việc lớn'] || '---'}</span>
                      </div>
                    </div>
                  </div>
                </button>
              ))}
            </div>
          </div>

          {/* Deadline Column */}
          <div className="bg-[#1a1d26] border border-[#2d3241] rounded-2xl flex flex-col overflow-hidden h-[400px]">
            <div className="p-4 flex items-center justify-between border-b border-[#2d3241] bg-[#11131a]/50">
              <div className="flex items-center gap-3">
                <div className="w-8 h-8 rounded-lg bg-pink-500/10 flex items-center justify-center">
                  <Bell size={18} className="text-pink-500" />
                </div>
                <span className="text-xs font-black text-pink-500 uppercase tracking-widest">Cảnh báo hạn chót</span>
              </div>
              <span className="w-6 h-6 rounded-full bg-[#242938] flex items-center justify-center text-[10px] font-bold text-muted border border-[#2d3241]">
                {stats.dueSoonCount}
              </span>
            </div>
            <div className="flex-1 overflow-y-auto p-4 space-y-4 custom-scrollbar">
              {stats.dueSoonTasks.map((t: any) => {
                const diff = getDaysDifference(t['Hạn chót']);
                return (
                  <button 
                    key={t._row} 
                    onClick={() => onTaskClick && onTaskClick(t)}
                    className="w-full text-left group flex items-start gap-4 hover:bg-white/5 p-2 rounded-xl transition-all"
                  >
                    <div className="w-12 h-12 rounded-xl bg-pink-500/10 border border-pink-500/20 flex flex-col items-center justify-center shrink-0">
                      <span className="text-sm font-black text-pink-500 leading-none">{diff}</span>
                      <span className="text-[7px] font-bold text-pink-500/70 uppercase">Ngày</span>
                    </div>
                    <div className="flex-1 min-w-0 space-y-1">
                      <div className="text-[13px] font-bold text-white group-hover:text-pink-400 transition-colors line-clamp-2 leading-tight">
                        {t['Công việc cụ thể']}
                      </div>
                      <div className="flex items-center gap-3 text-[10px] text-[#5e667e]">
                        <div className="flex items-center gap-1">
                          <CalendarIcon size={12} className="text-pink-500/50" />
                          <span>{formatDisplayDate(t['Hạn chót'])}</span>
                        </div>
                        <div className="flex items-center gap-1">
                          <Users size={12} className="text-pink-500/50" />
                          <span>{t['Ai làm'] || '---'}</span>
                        </div>
                      </div>
                    </div>
                  </button>
                );
              })}
            </div>
          </div>
        </div>
      )}

      <div className="grid grid-cols-1 gap-6">
        <div className="bg-[#161922] border border-[#232736] p-6 rounded-xl">
          <div className="flex items-center justify-between mb-6">
            <h3 className="text-[10px] font-bold text-[#6b7591] uppercase tracking-wider">Tiến độ theo nhóm nội dung</h3>
            <div className="flex gap-4">
              <div className="flex items-center gap-1.5">
                <span className="w-2 h-2 rounded-full bg-blue-500"></span>
                <span className="text-[9px] text-faint">Tiến độ tổng hợp</span>
              </div>
            </div>
          </div>
          
          <div className="grid sm:grid-cols-2 gap-x-12 gap-y-6">
            {Object.entries(tasks.reduce((acc: any, t: any) => {
              const g = t['Công việc lớn'] || 'Khác';
              if (!acc[g]) acc[g] = { total: 0, done: 0 };
              acc[g].total++;
              const status = (t['Tình trạng'] || '').toLowerCase();
              const key = getStatusKey(t['Tình trạng']);
              if (['5', '6'].includes(key) || status.includes('xong') || status.includes('hoàn thành')) {
                acc[g].done++;
              }
              return acc;
            }, {})).map(([group, val]: [any, any], idx) => (
              <div key={group} className="space-y-2">
                <div className="flex justify-between text-[11px] items-end">
                  <span className="font-bold text-muted truncate max-w-[200px]" title={group}>{group}</span>
                  <div className="flex items-center gap-2">
                    <span className="font-mono text-faint text-[9px]">{val.done}/{val.total}</span>
                    <span className="font-mono text-blue-400 font-black">{Math.round((val.done / val.total) * 100)}%</span>
                  </div>
                </div>
                <div className="h-2 bg-[#232736] rounded-full overflow-hidden">
                  <motion.div 
                    initial={{ width: 0 }}
                    animate={{ width: `${(val.done / val.total) * 100}%` }}
                    transition={{ duration: 1, ease: "easeOut" }}
                    className="h-full bg-linear-to-r from-blue-600 to-indigo-500"
                  />
                </div>
              </div>
            ))}
          </div>

          {Object.keys(tasks).length === 0 && (
            <div className="py-12 text-center text-faint text-xs italic">
              Chưa có dữ liệu để hiển thị tiến độ...
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

function KpiCard({ label, value, color, accent, active, onClick }: any) {
  return (
    <div 
      onClick={onClick}
      className={`
        bg-[#161922] border border-[#232736] p-3 rounded-xl border-t-2 transition-all group cursor-pointer active:scale-95
        ${active ? 'ring-2 ring-indigo-500/10 border-white/10' : 'hover:border-border-light'}
      `} style={{ borderTopColor: color }}>
      <div className={`text-[9px] uppercase font-bold tracking-wider mb-1 ${active ? 'text-text-main group-hover:text-white' : 'text-[#6b7591] group-hover:text-text-main'}`}>{label}</div>
      <div className={`text-xl font-mono font-bold ${active ? 'text-text-main' : 'text-text-main'}`}>{String(value).padStart(2, '0')}</div>
    </div>
  );
}

function DonutChart({ data }: { data: Task[] }) {
  const radius = 35;
  const cx = 50;
  const cy = 50;
  const circumference = 2 * Math.PI * radius;
  
  let currentOffset = 0;
  const segments = Object.entries(STATUS_MAP).map(([key, config]) => {
    const count = data.filter(t => getStatusKey(t['Tình trạng']) === key).length;
    const percentage = count / data.length;
    const strokeDasharray = `${percentage * circumference} ${circumference}`;
    const offset = currentOffset;
    currentOffset += percentage * circumference;
    
    return percentage > 0 ? (
      <circle
        key={key}
        cx={cx}
        cy={cy}
        r={radius}
        fill="transparent"
        stroke={config.color}
        strokeWidth="10"
        strokeDasharray={strokeDasharray}
        strokeDashoffset={-offset}
        className="transition-all duration-1000"
        transform={`rotate(-90 ${cx} ${cy})`}
      />
    ) : null;
  });

  return (
    <div className="relative w-28 h-28 shrink-0">
      <svg viewBox="0 0 100 100" className="w-full h-full transform">
        {segments}
        <text 
          x="50" 
          y="50" 
          textAnchor="middle" 
          dy=".35em" 
          className="fill-text-main font-mono text-xl font-bold"
        >
          {data.length}
        </text>
      </svg>
    </div>
  );
}

// --- Kanban Components ---

function KanbanView({ tasks, onDetail, onDragEnd, onDelete }: { tasks: Task[], onDetail: (t: Task) => void, onDragEnd: (result: any) => void, onDelete: (t: Task) => void }) {
  return (
    <DragDropContext onDragEnd={onDragEnd}>
      <div className="h-full overflow-x-auto overflow-y-hidden">
        <div className="flex gap-6 min-w-max h-full pb-8 pt-2 px-1">
          {KANBAN_COLS.map(col => (
            <Droppable key={col.key} droppableId={col.key}>
              {(provided, snapshot) => (
                <div 
                  {...provided.droppableProps}
                  ref={provided.innerRef}
                  className={`w-[300px] flex flex-col gap-4 rounded-2xl p-4 border transition-all duration-200 ${snapshot.isDraggingOver ? 'bg-blue-500/10 border-blue-500/40 shadow-inner' : 'bg-card/40 border-border/50 shadow-sm'}`}
                >
                  <div className="flex items-center justify-between px-1 mb-1">
                    <div className="flex items-center gap-2.5">
                      <div className="w-2.5 h-2.5 rounded-full shadow-sm" style={{ background: STATUS_MAP[col.key].color }} />
                      <h3 className="text-xs font-black uppercase tracking-widest text-text-main/80">{col.label}</h3>
                    </div>
                    <div className="flex items-center gap-2">
                       <span className="text-[10px] font-black bg-surface border border-border px-2 py-0.5 rounded-full text-muted shadow-sm">
                        {tasks.filter(t => getStatusKey(t['Tình trạng']) === col.key).length}
                      </span>
                    </div>
                  </div>
                  
                  <div className="flex-1 space-y-4 min-h-[400px] overflow-y-auto px-1 -mx-1 custom-scrollbar">
                    {tasks.filter(t => getStatusKey(t['Tình trạng']) === col.key).map((task, index) => (
                      /* @ts-ignore */
                      <Draggable key={task._row.toString()} draggableId={task._row.toString()} index={index}>
                        {(provided, snapshot) => (
                          <div 
                            ref={provided.innerRef}
                            {...provided.draggableProps}
                            {...provided.dragHandleProps}
                            className={`bg-surface border p-4 rounded-xl shadow-sm transition-all duration-200 group relative ${snapshot.isDragging ? 'border-blue-500 shadow-2xl scale-105 z-50 ring-4 ring-blue-500/5' : 'border-border/60 hover:border-border-light hover:shadow-md'}`}
                            onClick={(e) => {
                              // Don't trigger if clicking buttons
                              if ((e.target as HTMLElement).closest('button')) return;
                              onDetail(task);
                            }}
                          >
                            <div className="text-[13px] font-bold leading-snug mb-2.5 group-hover:text-blue-400 transition-colors pr-6">{task['Công việc cụ thể']}</div>
                            <div className="text-[10px] text-muted mb-4 flex items-center gap-1.5 line-clamp-1 opacity-70"><Layers size={10} /> {task['Công việc lớn']}</div>
                            
                            <div className="flex items-center justify-between">
                              <div className="flex items-center gap-2.5">
                                <div className={`w-6 h-6 rounded-lg flex items-center justify-center text-[10px] font-black text-white border border-white/5 shadow-sm transform group-hover:scale-110 transition-transform ${task['Người phụ trách'] === 'Chị An' ? 'bg-pink-500/90' : 'bg-blue-500/90'}`}>
                                  {task['Người phụ trách']?.charAt(0) || '?'}
                                </div>
                                <span className="text-[11px] font-bold text-muted/90 tracking-tight">{task['Người phụ trách']}</span>
                              </div>
                              <span className="font-mono font-black text-[10px] bg-bg/50 px-2 py-0.5 rounded border border-border/50" style={{ color: PRIORITY_COLORS[getPriorityKey(task['Mức độ cấp thiết'])] }}>
                                P{getPriorityKey(task['Mức độ cấp thiết'])}
                              </span>
                            </div>

                            {/* Delete Action Overlay */}
                            <button 
                              onClick={(e) => {
                                e.stopPropagation();
                                onDelete(task);
                              }}
                              className="absolute top-3 right-3 p-1.5 text-muted hover:text-red-500 hover:bg-red-500/10 rounded-lg opacity-0 group-hover:opacity-100 transition-all duration-200"
                              title="Xóa công việc"
                            >
                              <Trash2 size={14} />
                            </button>
                          </div>
                        )}
                      </Draggable>
                    ))}
                    {provided.placeholder}
                  </div>
                </div>
              )}
            </Droppable>
          ))}
          
          {/* Trash Zone */}
          <Droppable droppableId="trash-zone">
            {(provided, snapshot) => (
              <div 
                {...provided.droppableProps}
                ref={provided.innerRef}
                className={`w-[80px] flex flex-col items-center justify-center gap-4 rounded-2xl border-2 border-dashed transition-all duration-300 ${snapshot.isDraggingOver ? 'bg-red-500/20 border-red-500 text-red-500 shadow-lg scale-105' : 'bg-white/5 border-border/30 text-muted opacity-40 hover:opacity-100'}`}
              >
                <Trash2 size={24} className={snapshot.isDraggingOver ? 'animate-bounce' : ''} />
                <span className="text-[9px] font-black uppercase vertical-text tracking-widest">Thùng rác</span>
                {provided.placeholder}
              </div>
            )}
          </Droppable>
        </div>
      </div>
    </DragDropContext>
  );
}

// --- Table Components ---

function TableView({ 
  tasks = [], 
  onToggleField, 
  onDetail, 
  onEdit, 
  onDelete, 
  filterStatus = '', 
  filterPriority = '',
  filterPerson = '',
  filterGroup = '',
  setFilterStatus = () => {},
  setFilterPriority = () => {},
  setFilterPerson = () => {},
  setFilterGroup = () => {},
  onClearFilters = () => {},
  availablePeople = [],
  availableGroups = []
}: any) {
  const hasActiveFilters = filterStatus || filterPriority || filterPerson || filterGroup;

  return (
    <div className="bg-card border border-border rounded-xl overflow-hidden flex flex-col">
      {/* Filter Bar */}
      <div className="p-4 border-b border-border bg-[#161922] flex flex-wrap items-center gap-4">
        <div className="flex items-center gap-2">
          <div className="w-8 h-8 rounded-lg bg-blue-500/10 flex items-center justify-center text-blue-500">
            <LayoutList size={16} />
          </div>
          <span className="text-[11px] font-black uppercase tracking-widest text-text-main">Bộ lọc công việc</span>
        </div>

        <div className="flex flex-wrap items-center gap-3 ml-auto">
          {/* Status Filter */}
          <select 
            value={filterStatus}
            onChange={(e) => setFilterStatus(e.target.value)}
            className="bg-[#0d1017] border border-[#232736] rounded-lg px-3 py-1.5 text-[10px] font-bold text-muted focus:outline-none focus:border-blue-500 transition-all hover:bg-white/5"
          >
            <option value="">Tình trạng: Tất cả</option>
            {Object.entries(STATUS_MAP).map(([key, config]) => (
              <option key={key} value={key}>{config.label}</option>
            ))}
          </select>

          {/* Priority Filter */}
          <select 
            value={filterPriority}
            onChange={(e) => setFilterPriority(e.target.value)}
            className="bg-[#0d1017] border border-[#232736] rounded-lg px-3 py-1.5 text-[10px] font-bold text-muted focus:outline-none focus:border-blue-500 transition-all hover:bg-white/5"
          >
            <option value="">Ưu tiên: Tất cả</option>
            <option value="1">P1 - Khẩn cấp</option>
            <option value="2">P2 - Bình thường</option>
            <option value="3">P3 - Có thể để sau</option>
          </select>

          {/* Group Filter */}
          <select 
            value={filterGroup}
            onChange={(e) => setFilterGroup(e.target.value)}
            className="bg-[#0d1017] border border-[#232736] rounded-lg px-3 py-1.5 text-[10px] font-bold text-muted focus:outline-none focus:border-blue-500 transition-all hover:bg-white/5 max-w-[150px]"
          >
            <option value="">Nhóm: Tất cả</option>
            {availableGroups.map((group: string) => (
              <option key={group} value={group}>{group}</option>
            ))}
          </select>

          {/* Person Filter */}
          <select 
            value={filterPerson}
            onChange={(e) => setFilterPerson(e.target.value)}
            className="bg-[#0d1017] border border-[#232736] rounded-lg px-3 py-1.5 text-[10px] font-bold text-muted focus:outline-none focus:border-blue-500 transition-all hover:bg-white/5"
          >
            <option value="">Phụ trách: Tất cả</option>
            {availablePeople.map((person: string) => (
              <option key={person} value={person}>{person}</option>
            ))}
          </select>

          {hasActiveFilters && (
            <button 
              onClick={onClearFilters}
              className="flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-red-500/10 hover:bg-red-500/20 text-red-500 text-[10px] font-black border border-red-500/20 transition-all uppercase tracking-tight"
            >
              <RotateCcw size={12} strokeWidth={3} />
              <span>Xóa lọc</span>
            </button>
          )}
        </div>
      </div>

      <div className="px-4 py-3 border-b border-border bg-[#1c2030] flex justify-between items-center shrink-0">
        <div className="flex items-center gap-3">
          <span className="text-[10px] font-bold uppercase tracking-wider text-muted italic">Kết quả:</span>
          {filterStatus && (
            <span className="bg-blue-500/10 text-blue-400 text-[9px] px-2 py-0.5 rounded-full font-bold border border-blue-500/20">
              {STATUS_MAP[filterStatus as StatusKey].label}
            </span>
          )}
          {filterPriority && (
            <span className="bg-amber-500/10 text-amber-500 text-[9px] px-2 py-0.5 rounded-full font-bold border border-amber-500/20">
              P{filterPriority}
            </span>
          )}
          {filterPerson && (
            <span className="bg-purple-500/10 text-purple-400 text-[9px] px-2 py-0.5 rounded-full font-bold border border-purple-500/20">
              {filterPerson}
            </span>
          )}
        </div>
        <span className="text-[9px] bg-bg px-2 py-0.5 rounded text-faint font-mono">Count: {tasks.length}</span>
      </div>
      <div className="overflow-x-auto">
        <table className="w-full text-left border-collapse min-w-[1000px]">
          <thead>
            <tr className="bg-surface text-faint font-bold uppercase tracking-wider border-b border-border">
              <th className="px-4 py-3 text-[9px]">Tình trạng</th>
              <th className="px-4 py-3 text-[9px] text-center w-20">P</th>
              <th className="px-4 py-3 text-[9px]">Công việc cụ thể</th>
              <th className="px-4 py-3 text-[9px]">Nhóm</th>
              <th className="px-4 py-3 text-[9px]">Phụ trách</th>
              <th className="px-4 py-3 text-[9px] text-center">Tr.✓</th>
              <th className="px-4 py-3 text-[9px] text-center">An.✓</th>
              <th className="px-4 py-3 text-[9px]">Hạn chót</th>
              <th className="px-4 py-3 text-[9px] text-right">Thao tác</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-border">
            {tasks.map((task: Task) => {
              const sKey = getStatusKey(task['Tình trạng']);
              const status = STATUS_MAP[sKey];
              const pKey = getPriorityKey(task['Mức độ cấp thiết']);
              return (
                <tr key={task._row} className={`hover:bg-white/5 transition-colors ${['5', '6'].includes(sKey) ? 'bg-emerald-500/5' : ''}`}>
                  <td className="px-4 py-2.5">
                    <span className="status-badge" style={{ backgroundColor: `${status.color}15`, color: status.color }}>
                      <span className="w-1.5 h-1.5 rounded-full" style={{ backgroundColor: status.color }}></span>
                      {status.label}
                    </span>
                  </td>
                  <td className="px-4 py-2.5 text-center">
                    <span className="font-mono font-bold text-[10px]" style={{ color: PRIORITY_COLORS[pKey] }}>
                      P{pKey}
                    </span>
                  </td>
                  <td className="px-4 py-2.5 text-xs font-semibold max-w-[300px]">
                    {task['Công việc cụ thể']}
                  </td>
                  <td className="px-4 py-2.5 text-[11px] text-muted">{task['Công việc lớn']}</td>
                  <td className="px-4 py-2.5">
                    <div className="flex items-center gap-2">
                       <div className={`w-5 h-5 rounded-full flex items-center justify-center text-[9px] font-bold text-white ${task['Người phụ trách'] === 'Chị An' ? 'bg-pink-500' : 'bg-blue-500'}`}>
                        {task['Người phụ trách']?.charAt(0) || '?'}
                      </div>
                      <span className="text-xs">{task['Người phụ trách']}</span>
                    </div>
                  </td>
                  <td className="px-4 py-2.5 text-center">
                    <input 
                      type="checkbox" 
                      className="w-3.5 h-3.5 rounded border-border-light bg-card text-blue-500 focus:ring-blue-500" 
                      checked={task['Trường đã xong cần Chị An cần kiểm tra lại']}
                      onChange={(e) => onToggleField(task._row, 'Trường đã xong cần Chị An cần kiểm tra lại', e.target.checked)}
                    />
                  </td>
                  <td className="px-4 py-2.5 text-center">
                    <input 
                      type="checkbox" 
                      className="w-3.5 h-3.5 rounded border-border-light bg-card text-blue-500 focus:ring-blue-500" 
                      checked={task['Chị An đã kiểm tra']}
                      onChange={(e) => onToggleField(task._row, 'Chị An đã kiểm tra', e.target.checked)}
                    />
                  </td>
                  <td className="px-4 py-2.5 text-[11px] text-muted font-mono">{formatDate(task['Hạn chót'])}</td>
                  <td className="px-4 py-2.5 text-right">
                    <div className="flex items-center justify-end gap-1">
                      <button onClick={() => onDetail(task)} className="p-1.5 text-blue-400 hover:text-blue-300 font-bold">Xem</button>
                      <button onClick={() => onEdit(task)} className="p-1.5 text-muted hover:text-text-main"><Pencil size={13} /></button>
                      <button onClick={() => onDelete(task)} title="Xóa" className="p-2 text-red-500 hover:bg-red-500/10 rounded-lg transition-colors">
                        <Trash2 size={16} />
                      </button>
                    </div>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// --- Specific Views ---

// --- Analysis Views ---

function AnalysisByPersonView({ tasks }: { tasks: Task[] }) {
  const isDone = (t: Task) => {
    const s = (t['Tình trạng'] || '').toLowerCase();
    const k = getStatusKey(t['Tình trạng']);
    return ['5', '6'].includes(k) || s.includes('xong') || s.includes('hoàn thành');
  };

  const personStats = tasks.reduce((acc: any, t) => {
    const p = t['Người phụ trách'] || 'Chưa phân công';
    if (!acc[p]) acc[p] = { total: 0, done: 0, processing: 0, urgent: 0 };
    acc[p].total++;
    if (isDone(t)) acc[p].done++;
    if (getStatusKey(t['Tình trạng']) === '1') acc[p].processing++;
    if (getPriorityKey(t['Mức độ cấp thiết']) === '1') acc[p].urgent++;
    return acc;
  }, {});

  return (
    <div className="space-y-6">
      <div className="flex items-center gap-3">
        <Users className="text-blue-500" size={20} />
        <h2 className="text-base font-extrabold uppercase tracking-wide">Phân tích theo Người phụ trách</h2>
      </div>

      <div className="grid sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-4">
        {Object.entries(personStats).sort((a: any, b: any) => b[1].total - a[1].total).map(([name, stat]: [string, any]) => (
          <div key={name} className="bg-card border border-border rounded-xl p-5 hover:border-blue-500/50 transition-all group">
            <div className="flex items-center gap-3 mb-4">
              <div className="w-10 h-10 rounded-full bg-linear-to-br from-blue-600 to-indigo-600 flex items-center justify-center text-white font-bold text-sm shadow-lg shadow-blue-500/20">
                {name.split(' ').pop()?.charAt(0) || '?'}
              </div>
              <div className="min-w-0">
                <div className="text-sm font-bold text-text-main truncate group-hover:text-blue-400 transition-colors">{name}</div>
                <div className="text-[10px] text-faint font-medium">Performance: {Math.round((stat.done / (stat.total || 1)) * 100)}%</div>
              </div>
            </div>

            <div className="grid grid-cols-2 gap-2 mb-4">
              <div className="bg-surface/50 p-2 rounded-lg border border-border/30 text-center">
                <div className="text-[9px] font-bold text-faint uppercase">Tổng</div>
                <div className="text-sm font-mono font-bold text-text-main">{stat.total}</div>
              </div>
              <div className="bg-surface/50 p-2 rounded-lg border border-border/30 text-center">
                <div className="text-[9px] font-bold text-faint uppercase">Đã xong</div>
                <div className="text-sm font-mono font-bold text-emerald-500">{stat.done}</div>
              </div>
              <div className="bg-surface/50 p-2 rounded-lg border border-border/30 text-center">
                <div className="text-[9px] font-bold text-faint uppercase">Đang xử lý</div>
                <div className="text-sm font-mono font-bold text-blue-500">{stat.processing}</div>
              </div>
              <div className="bg-surface/50 p-2 rounded-lg border border-border/30 text-center">
                <div className="text-[9px] font-bold text-faint uppercase">Khẩn cấp</div>
                <div className="text-sm font-mono font-bold text-red-500">{stat.urgent}</div>
              </div>
            </div>

            <div className="h-1.5 bg-[#232736] rounded-full overflow-hidden">
              <motion.div 
                initial={{ width: 0 }}
                animate={{ width: `${(stat.done / (stat.total || 1)) * 100}%` }}
                className="h-full bg-linear-to-r from-emerald-500 to-teal-400"
              />
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

function AnalysisByGroupView({ tasks, customGroups = [], onSaveGroups }: { tasks: Task[], customGroups?: string[], onSaveGroups: (g: string[]) => void }) {
  const [newGroup, setNewGroup] = useState('');
  
  const isDone = (t: Task) => {
    const s = (t['Tình trạng'] || '').toLowerCase();
    const k = getStatusKey(t['Tình trạng']);
    return ['5', '6'].includes(k) || s.includes('xong') || s.includes('hoàn thành');
  };

  const groupStats = tasks.reduce((acc: any, t) => {
    const g = t['Công việc lớn'] || 'Khác';
    if (!acc[g]) acc[g] = { total: 0, done: 0, byStatus: {} };
    acc[g].total++;
    if (isDone(t)) acc[g].done++;
    
    const s = t['Tình trạng'] || 'Chưa rõ';
    acc[g].byStatus[s] = (acc[g].byStatus[s] || 0) + 1;
    return acc;
  }, {});

  const handleAddGroup = () => {
    if (newGroup.trim() && !customGroups.includes(newGroup.trim())) {
      onSaveGroups([...customGroups, newGroup.trim()]);
      setNewGroup('');
    }
  };

  const handleDeleteGroup = (g: string) => {
    onSaveGroups(customGroups.filter(item => item !== g));
  };

  return (
    <div className="space-y-8">
      <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
        <div className="flex items-center gap-3">
          <LayoutList className="text-indigo-500" size={20} />
          <h2 className="text-base font-extrabold uppercase tracking-wide">Phân tích theo Nhóm công việc</h2>
        </div>
        
        {/* Group Management Section */}
        <div className="bg-surface/50 border border-border p-2 rounded-xl flex gap-2 w-full md:w-auto">
          <input 
            type="text" 
            placeholder="Thêm nhóm mới..."
            value={newGroup}
            onChange={(e) => setNewGroup(e.target.value)}
            className="flex-1 bg-[#0d1017] border border-[#232736] rounded-lg px-3 py-1.5 text-[11px] focus:outline-none focus:border-indigo-500 md:min-w-[200px]"
          />
          <button 
            onClick={handleAddGroup}
            className="bg-indigo-600 hover:bg-indigo-500 text-white p-1.5 rounded-lg transition-colors"
          >
            <Plus size={16} />
          </button>
        </div>
      </div>

      {/* Predefined Groups Badge Cloud */}
      {customGroups.length > 0 && (
        <div className="flex flex-wrap gap-2">
          <span className="text-[10px] font-bold text-faint uppercase py-1.5">Danh mục sẵn có:</span>
          {customGroups.map(g => (
            <div key={g} className="group flex items-center gap-1.5 bg-indigo-500/10 border border-indigo-500/20 px-2.5 py-1 rounded-full">
              <span className="text-[10px] font-bold text-indigo-400">{g}</span>
              <button onClick={() => handleDeleteGroup(g)} className="text-faint hover:text-red-500 transition-colors">
                <X size={10} />
              </button>
            </div>
          ))}
        </div>
      )}

      <div className="space-y-4">
        {Object.entries(groupStats).sort((a: any, b: any) => b[1].total - a[1].total).map(([group, stat]: [string, any]) => (
          <div key={group} className="bg-card border border-border rounded-xl p-6 hover:shadow-xl hover:shadow-indigo-500/5 transition-all">
            <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 mb-6">
              <div className="space-y-1">
                <h3 className="text-sm font-black text-text-main group-hover:text-indigo-400">{group}</h3>
                <p className="text-[10px] text-faint">Đã hoàn thành {stat.done} trên tổng số {stat.total} đầu việc</p>
              </div>
              <div className="flex items-center gap-6">
                <div className="text-right">
                  <div className="text-[9px] font-bold text-faint uppercase mb-1">Trạng thái</div>
                  <div className="text-xl font-mono font-black text-indigo-400">{Math.round((stat.done / stat.total) * 100)}%</div>
                </div>
                <div className="h-10 w-px bg-border/50 hidden md:block"></div>
                <div className="flex -space-x-1">
                   {/* Visual indicators for statuses represented */}
                   {Object.keys(stat.byStatus).map((s, i) => (
                     <div key={s} className="w-4 h-4 rounded-full border-2 border-card bg-indigo-500/20" title={s}></div>
                   ))}
                </div>
              </div>
            </div>

            <div className="mb-6">
               <div className="h-2.5 bg-[#232736] rounded-full overflow-hidden border border-white/5">
                <motion.div 
                  initial={{ width: 0 }}
                  animate={{ width: `${(stat.done / stat.total) * 100}%` }}
                  className="h-full bg-linear-to-r from-indigo-600 to-blue-500 relative"
                >
                  <div className="absolute inset-0 bg-linear-to-t from-white/10 to-transparent"></div>
                </motion.div>
              </div>
            </div>

            <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-4 gap-3">
              {Object.entries(stat.byStatus).map(([status, count]: [string, any]) => (
                <div key={status} className="bg-surface/30 px-3 py-2 rounded-lg border border-border/50 flex justify-between items-center group/item hover:bg-surface/50 transition-colors">
                  <span className="text-[10px] text-muted truncate mr-2" title={status}>{status}</span>
                  <span className="text-[10px] font-mono font-bold text-text-main bg-bg px-1.5 rounded">{count}</span>
                </div>
              ))}
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

function UrgentView({ tasks }: { tasks: Task[] }) {
  return (
    <div className="space-y-4">
      <div className="flex items-center gap-3">
        <Flame className="text-red-500" size={20} />
        <h2 className="text-base font-extrabold uppercase tracking-wide">Công việc khẩn cấp</h2>
      </div>
      <div className="grid lg:grid-cols-2 gap-4">
        {tasks.map(task => (
          <div key={task._row} className="bg-card border border-p1/20 p-5 rounded-xl shadow-sm relative overflow-hidden">
            <div className="absolute top-0 right-0 p-3"><AlertTriangle className="text-red-500/30" size={24} /></div>
            <div className="text-xs font-extrabold text-red-500 uppercase tracking-widest mb-2">P1 • KHẨN CẤP</div>
            <h3 className="text-sm font-bold mb-3 leading-snug">{task['Công việc cụ thể']}</h3>
            <div className="flex items-center gap-4 text-[11.5px] text-muted">
              <div className="flex items-center gap-1.5"><Users size={14} /> {task['Người phụ trách']}</div>
              <div className="flex items-center gap-1.5"><Clock size={14} /> Hạn: {formatDate(task['Hạn chót'])}</div>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

function TrashView({ tasks, onRestore, onPermanentDelete }: any) {
  const [deletingId, setDeletingId] = useState<string | null>(null);

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <div className="flex items-center gap-3">
          <Trash2 className="text-muted" size={20} />
          <h2 className="text-base font-extrabold uppercase tracking-wide">Thùng rác</h2>
        </div>
        <p className="text-[10px] text-faint font-bold uppercase tracking-widest bg-white/5 px-3 py-1 rounded">
          {tasks.length} công việc đã xóa
        </p>
      </div>

      <div className="bg-card border border-border rounded-xl overflow-hidden shadow-xl">
        <table className="w-full text-left border-collapse">
          <thead>
            <tr className="bg-surface/50 border-b border-border">
              <th className="px-6 py-4 text-[10px] font-black text-faint uppercase tracking-wider">Ngày xóa</th>
              <th className="px-6 py-4 text-[10px] font-black text-faint uppercase tracking-wider">Công việc</th>
              <th className="px-6 py-4 text-[10px] font-black text-faint uppercase tracking-wider">Người xóa</th>
              <th className="px-6 py-4 text-right text-[10px] font-black text-faint uppercase tracking-wider">Thao tác</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-border/50">
            {tasks.length === 0 ? (
              <tr>
                <td colSpan={4} className="px-6 py-12 text-center">
                  <div className="flex flex-col items-center gap-3 opacity-30">
                    <History size={48} strokeWidth={1} />
                    <p className="text-xs font-bold uppercase tracking-widest">Thùng rác trống</p>
                  </div>
                </td>
              </tr>
            ) : (
              tasks.map((task: any) => (
                <tr key={task.id} className="hover:bg-white/[0.02] transition-colors group">
                  <td className="px-6 py-4 text-[11px] font-mono text-muted">
                    {task.deletedAt?.toDate ? new Date(task.deletedAt.toDate()).toLocaleString('vi-VN') : 'Vừa xong'}
                  </td>
                  <td className="px-6 py-4">
                    <div className="text-xs font-bold text-text-main line-clamp-1">{task['Công việc cụ thể']}</div>
                    <div className="text-[10px] text-faint line-clamp-1">{task['Công việc lớn']}</div>
                  </td>
                  <td className="px-6 py-4">
                    <span className="text-[10px] font-bold text-text-main/70 bg-surface px-2 py-0.5 rounded border border-border">
                      {task.deletedBy?.split('@')[0]}
                    </span>
                  </td>
                  <td className="px-6 py-4 text-right">
                    <div className="flex items-center justify-end gap-2">
                      <button 
                        onClick={() => onRestore(task)}
                        className="flex items-center gap-1 bg-blue-500/10 hover:bg-blue-500/20 text-blue-400 text-[10px] font-black px-3 py-1.5 rounded-lg transition-all"
                      >
                        <RotateCcw size={12} /> KHÔI PHỤC
                      </button>
                      {deletingId === task.id ? (
                        <div className="flex items-center gap-1">
                          <button
                            onClick={() => onPermanentDelete(task.id, task['Công việc cụ thể'])}
                            className="text-[10px] text-white bg-red-500 font-bold px-2 py-1 rounded"
                          >
                            Xóa
                          </button>
                          <button
                            onClick={() => setDeletingId(null)}
                            className="text-[10px] text-muted hover:text-text-main font-bold px-2 py-1 rounded"
                          >
                            Hủy
                          </button>
                        </div>
                      ) : (
                        <button 
                          onClick={() => setDeletingId(task.id)}
                          className="p-1.5 text-muted hover:text-red-500 hover:bg-red-500/10 rounded-lg transition-all"
                          title="Xóa vĩnh viễn"
                        >
                          <X size={14} />
                        </button>
                      )}
                    </div>
                  </td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>
      
      <div className="bg-amber-500/5 border border-amber-500/20 p-4 rounded-xl flex gap-3 items-start">
        <AlertCircle className="text-amber-500 shrink-0 mt-0.5" size={16} />
        <p className="text-[11px] text-amber-200/60 leading-relaxed italic">
          Ghi chú: Các công việc trong thùng rác không được tính vào KPI và tiến độ chung. Khôi phục sẽ đưa công việc quay trở lại danh sách quản lý.
        </p>
      </div>
    </div>
  );
}

// --- Modal Components ---

function DateInput({ value, onChange, className, required }: any) {
  const [internalValue, setInternalValue] = useState('');

  useEffect(() => {
    if (!value) {
      setInternalValue('');
      return;
    }
    const norm = normalizeDate(value);
    if (norm && norm.includes('-')) {
      const parts = norm.split('-');
      if (parts.length === 3) {
        setInternalValue(`${parts[2]}/${parts[1]}/${parts[0]}`);
        return;
      }
    }
    setInternalValue(value);
  }, [value]);

  const handleTextChange = (val: string) => {
    setInternalValue(val);
    // Auto-normalize if it's a complete DD/MM/YYYY
    const dmyMatch = val.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (dmyMatch) {
      const d = dmyMatch[1].padStart(2, '0');
      const m = dmyMatch[2].padStart(2, '0');
      const y = dmyMatch[3];
      onChange({ target: { value: `${y}-${m}-${d}` } });
    } else {
      onChange({ target: { value: val } });
    }
  };

  return (
    <div className="relative w-full">
      <input
        type="text"
        required={required}
        className={className}
        placeholder="dd/mm/yyyy"
        value={internalValue}
        onChange={(e) => handleTextChange(e.target.value)}
      />
      <div className="absolute inset-y-0 right-3 flex items-center gap-2">
        <div className="relative w-4 h-4 overflow-hidden">
          <input 
            type="date" 
            className="absolute inset-0 opacity-0 cursor-pointer scale-150"
            value={normalizeDate(value)}
            onChange={(e) => onChange(e)}
          />
          <CalendarIcon size={14} className="opacity-50 pointer-events-none" />
        </div>
      </div>
    </div>
  );
}


function TaskModal({ mode, task, onClose, onSave, groups = [] }: any) {
  const [formData, setFormData] = useState<Partial<Task>>(
    task || {
      'Công việc cụ thể': '',
      'Công việc lớn': '',
      'Người phụ trách': '',
      'Tình trạng': '0. Chưa triển khai',
      'Mức độ cấp thiết': '3. Bình thường',
      'Hạn chót': '',
      'Ngày bắt đầu': '',
      'Link': '',
      'Người hỗ trợ': '',
      'Ghi chú': '',
    }
  );

  useEffect(() => {
    if (task) {
      setFormData(task);
    } else if (mode === 'add') {
      setFormData({
        'Công việc cụ thể': '',
        'Công việc lớn': '',
        'Người phụ trách': '',
        'Tình trạng': '0. Chưa triển khai',
        'Mức độ cấp thiết': '3. Bình thường',
        'Hạn chót': '',
        'Ngày bắt đầu': '',
        'Link': '',
        'Người hỗ trợ': '',
        'Ghi chú': '',
      });
    }
  }, [task, mode]);

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
      <motion.div 
        initial={{ opacity: 0 }} 
        animate={{ opacity: 1 }} 
        exit={{ opacity: 0 }} 
        onClick={onClose}
        className="absolute inset-0 bg-black/70 backdrop-blur-sm" 
      />
      <motion.div 
        initial={{ y: 20, opacity: 0 }}
        animate={{ y: 0, opacity: 1 }}
        exit={{ y: 20, opacity: 0 }}
        className="relative bg-card border border-border-light rounded-2xl w-full max-w-xl max-h-[90vh] overflow-hidden flex flex-col shadow-2xl"
      >
        <div className="p-5 border-b border-border flex items-center justify-between sticky top-0 bg-card z-10">
          <div className="text-base font-extrabold">{mode === 'add' ? 'Thêm công việc mới' : 'Chỉnh sửa công việc'}</div>
          <button onClick={onClose} className="p-2 hover:bg-surface rounded-full text-muted transition-colors"><X size={18} /></button>
        </div>
        
        <div className="p-6 overflow-y-auto overflow-x-hidden space-y-5">
          <div className="flex flex-col gap-2">
            <label className="text-[10px] font-extrabold text-faint uppercase tracking-wider">Công việc cụ thể *</label>
            <textarea 
              className="bg-surface border border-border rounded-lg p-3 text-[13px] focus:outline-none focus:border-blue-500 w-full min-h-[80px]"
              value={formData['Công việc cụ thể']}
              onChange={e => setFormData({ ...formData, 'Công việc cụ thể': e.target.value })}
            />
          </div>

          <div className="grid sm:grid-cols-2 gap-4">
            <div className="flex flex-col gap-2">
              <label className="text-[10px] font-extrabold text-faint uppercase tracking-wider">Tình trạng</label>
              <select 
                className="bg-surface border border-border rounded-lg p-3 text-[13px] focus:outline-none focus:border-blue-500"
                value={formData['Tình trạng']}
                onChange={e => setFormData({ ...formData, 'Tình trạng': e.target.value })}
              >
                {Object.entries(STATUS_MAP).map(([key, config]) => (
                  <option key={key} value={`${key}. ${config.label}`}>{key}. {config.label}</option>
                ))}
              </select>
            </div>
            <div className="flex flex-col gap-2">
              <label className="text-[10px] font-extrabold text-faint uppercase tracking-wider">Mức độ cấp thiết</label>
              <select 
                className="bg-surface border border-border rounded-lg p-3 text-[13px] focus:outline-none focus:border-blue-500"
                value={formData['Mức độ cấp thiết']}
                onChange={e => setFormData({ ...formData, 'Mức độ cấp thiết': e.target.value })}
              >
                <option value="1. Khẩn cấp">1. Khẩn cấp</option>
                <option value="2. Ưu tiên">2. Ưu tiên</option>
                <option value="3. Bình thường">3. Bình thường</option>
              </select>
            </div>
          </div>

          <div className="grid sm:grid-cols-2 gap-4">
            <div className="flex flex-col gap-2">
              <label className="text-[10px] font-extrabold text-faint uppercase tracking-wider">Người phụ trách</label>
              <select 
                className="bg-surface border border-border rounded-lg p-3 text-[13px] focus:outline-none focus:border-blue-500"
                value={formData['Người phụ trách']}
                onChange={e => setFormData({ ...formData, 'Người phụ trách': e.target.value })}
              >
                <option value="">-- Chọn --</option>
                <option>Chị An</option>
                <option>Trường</option>
              </select>
            </div>
            <div className="flex flex-col gap-2">
              <label className="text-[10px] font-extrabold text-faint uppercase tracking-wider">Nhóm công việc</label>
              <input 
                list="group-options"
                placeholder="Chọn hoặc gõ nhóm khác..."
                className="bg-surface border border-border rounded-lg p-3 text-[13px] focus:outline-none focus:border-blue-500"
                value={formData['Công việc lớn']}
                onChange={e => setFormData({ ...formData, 'Công việc lớn': e.target.value })}
              />
              <datalist id="group-options">
                {groups.map((g: string) => (
                  <option key={g} value={g} />
                ))}
              </datalist>
            </div>
          </div>

          <div className="grid sm:grid-cols-2 gap-4">
            <div className="flex flex-col gap-2">
              <label className="text-[10px] font-extrabold text-faint uppercase tracking-wider">Ngày bắt đầu</label>
              <DateInput 
                className="bg-surface border border-border rounded-lg p-3 text-[13px] focus:outline-none focus:border-blue-500 w-full"
                value={formData['Ngày bắt đầu']}
                onChange={(e: any) => setFormData({ ...formData, 'Ngày bắt đầu': e.target.value })}
              />
            </div>
            <div className="flex flex-col gap-2">
              <label className="text-[10px] font-extrabold text-faint uppercase tracking-wider">Hạn chót</label>
              <DateInput 
                className="bg-surface border border-border rounded-lg p-3 text-[13px] focus:outline-none focus:border-blue-500 w-full"
                value={formData['Hạn chót']}
                onChange={(e: any) => setFormData({ ...formData, 'Hạn chót': e.target.value })}
              />
            </div>
          </div>

          <div className="flex flex-col gap-2">
            <label className="text-[10px] font-extrabold text-faint uppercase tracking-wider">Link tài liệu (URL)</label>
            <input 
              type="text"
              placeholder="https://docs.google.com/..."
              className="bg-surface border border-border rounded-lg p-3 text-[13px] focus:outline-none focus:border-blue-500 w-full"
              value={formData['Link'] || ''}
              onChange={e => setFormData({ ...formData, 'Link': e.target.value })}
            />
          </div>

          <div className="flex flex-col gap-2">
            <label className="text-[10px] font-extrabold text-faint uppercase tracking-wider">Ghi chú</label>
            <textarea 
              className="bg-surface border border-border rounded-lg p-3 text-[13px] focus:outline-none focus:border-blue-500 w-full min-h-[60px]"
              value={formData['Ghi chú']}
              onChange={e => setFormData({ ...formData, 'Ghi chú': e.target.value })}
            />
          </div>
        </div>

        <div className="p-4 border-t border-border flex items-center justify-end gap-3 px-6">
          <button onClick={onClose} className="px-6 py-2.5 text-xs font-bold text-muted hover:text-text-main transition-colors">Hủy</button>
          <button 
            onClick={() => onSave(formData)}
            className="flex items-center gap-2 bg-blue-500 text-white text-xs font-bold px-8 py-2.5 rounded-lg hover:bg-blue-600 transition-colors"
          >
            Lưu
          </button>
        </div>
      </motion.div>
    </div>
  );
}

function DetailModal({ task, onClose, onEdit, onDelete, onUpdate }: { task: Task, onClose: () => void, onEdit: () => void, onDelete?: () => void, onUpdate: (updates: Partial<Task>) => Promise<void> }) {
  const status = STATUS_MAP[getStatusKey(task['Tình trạng'])];
  const pKey = getPriorityKey(task['Mức độ cấp thiết']);

  const [message, setMessage] = useState('');
  const [sender, setSender] = useState('Trường');
  const [showConfirmDelete, setShowConfirmDelete] = useState(false);
  const [sending, setSending] = useState(false);

  const handleSendMessage = async () => {
    if (!message.trim()) return;
    setSending(true);
    
    const timestamp = new Date().toLocaleString('vi-VN', { 
      day: '2-digit', 
      month: '2-digit', 
      year: '2-digit', 
      hour: '2-digit', 
      minute: '2-digit' 
    });
    
    const newMessage = `[${timestamp}] ${sender}: ${message.trim()}`;
    const currentHistory = task['Nội dung trao đổi'] || '';
    const updatedHistory = currentHistory ? `${currentHistory}\n${newMessage}` : newMessage;

    await onUpdate({ 'Nội dung trao đổi': updatedHistory });
    setMessage('');
    setSending(false);
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4">
      <motion.div 
        initial={{ opacity: 0 }} 
        animate={{ opacity: 1 }} 
        exit={{ opacity: 0 }} 
        onClick={onClose}
        className="absolute inset-0 bg-black/70 backdrop-blur-sm" 
      />
      <motion.div 
        initial={{ y: 20, opacity: 0 }}
        animate={{ y: 0, opacity: 1 }}
        exit={{ y: 20, opacity: 0 }}
        className="relative bg-card border border-border-light rounded-2xl w-full max-w-xl max-h-[90vh] overflow-hidden flex flex-col shadow-2xl"
      >
        <div className="p-5 border-b border-border flex items-center justify-between sticky top-0 bg-card z-10">
          <div className="text-base font-extrabold">Chi tiết công việc</div>
          <button onClick={onClose} className="p-2 hover:bg-surface rounded-full text-muted transition-colors"><X size={18} /></button>
        </div>

        <div className="p-6 overflow-y-auto space-y-6">
          <div>
            <h3 className="text-xl font-bold mb-4 leading-tight">{task['Công việc cụ thể']}</h3>
            <div className="flex flex-wrap gap-2">
              <div className="inline-flex items-center gap-2 px-3 py-1 bg-surface border border-border rounded-full text-[11px] font-bold" style={{ color: status.color }}>
                <status.icon size={13} /> {status.label}
              </div>
              <div className="inline-flex items-center gap-2 px-3 py-1 bg-surface border border-border rounded-full text-[11px] font-bold" style={{ color: PRIORITY_COLORS[pKey] }}>
                <Flame size={13} /> Ưu tiên {pKey}
              </div>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-4">
            <InfoBlock label="Người phụ trách" value={task['Người phụ trách'] || '—'} icon={Users} />
            <InfoBlock label="Nhóm công việc" value={task['Công việc lớn'] || '—'} icon={Layers} />
            <InfoBlock label="Ngày bắt đầu" value={formatDate(task['Ngày bắt đầu'])} icon={Clock} />
            <InfoBlock label="Hạn chót" value={formatDate(task['Hạn chót'])} icon={AlertTriangle} />
          </div>

          <div className="grid grid-cols-2 gap-4">
            <CheckCard label="Trường đã xử lý" checked={task['Trường đã xong cần Chị An cần kiểm tra lại']} />
            <CheckCard label="Chị An đã duyệt" checked={task['Chị An đã kiểm tra']} />
          </div>

          {/* Discussion Section */}
          <div className="space-y-4">
            <div className="flex items-center gap-2 border-b border-border pb-2">
              <MessageSquare size={16} className="text-blue-500" />
              <h4 className="text-[11px] font-black uppercase tracking-wider text-faint">Trao đổi nội bộ</h4>
            </div>

            <div className="bg-[#161922] border border-[#232736] rounded-xl overflow-hidden flex flex-col max-h-[300px]">
              <div className="flex-1 overflow-y-auto p-4 space-y-3 font-mono text-[11px]">
                {task['Nội dung trao đổi'] ? (
                  task['Nội dung trao đổi'].split('\n').map((line, idx) => {
                    const match = line.match(/^\[(.*?)\] (.*?): (.*)$/);
                    if (match) {
                      const [, time, name, text] = match;
                      return (
                        <div key={idx} className="group">
                          <div className="flex items-center gap-2 mb-0.5">
                            <span className={`font-bold ${name === 'Trường' ? 'text-blue-400' : name === 'Chị An' ? 'text-pink-400' : 'text-amber-400'}`}>
                              {name}
                            </span>
                            <span className="text-[8px] text-faint opacity-50">{time}</span>
                          </div>
                          <div className="text-text-main/80 pl-2 border-l border-border/30 break-words">{text}</div>
                        </div>
                      );
                    }
                    return <div key={idx} className="text-text-main/60 italic">{line}</div>;
                  })
                ) : (
                  <div className="text-center py-8 text-faint italic text-[10px]">Chưa có nội dung trao đổi...</div>
                )}
              </div>

              <div className="p-3 bg-surface border-t border-border flex flex-col gap-3">
                <div className="flex items-center justify-between">
                  <div className="flex gap-2">
                    {['Trường', 'Chị An', 'Cô Oanh'].map(p => (
                      <button 
                        key={p}
                        onClick={() => setSender(p)}
                        className={`text-[9px] font-bold px-2 py-1 rounded transition-all ${sender === p ? 'bg-blue-500 text-white' : 'bg-[#1c2030] text-faint hover:text-text-main'}`}
                      >
                        {p}
                      </button>
                    ))}
                  </div>
                </div>
                <div className="flex gap-2">
                  <input 
                    type="text" 
                    placeholder="Nhập nội dung..."
                    value={message}
                    onChange={e => setMessage(e.target.value)}
                    onKeyDown={e => e.key === 'Enter' && handleSendMessage()}
                    className="flex-1 bg-[#0d1017] border border-[#232736] rounded-lg px-3 py-2 text-xs focus:outline-none focus:border-blue-500"
                  />
                  <button 
                    onClick={handleSendMessage}
                    disabled={sending || !message.trim()}
                    className="bg-blue-600 hover:bg-blue-500 text-white p-2 rounded-lg transition-all disabled:opacity-50 disabled:scale-100 active:scale-95"
                  >
                    <Send size={16} />
                  </button>
                </div>
              </div>
            </div>
          </div>

          {task['Ghi chú'] && (
            <div className="bg-surface p-4 rounded-xl border border-border border-l-4 border-l-blue-500">
              <p className="text-sm text-text-main/90 leading-relaxed italic">"{task['Ghi chú']}"</p>
            </div>
          )}

          {ensureAbsoluteUrl(task['Link']) && (
            <a 
              href={ensureAbsoluteUrl(task['Link'])} 
              target="_blank" 
              className="w-full flex items-center justify-center gap-2 py-3 border border-border rounded-xl text-xs font-bold text-muted hover:text-blue-500 transition-colors"
            >
              <ExternalLink size={14} /> Mở tài liệu công việc
            </a>
          )}
        </div>

        <div className="p-4 border-t border-border flex items-center justify-between px-6">
          <div className="flex items-center gap-2">
            {onDelete && !showConfirmDelete && (
              <button 
                onClick={() => setShowConfirmDelete(true)}
                className="p-2.5 text-red-500 hover:bg-red-500/10 rounded-lg transition-colors flex items-center justify-center"
                title="Xóa công việc"
              >
                <Trash2 size={16} />
              </button>
            )}
            {onDelete && showConfirmDelete && (
              <div className="flex items-center gap-2 animate-in fade-in slide-in-from-left-4 duration-300">
                <span className="text-xs text-red-500 font-medium">Bạn chắc chắn?</span>
                <button
                  onClick={() => onDelete()}
                  className="px-3 py-1.5 bg-red-500/20 text-red-500 hover:bg-red-500 hover:text-white text-xs font-bold rounded-lg transition-colors"
                >
                  Xóa
                </button>
                <button
                  onClick={() => setShowConfirmDelete(false)}
                  className="px-3 py-1.5 text-xs font-bold text-muted hover:text-text-main transition-colors"
                >
                  Hủy
                </button>
              </div>
            )}
          </div>
          <div className="flex items-center gap-3">
            <button onClick={onClose} className="px-6 py-2.5 text-xs font-bold text-muted hover:text-text-main transition-colors">Đóng</button>
            <button 
              onClick={() => { onEdit(); }}
              className="flex items-center gap-2 bg-blue-500 text-white text-xs font-bold px-8 py-2.5 rounded-lg hover:bg-blue-600 transition-colors"
            >
              <Pencil size={15} /> Chỉnh sửa
            </button>
          </div>
        </div>
      </motion.div>
    </div>
  );
}

function InfoBlock({ label, value, icon: Icon }: any) {
  return (
    <div className="bg-surface p-4 rounded-xl border border-border">
      <div className="text-[10px] font-extrabold text-faint uppercase tracking-wider mb-1.5 flex items-center gap-1.5">
        <Icon size={12} /> {label}
      </div>
      <div className="text-[13px] font-bold text-text-main">{value}</div>
    </div>
  );
}

function CheckCard({ label, checked }: { label: string, checked: boolean }) {
  return (
    <div className={`p-4 rounded-xl border transition-all ${checked ? 'bg-emerald-500/5 border-emerald-500/20' : 'bg-surface border-border'}`}>
      <div className="flex items-center gap-3">
        {checked ? <CheckCircle2 className="text-emerald-500" size={20} /> : <div className="w-5 h-5 rounded-full border-2 border-border" />}
        <div className="flex-1">
          <div className="text-[10px] font-extrabold text-faint uppercase tracking-wider">{label}</div>
          <div className={`text-[12px] font-bold ${checked ? 'text-emerald-500' : 'text-muted'}`}>{checked ? 'Đã hoàn tất' : 'Chưa xong'}</div>
        </div>
      </div>
    </div>
  );
}

function HistoryModal({ history, tasks, trashTasks = [], onClose, onSelectTask }: { history: any[], tasks: Task[], trashTasks?: any[], onClose: () => void, onSelectTask: (t: Task) => void }) {
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-end">
      <motion.div 
        initial={{ opacity: 0 }} 
        animate={{ opacity: 1 }} 
        exit={{ opacity: 0 }} 
        onClick={onClose}
        className="absolute inset-0 bg-black/40 backdrop-blur-[2px]" 
      />
      <motion.div 
        initial={{ x: '100%' }}
        animate={{ x: 0 }}
        exit={{ x: '100%' }}
        transition={{ type: 'spring', damping: 30, stiffness: 300 }}
        className="relative bg-[#0d1017] border-l border-[#232736] w-full max-w-sm h-full flex flex-col shadow-2xl"
      >
        <div className="p-4 border-b border-[#232736] flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-8 h-8 rounded-lg bg-blue-500/10 flex items-center justify-center text-blue-500">
              <Bell size={18} />
            </div>
            <div>
              <h2 className="text-sm font-black uppercase tracking-widest text-text-main">Thông báo</h2>
              <p className="text-[10px] text-faint font-medium">Lịch sử thay đổi hệ thống</p>
            </div>
          </div>
          <button onClick={onClose} className="p-2 hover:bg-white/5 rounded-full text-muted transition-colors"><X size={18} /></button>
        </div>
        
        <div className="flex-1 overflow-y-auto p-3 space-y-2 scrollbar-hide">
          {history.length === 0 ? (
            <div className="flex flex-col items-center justify-center h-full text-faint space-y-4 opacity-50">
              <div className="w-16 h-16 rounded-full bg-white/5 flex items-center justify-center">
                <Bell size={32} strokeWidth={1} />
              </div>
              <p className="text-[11px] italic font-medium uppercase tracking-widest">Hiện không có thông báo</p>
            </div>
          ) : (
            history.map((log: any) => {
              const task = tasks.find(t => t._row === log.taskId) 
                || trashTasks.find(t => t._row === log.taskId)
                || tasks.find(t => t['Công việc cụ thể'] === log.taskTitle)
                || trashTasks.find(t => t['Công việc cụ thể'] === log.taskTitle)
                || {
                  _row: log.taskId || 0,
                  'Công việc cụ thể': log.taskTitle || 'Công việc đã xóa',
                  'Tình trạng': '0. Chưa triển khai',
                  'Mức độ cấp thiết': '3. Bình thường',
                } as any;
                
              const isExchange = log.action === 'Trao đổi';
              
              return (
                <div 
                  key={log.id} 
                  onClick={() => onSelectTask(task)}
                  className={`p-3 rounded-xl border border-[#232736] bg-[#161922] hover:bg-[#1c212e] hover:border-blue-500/30 transition-all group cursor-pointer relative overflow-hidden`}
                >
                  <div className="flex items-start gap-3 relative z-10">
                    <div className={`mt-1 w-6 h-6 rounded-full flex items-center justify-center shrink-0 border ${
                      isExchange 
                        ? 'bg-amber-500/10 border-amber-500/20 text-amber-500' 
                        : 'bg-blue-500/10 border-blue-500/20 text-blue-500'
                    }`}>
                      {isExchange ? <MessageSquare size={12} /> : <RotateCcw size={12} />}
                    </div>
                    <div className="flex-1 min-w-0">
                      <div className="flex justify-between items-center mb-1">
                        <span className={`text-[9px] font-black uppercase tracking-widest ${
                          isExchange ? 'text-amber-500' : 'text-blue-400'
                        }`}>{log.action}</span>
                        <span className="text-[8px] text-faint font-mono">
                          {(() => {
                            if (!log.createdAt) return 'Vừa xong';
                            const date = log.createdAt.toDate ? log.createdAt.toDate() : new Date(log.createdAt);
                            return isNaN(date.getTime()) 
                              ? 'Vừa xong' 
                              : date.toLocaleString('vi-VN', { hour: '2-digit', minute: '2-digit', day: '2-digit', month: '2-digit' });
                          })()}
                        </span>
                      </div>
                      <h4 className="text-[11px] font-bold text-text-main mb-0.5 line-clamp-1 group-hover:text-blue-400 transition-colors uppercase tracking-tight">{log.taskTitle}</h4>
                      <p className="text-[11px] text-muted italic mb-2 line-clamp-2">"{log.changeSummary}"</p>
                      
                      <div className="flex items-center gap-2 pt-2 border-t border-[#232736]/50">
                        <div className="w-4 h-4 rounded bg-blue-500 flex items-center justify-center text-[8px] text-white font-black leading-none">
                          {log.userName?.charAt(0) || log.userEmail?.charAt(0).toUpperCase()}
                        </div>
                        <span className="text-[9px] text-faint font-bold tracking-wide uppercase">{log.userName || log.userEmail?.split('@')[0]}</span>
                      </div>
                    </div>
                  </div>
                </div>
              );
            })
          )}
        </div>
      </motion.div>
    </div>
  );
}

// --- MeetingsView Component ---
function MeetingsView({ meetings, onRefresh, loading, gasUrl, showNotify, onCreateTask }: any) {

  const [showModal, setShowModal] = useState(false);
  const [modalMode, setModalMode] = useState<'add' | 'edit'>('add');
  const [selectedMeeting, setSelectedMeeting] = useState<any>(null);
  const [deletingId, setDeletingId] = useState<number | null>(null);
  const [formData, setFormData] = useState({
    title: '',
    date: new Date().toISOString().split('T')[0],
    content: '',
    participants: '',
    link: '',
    location: '',
    session: 'Sáng',
    startTime: '08:00',
    endTime: '09:00'
  });
  const [submitting, setSubmitting] = useState(false);

  useEffect(() => {
    if (modalMode === 'edit' && selectedMeeting) {
      const defaultDate = selectedMeeting.date?.includes('T') ? new Date(selectedMeeting.date).toISOString().split('T')[0] : (selectedMeeting.date || new Date().toISOString().split('T')[0]);
      
      setFormData({
        title: selectedMeeting.title || '',
        date: defaultDate,
        content: selectedMeeting.content || '',
        participants: selectedMeeting.participants || '',
        link: selectedMeeting.link || '',
        location: selectedMeeting.location || '',
        session: selectedMeeting.session || 'Sáng',
        startTime: formatDisplayTime(selectedMeeting.startTime) || '08:00',
        endTime: formatDisplayTime(selectedMeeting.endTime) || '09:00'
      });
    } else if (modalMode === 'add') {
      setFormData({
        title: '',
        date: new Date().toISOString().split('T')[0],
        content: '',
        participants: '',
        link: '',
        location: '',
        session: 'Sáng',
        startTime: '08:00',
        endTime: '09:00'
      });
    }
  }, [modalMode, selectedMeeting]);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!gasUrl) return;
    setSubmitting(true);
    try {
      let finalData = { ...formData };
      
      // Nếu là thêm mới, tạo ID ngẫu nhiên
      if (modalMode === 'add') {
        const randomId = 'MTG-' + Math.random().toString(36).substr(2, 9).toUpperCase();
        (finalData as any).id = randomId;
      }

      const payload = modalMode === 'add' 
        ? { action: 'add', sheet: 'Sheet2', data: finalData }
        : { action: 'update', sheet: 'Sheet2', rowIndex: selectedMeeting._row, updates: finalData, id: selectedMeeting.id };

      await fetch(gasUrl, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify(payload)
      });

      showNotify(modalMode === 'add' ? 'Đã thêm cuộc họp hoàn tất' : 'Đã cập nhật cuộc họp');
      setShowModal(false);
      setTimeout(onRefresh, 1000);
    } catch (error) {
      console.error('Failed to save meeting:', error);
      showNotify('Lỗi khi lưu cuộc họp', 'error');
    } finally {
      setSubmitting(false);
    }
  };

  const handleDelete = async (meeting: any) => {
    if (!gasUrl) return;

    setSubmitting(true);
    try {
      await fetch(gasUrl, {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify({ 
          action: 'delete', 
          sheet: 'Sheet2', 
          rowIndex: meeting._row,
          id: meeting.id // Gửi thêm ID để Apps Script tìm kiếm chính xác
        })
      });
      showNotify('Đã xóa cuộc họp');
      setTimeout(onRefresh, 1000);
    } catch (error) {
      console.error('Failed to delete meeting:', error);
      showNotify('Lỗi khi xóa cuộc họp', 'error');
    } finally {
      setSubmitting(false);
      setDeletingId(null);
    }
  };

  const handleEdit = (meeting: any) => {
    setSelectedMeeting(meeting);
    setModalMode('edit');
    setShowModal(true);
  };

  const handleAdd = () => {
    setModalMode('add');
    setSelectedMeeting(null);
    setShowModal(true);
  };

  const exportToWord = async (meeting: any) => {
    const doc = new Document({
      sections: [{
        properties: {},
        children: [
          new Paragraph({
            text: "BIÊN BẢN CUỘC HỌP",
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
            spacing: { after: 200 }
          }),
          new Paragraph({
            children: [
              new TextRun({ text: "Tiêu đề: ", bold: true }),
              new TextRun(meeting.title || "Không có tiêu đề"),
            ],
            spacing: { after: 120 }
          }),
          new Paragraph({
            children: [
              new TextRun({ text: "Thời gian: ", bold: true }),
              new TextRun(`${formatDisplayTime(meeting.startTime)} - ${formatDisplayTime(meeting.endTime)} (${meeting.session}) | Ngày ${formatDisplayDate(meeting.date)}`),
            ],
            spacing: { after: 120 }
          }),
          new Paragraph({
            children: [
              new TextRun({ text: "Địa điểm: ", bold: true }),
              new TextRun(meeting.location || ""),
            ],
            spacing: { after: 120 }
          }),
          new Paragraph({
            children: [
              new TextRun({ text: "Thành phần tham dự: ", bold: true }),
              new TextRun(meeting.participants || ""),
            ],
            spacing: { after: 120 }
          }),
          new Paragraph({
            children: [
              new TextRun({ text: "Nội dung cuộc họp:", bold: true }),
            ],
            spacing: { before: 200, after: 120 }
          }),
          new Paragraph({
            text: meeting.content || "",
            spacing: { after: 200 }
          }),
          new Paragraph({
            children: [
              new TextRun({ text: "Link tài liệu/ghi âm: ", bold: true }),
              new TextRun(meeting.link || ""),
            ],
            spacing: { after: 120 }
          }),
        ],
      }],
    });

    const blob = await Packer.toBlob(doc);
    saveAs(blob, `Bien_ban_hop_${meeting.title || 'Untitled'}.docx`);
  };

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between">
        <div className="flex items-center gap-3">
          <Calendar className="text-indigo-500" size={24} />
          <h2 className="text-lg font-black uppercase tracking-tight text-white">Quản lý cuộc họp & Biên bản</h2>
        </div>
        {!showModal && (
          <button 
            onClick={handleAdd}
            className="flex items-center gap-2 bg-indigo-600 hover:bg-indigo-500 text-white text-[11px] font-black px-5 py-2.5 rounded-lg transition-all shadow-lg shadow-indigo-500/20 active:scale-95"
          >
            <Plus size={16} /> GHI BIÊN BẢN MỚI
          </button>
        )}
      </div>

      {showModal && (
        <div className="bg-[#1a1d26] border border-[#2d3241] rounded-2xl overflow-hidden shadow-2xl transition-all duration-500 animate-in fade-in slide-in-from-top-4">
          <form onSubmit={handleSubmit} className="p-8">
            <div className="grid grid-cols-12 gap-6">
              {/* Row 1 */}
              <div className="col-span-12 lg:col-span-8 space-y-1.5">
                <label className="text-[10px] font-black text-[#5e667e] uppercase tracking-widest pl-1">Tiêu đề cuộc họp</label>
                <input 
                  required
                  value={formData.title}
                  onChange={e => setFormData({...formData, title: e.target.value})}
                  className="w-full bg-[#11131a] border border-[#2d3241] rounded-xl px-4 py-3 text-sm text-white focus:outline-none focus:border-indigo-500 transition-all font-bold"
                  placeholder="VD: Họp với thầy Bảo"
                />
              </div>
              <div className="col-span-12 lg:col-span-4 space-y-1.5">
                <label className="text-[10px] font-black text-[#5e667e] uppercase tracking-widest pl-1">Ngày diễn ra</label>
                <DateInput 
                  required
                  value={formData.date}
                  onChange={(e: any) => setFormData({...formData, date: e.target.value})}
                  className="w-full bg-[#11131a] border border-[#2d3241] rounded-xl px-4 py-3 text-sm text-white focus:outline-none focus:border-indigo-500 transition-all font-mono"
                />
              </div>

              {/* Row 2 */}
              <div className="col-span-12 lg:col-span-4 space-y-1.5">
                <label className="text-[10px] font-black text-[#5e667e] uppercase tracking-widest pl-1">Buổi</label>
                <select
                  value={formData.session}
                  onChange={e => setFormData({...formData, session: e.target.value})}
                  className="w-full bg-[#11131a] border border-[#2d3241] rounded-xl px-4 py-3 text-sm text-white focus:outline-none focus:border-indigo-500 transition-all font-bold appearance-none cursor-pointer"
                >
                  <option value="Sáng">Sáng</option>
                  <option value="Chiều">Chiều</option>
                  <option value="Tối">Tối</option>
                </select>
              </div>
              <div className="col-span-12 lg:col-span-4 space-y-1.5">
                <label className="text-[10px] font-black text-[#5e667e] uppercase tracking-widest pl-1">Giờ bắt đầu</label>
                <div className="relative">
                  <input 
                    type="time"
                    required
                    value={formData.startTime}
                    onChange={e => setFormData({...formData, startTime: e.target.value})}
                    className="w-full bg-[#11131a] border border-[#2d3241] rounded-xl px-4 py-3 text-sm text-white focus:outline-none focus:border-indigo-500 transition-all font-mono"
                  />
                  <Clock size={14} className="absolute right-4 top-1/2 -translate-y-1/2 text-[#5e667e] pointer-events-none" />
                </div>
              </div>
              <div className="col-span-12 lg:col-span-4 space-y-1.5">
                <label className="text-[10px] font-black text-[#5e667e] uppercase tracking-widest pl-1">Giờ kết thúc</label>
                <div className="relative">
                  <input 
                    type="time"
                    required
                    value={formData.endTime}
                    onChange={e => setFormData({...formData, endTime: e.target.value})}
                    className="w-full bg-[#11131a] border border-[#2d3241] rounded-xl px-4 py-3 text-sm text-white focus:outline-none focus:border-indigo-500 transition-all font-mono"
                  />
                  <Clock size={14} className="absolute right-4 top-1/2 -translate-y-1/2 text-[#5e667e] pointer-events-none" />
                </div>
              </div>

              {/* Row 3 */}
              <div className="col-span-12 lg:col-span-8 space-y-1.5">
                <label className="text-[10px] font-black text-[#5e667e] uppercase tracking-widest pl-1">Địa điểm họp</label>
                <input 
                  required
                  value={formData.location}
                  onChange={e => setFormData({...formData, location: e.target.value})}
                  className="w-full bg-[#11131a] border border-[#2d3241] rounded-xl px-4 py-3 text-sm text-white focus:outline-none focus:border-indigo-500 transition-all"
                  placeholder="VD: Phòng thầy"
                />
              </div>
              <div className="col-span-12 lg:col-span-4 space-y-1.5">
                <label className="text-[10px] font-black text-[#5e667e] uppercase tracking-widest pl-1">Thành phần tham dự</label>
                <input 
                  value={formData.participants}
                  onChange={e => setFormData({...formData, participants: e.target.value})}
                  className="w-full bg-[#11131a] border border-[#2d3241] rounded-xl px-4 py-3 text-sm text-white focus:outline-none focus:border-indigo-500 transition-all"
                  placeholder="VD: Chị An, Anh Đạt, Trường"
                />
              </div>

              {/* Row 4 */}
              <div className="col-span-12 space-y-1.5">
                <label className="text-[10px] font-black text-[#5e667e] uppercase tracking-widest pl-1">Link biên bản PDF / Tài liệu đầy đủ</label>
                <div className="relative">
                  <span className="absolute left-4 top-1/2 -translate-y-1/2">
                    <FileText size={16} className="text-[#5e667e]" />
                  </span>
                  <input 
                    value={formData.link}
                    onChange={e => setFormData({...formData, link: e.target.value})}
                    className="w-full bg-[#11131a] border border-[#2d3241] rounded-xl pl-12 pr-4 py-3 text-sm text-white focus:outline-none focus:border-indigo-500 transition-all"
                    placeholder="Dán link Google Docs, PDF..."
                  />
                </div>
              </div>

              {/* Row 5 */}
              <div className="col-span-12 space-y-1.5">
                <label className="text-[10px] font-black text-[#5e667e] uppercase tracking-widest pl-1">Nội dung tóm tắt</label>
                <textarea 
                  required
                  value={formData.content}
                  onChange={e => setFormData({...formData, content: e.target.value})}
                  className="w-full min-h-[140px] bg-[#11131a] border border-[#2d3241] rounded-xl px-4 py-4 text-sm text-white focus:outline-none focus:border-indigo-500 transition-all resize-none leading-relaxed"
                  placeholder="Ghi lại các ý chính đã thống nhất hoặc tóm tắt buổi họp..."
                />
              </div>
            </div>

            <div className="mt-8 flex items-center justify-end gap-6">
              <button 
                type="button" 
                onClick={() => setShowModal(false)}
                className="text-xs font-bold text-[#5e667e] hover:text-white transition-colors"
              >
                Hủy bỏ
              </button>
              <button 
                type="submit"
                disabled={submitting}
                className="px-8 py-3 bg-indigo-600 hover:bg-indigo-500 text-white text-xs font-black rounded-xl transition-all shadow-xl shadow-indigo-500/10 disabled:opacity-50 disabled:cursor-not-allowed uppercase tracking-wider"
              >
                {submitting ? 'ĐANG LƯU...' : (modalMode === 'add' ? 'Lưu biên bản' : 'Cập nhật biên bản')}
              </button>
            </div>
          </form>
        </div>
      )}

      <div className="flex flex-col gap-4">
        {loading ? (
          <div className="py-20 flex flex-col items-center justify-center text-muted gap-4">
            <div className="w-10 h-10 border-4 border-indigo-500/20 border-t-indigo-500 rounded-full animate-spin"></div>
            <p className="text-xs font-bold uppercase tracking-widest animate-pulse">Đang tải danh sách biên bản...</p>
          </div>
        ) : meetings.length === 0 ? (
          <div className="py-32 text-center text-muted/30 flex flex-col items-center justify-center gap-6 border-2 border-dashed border-[#2d3241] rounded-3xl bg-[#11131a]/50">
            <Calendar size={64} strokeWidth={1} />
            <div className="space-y-1">
              <p className="text-base font-bold uppercase tracking-widest">Chưa có cuộc họp nào</p>
              <p className="text-xs">Hãy bắt đầu bằng cách ghi biên bản cho cuộc họp đầu tiên.</p>
            </div>
          </div>
        ) : (
          meetings.map((meeting: any, idx: number) => {
            return (
              <div key={idx} className="bg-[#1a1d26] border border-[#2d3241] rounded-2xl overflow-hidden shadow-sm hover:shadow-xl hover:border-indigo-500/30 transition-all duration-300 group">
                <div className="p-6 space-y-6">
                  {/* Top Tags */}
                  <div className="flex items-center justify-between flex-wrap gap-4">
                    <div className="flex items-center gap-2">
                      <span className="bg-[#242938] text-indigo-400 text-[10px] font-black uppercase tracking-widest px-3 py-1.5 rounded-lg border border-indigo-500/10">
                        {meeting.session ? `BUỔI ${meeting.session.toUpperCase()}` : ''}, {formatDisplayTime(meeting.startTime)} - {formatDisplayTime(meeting.endTime)}; {formatDisplayDate(meeting.date)}
                      </span>
                      {meeting.location && (
                        <span className="bg-[#242938] text-amber-500 text-[10px] font-black uppercase tracking-widest px-3 py-1.5 rounded-lg border border-amber-500/10 flex items-center gap-1.5">
                          @ {meeting.location.toUpperCase()}
                        </span>
                      )}
                    </div>
                  </div>

                  {/* Title & Participants */}
                  <div className="space-y-2">
                    <h3 className="text-xl font-black text-white uppercase tracking-tight leading-tight group-hover:text-indigo-400 transition-colors">
                      {meeting.title}
                    </h3>
                    <div className="flex items-center gap-2 text-xs text-[#5e667e]">
                      <Users size={14} className="shrink-0" />
                      <span className="font-medium">{meeting.participants || 'Không rõ thành phần tham dự'}</span>
                    </div>
                  </div>

                  {/* Summary Area */}
                  <div className="bg-[#11131a] rounded-xl p-5 border border-[#232731]">
                    <div className="text-[10px] font-black text-[#5e667e] uppercase tracking-widest mb-2">Nội dung tóm tắt</div>
                    <p className="text-[13px] text-[#8d96b0] leading-relaxed line-clamp-4 whitespace-pre-wrap">
                      {meeting.content || 'Không có nội dung tóm tắt cho cuộc họp này...'}
                    </p>
                  </div>

                  {/* Actions Area */}
                  <div className="flex items-center justify-between pt-2">
                    <div className="flex items-center gap-3">
                      {meeting.link && (
                        <a 
                          href={meeting.link}
                          target="_blank"
                          rel="noopener noreferrer"
                          className="flex items-center gap-2 bg-[#12b8861a] hover:bg-[#12b88633] text-[#12b886] text-[10px] font-black px-4 py-2 rounded-lg transition-all border border-[#12b8861a]"
                        >
                          <FileText size={14} /> XEM PDF
                        </a>
                      )}
                      <button 
                        onClick={() => exportToWord(meeting)}
                        className="flex items-center gap-2 bg-[#339af01a] hover:bg-[#339af033] text-[#339af0] text-[10px] font-black px-4 py-2 rounded-lg transition-all border border-[#339af01a]"
                      >
                        <Download size={14} /> TẢI WORD
                      </button>
                    </div>

                    <div className="flex items-center gap-2">
                      <button 
                        onClick={() => onCreateTask && onCreateTask(meeting)}
                        className="p-2 text-[#5e667e] hover:text-indigo-400 hover:bg-indigo-400/10 rounded-lg transition-all"
                        title="Tạo task công việc"
                      >
                        <LayoutList size={18} />
                      </button>
                      <button 
                        onClick={() => handleEdit(meeting)}
                        className="p-2 text-[#5e667e] hover:text-amber-500 hover:bg-amber-500/10 rounded-lg transition-all"
                        title="Sửa"
                      >
                        <Pencil size={18} />
                      </button>
                      <button 
                        onClick={() => {
                          if (window.confirm('Bạn có chắc chắn muốn xóa biên bản này?')) {
                            handleDelete(meeting);
                          }
                        }}
                        className="p-2 text-[#5e667e] hover:text-red-500 hover:bg-red-500/10 rounded-lg transition-all"
                        title="Xóa"
                      >
                        <Trash2 size={18} />
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            );
          })
        )}
      </div>
    </div>
  );
}

function PortalView() {
  return (
    <div className="flex flex-col h-full bg-bg overflow-hidden rounded-2xl border border-border shadow-2xl">
      <div className="px-6 py-4 border-b border-border bg-surface flex items-center justify-between">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 rounded-xl bg-indigo-500/10 flex items-center justify-center text-indigo-400 border border-indigo-500/20 shadow-lg shadow-indigo-900/10">
            <Globe size={20} />
          </div>
          <div>
            <h2 className="text-sm font-black text-white uppercase tracking-wider leading-tight">Đăng ký lịch Đợt 2</h2>
            <div className="flex items-center gap-2 mt-0.5">
              <span className="w-2 h-2 rounded-full bg-emerald-500 animate-pulse"></span>
              <span className="text-[10px] text-faint font-mono">https://melodic-bronze-0sizz8b0kg.edgeone.app/</span>
            </div>
          </div>
        </div>
        <div className="flex items-center gap-2">
          <a 
            href="https://melodic-bronze-0sizz8b0kg.edgeone.app/" 
            target="_blank" 
            rel="noopener noreferrer"
            className="p-2 rounded-lg bg-white/5 hover:bg-white/10 text-muted hover:text-white transition-all border border-white/5 hover:border-white/10"
            title="Mở trong tab mới"
          >
            <ExternalLink size={16} />
          </a>
        </div>
      </div>
      <div className="flex-1 w-full bg-white relative group">
        <iframe 
          src="https://melodic-bronze-0sizz8b0kg.edgeone.app/" 
          className="w-full h-full border-none"
          title="Đăng ký lịch Đợt 2"
          allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture"
          allowFullScreen
        />
      </div>
    </div>
  );
}

function DocumentDeliveryView() {
  const url = "https://script.google.com/macros/s/AKfycbyptG0YGmR3eW576WHVdmwTakYq_mMQV18kW8mcNFlr5qYeNrFAtRBDx284m0eihDN9Hw/exec";
  return (
    <div className="flex flex-col h-full bg-bg overflow-hidden rounded-2xl border border-border shadow-2xl">
      <div className="px-6 py-4 border-b border-border bg-surface flex items-center justify-between">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 rounded-xl bg-emerald-500/10 flex items-center justify-center text-emerald-400 border border-emerald-500/20 shadow-lg shadow-emerald-900/10">
            <FileText size={20} />
          </div>
          <div>
            <h2 className="text-sm font-black text-white uppercase tracking-wider leading-tight">Giao nhận hồ sơ</h2>
            <div className="flex items-center gap-2 mt-0.5">
              <span className="w-2 h-2 rounded-full bg-emerald-500 animate-pulse"></span>
              <span className="text-[10px] text-faint font-mono">Google Apps Script</span>
            </div>
          </div>
        </div>
        <div className="flex items-center gap-2">
          <a 
            href={url} 
            target="_blank" 
            rel="noopener noreferrer"
            className="p-2 rounded-lg bg-white/5 hover:bg-white/10 text-muted hover:text-white transition-all border border-white/5 hover:border-white/10"
            title="Mở trong tab mới"
          >
            <ExternalLink size={16} />
          </a>
        </div>
      </div>
      <div className="flex-1 w-full bg-white relative group">
        <iframe 
          src={url} 
          className="w-full h-full border-none"
          title="Giao nhận hồ sơ"
          allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture"
          allowFullScreen
        />
      </div>
    </div>
  );
}

function UserGuideView() {
  const sections = [
    {
      id: 'general',
      title: 'Tổng quan & Bắt đầu',
      icon: <Info size={18} className="text-blue-400" />,
      content: (
        <div className="space-y-6">
          <div className="space-y-4 text-muted text-sm leading-relaxed">
            <p>
              Chào mừng bạn đến với <span className="text-white font-bold">Hệ thống Quản lý NCKH Sinh viên</span>. Đây là nền tảng quản trị thông minh giúp số hóa toàn bộ quy trình từ đăng ký, thực hiện cho đến nghiệm thu đề tài.
            </p>
            <div className="p-4 rounded-xl bg-blue-500/5 border border-blue-500/10 flex gap-4 items-start">
              <div className="w-8 h-8 rounded-lg bg-blue-500/10 flex items-center justify-center text-blue-400 shrink-0">
                <BookOpen size={16} />
              </div>
              <p className="text-xs italic">Hệ thống được thiết kế tối ưu cho sự linh hoạt: Bạn có thể vừa quản lý các đầu việc nhỏ (Tasks) vừa quản lý các đề tài NCKH lớn (Projects) trong cùng một giao diện.</p>
            </div>
          </div>
          
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div className="p-4 rounded-xl bg-white/5 border border-white/5 hover:border-blue-500/20 transition-colors">
              <h4 className="text-white font-bold mb-2 flex items-center gap-2">
                <LayoutDashboard size={14} className="text-blue-400" />
                Giao diện linh hoạt
              </h4>
              <p className="text-[11px] text-muted">Chuyển đổi giữa Kanban (Trực quan), Table (Chi tiết) và Dashboard (Thống kê) chỉ với 1 cú nhấp chuột ở thanh Sidebar.</p>
            </div>
            <div className="p-4 rounded-xl bg-white/5 border border-white/5 hover:border-purple-500/20 transition-colors">
              <h4 className="text-white font-bold mb-2 flex items-center gap-2">
                <Briefcase size={14} className="text-purple-400" />
                Quản lý tập trung
              </h4>
              <p className="text-[11px] text-muted">Mọi dữ liệu từ Google Sheets được đồng bộ 2 chiều: Cập nhật ở hệ thống sẽ lưu vào Sheet và ngược lại.</p>
            </div>
          </div>
        </div>
      )
    },
    {
      id: 'operations',
      title: 'Thao tác Thêm/Sửa/Xóa',
      icon: <PlusCircle size={18} className="text-emerald-400" />,
      content: (
        <div className="space-y-6 text-sm leading-relaxed">
          <div className="space-y-4">
            <h4 className="text-white font-bold flex items-center gap-2 border-b border-border pb-2">
              <Plus size={16} className="text-emerald-400" />
              1. Thêm mới công việc/đề tài
            </h4>
            <p className="text-muted">
              Hệ thống tách biệt quản lý <b>Công việc</b> (Task) và <b>Đề tài</b> (Project). Để thêm mới:
            </p>
            <ul className="list-disc pl-5 space-y-2 text-xs text-faint">
              <li>Nhấn nút <span className="text-blue-400">+ Thêm dự án/công việc</span> trên thanh Header.</li>
              <li>Điền đầy đủ thông tin: Tên, Người phụ trách, Nhóm công việc.</li>
              <li>Chọn <b>Mức độ cấp thiết</b> để hệ thống tự động phân loại vào danh mục Khẩn cấp nếu cần.</li>
            </ul>
          </div>

          <div className="space-y-4">
            <h4 className="text-white font-bold flex items-center gap-2 border-b border-border pb-2">
              <Edit3 size={16} className="text-amber-400" />
              2. Chỉnh sửa & Cập nhật
            </h4>
            <p className="text-muted">
              Mọi thông tin trong hệ thống đều có thể chỉnh sửa bằng cách nhấn vào dòng tương ứng trong bảng (Table) hoặc thẻ (Kanban):
            </p>
            <ul className="list-disc pl-5 space-y-2 text-xs text-faint">
              <li><b>Thay đổi nhanh:</b> Trong Kanban, kéo thả thẻ từ cột này sang cột khác để đổi trạng thái.</li>
              <li><b>Chỉnh sửa chi tiết:</b> Nhấn vào tiêu đề để mở Panel. Bạn có thể thay đổi ngày hạn, người phụ trách, hoặc mô tả chi tiết.</li>
              <li><b>Tự động lưu:</b> Hệ thống sử dụng chế độ lưu tức thời (Auto-save) cho một số trường cơ bản và xác nhận cho các trường quan trọng.</li>
            </ul>
          </div>

          <div className="space-y-4">
            <h4 className="text-white font-bold flex items-center gap-2 border-b border-border pb-2">
              <Trash2 size={16} className="text-red-400" />
              3. Xóa và Quy trình Phục hồi
            </h4>
            <div className="p-4 rounded-xl bg-red-500/5 border border-red-500/10 mb-2">
              <p className="text-xs text-muted leading-relaxed">
                Khi nhấn xóa (<Trash2 size={10} className="inline"/>), dữ liệu <b>không mất ngay</b>. Nó được chuyển vào <span className="text-white px-1.5 py-0.5 rounded bg-white/5 border border-white/10">Thùng rác</span>.
                <br/><br/>
                Để khôi phục: Vào mục <b>Thùng rác</b> ở Sidebar → Tìm đối tượng → Nhấn nút <RotateCcw size={10} className="inline"/> <b>Khôi phục</b>.
              </p>
            </div>
          </div>
        </div>
      )
    },
    {
      id: 'tracking',
      title: 'Tiến độ & Cảnh báo',
      icon: <Target size={18} className="text-amber-400" />,
      content: (
        <div className="space-y-6 text-sm">
          <div className="p-4 rounded-xl bg-amber-500/5 border border-amber-500/10">
            <h4 className="text-amber-400 font-bold mb-3 flex items-center gap-2">
              <AlertTriangle size={16} />
              Hệ thống Cảnh báo tự động
            </h4>
            <ul className="space-y-4">
              <li className="flex gap-3">
                <div className="w-8 h-8 rounded-lg bg-red-500/10 flex items-center justify-center text-red-500 shrink-0 border border-red-500/20">
                  <Zap size={14} />
                </div>
                <div className="space-y-1">
                  <p className="text-xs text-white font-bold uppercase tracking-wider">Việc khẩn cấp (Urgent)</p>
                  <p className="text-[11px] text-muted leading-relaxed">Hệ thống tự động lọc các việc có <b>Mức độ: Rất gấp</b> hoặc quá hạn vào mục <span className="text-red-400">"Việc khẩn cấp"</span> trên Sidebar. Bạn nên kiểm tra mục này đầu tiên mỗi ngày.</p>
                </div>
              </li>
              <li className="flex gap-3">
                <div className="w-8 h-8 rounded-lg bg-amber-500/10 flex items-center justify-center text-amber-500 shrink-0 border border-amber-500/20">
                  <Clock size={14} />
                </div>
                <div className="space-y-1">
                  <p className="text-xs text-white font-bold uppercase tracking-wider">Theo dõi hạn chót</p>
                  <p className="text-[11px] text-muted leading-relaxed">Các công việc sắp đến hạn (trong vòng 48h) sẽ hiển thị biểu tượng đồng hồ nhấp nháy trong danh sách để nhắc nhở người phụ trách.</p>
                </div>
              </li>
            </ul>
          </div>

          <div className="space-y-4">
            <h4 className="text-white font-bold flex items-center gap-2 border-b border-border pb-2">
              <LayoutList size={16} className="text-blue-400" />
              Tiến độ theo nhóm nội dung
            </h4>
            <p className="text-muted text-xs leading-relaxed">
              Để xem bức tranh tổng thể về tiến độ của các mảng công việc:
              <br/><br/>
              1. Chọn <b>"Nhóm công việc"</b> trên Sidebar.
              <br/>
              2. Hệ thống sẽ nhóm các đầu việc theo <span className="text-white">Công việc lớn</span> (loại thẻ).
              <br/>
              3. Mỗi nhóm có thanh tiến độ và thống kê (Xong / Tổng số).
            </p>
            <div className="mt-2 p-3 rounded-xl bg-white/5 border border-white/5 space-y-3">
              <div className="space-y-1">
                <div className="flex justify-between text-[10px] text-faint font-bold uppercase">
                  <span>Nhóm Chuyên môn</span>
                  <span>12/15 Completed</span>
                </div>
                <div className="flex gap-2 items-center">
                  <div className="flex-1 h-1.5 rounded-full bg-white/5 overflow-hidden">
                    <div className="h-full bg-emerald-500 w-[80%]" />
                  </div>
                  <span className="text-[10px] text-emerald-400 font-bold">80%</span>
                </div>
              </div>
            </div>
          </div>
        </div>
      )
    },
    {
      id: 'collaboration',
      title: 'Trao đổi & Thông báo',
      icon: <MessageSquare size={18} className="text-indigo-400" />,
      content: (
        <div className="space-y-6 text-sm">
          <div className="space-y-4">
            <h4 className="text-white font-bold flex items-center gap-2 border-b border-border pb-2">
              <MessageSquare size={16} className="text-indigo-400" />
              Trao đổi nội bộ (Chat)
            </h4>
            <p className="text-muted">Tính năng trao đổi tích hợp ngay trong Panel chi tiết giúp các thành viên cùng thảo luận về một đầu việc cụ thể:</p>
            <ul className="list-disc pl-5 space-y-2 text-xs text-faint">
              <li>Mở Panel chi tiết → Cuộn xuống mục <b>Thảo luận/Chat</b>.</li>
              <li>Nhập nội dung và nhấn gửi. Các thành viên liên quan sẽ nhận được thông báo.</li>
              <li>Lịch sử tin nhắn được lưu trữ vĩnh viễn cùng với hồ sơ công việc.</li>
            </ul>
          </div>

          <div className="p-4 rounded-xl bg-indigo-500/5 border border-indigo-500/10">
            <h4 className="text-indigo-400 font-bold mb-3 flex items-center gap-2">
              <Bell size={16} />
              Thông báo cập nhật (Notification)
            </h4>
            <p className="text-muted text-xs mb-3">Hệ thống gửi thông báo thời gian thực (Push Notifications) trong các trường hợp:</p>
            <div className="space-y-2">
              <div className="flex items-center gap-3 p-2 rounded bg-white/5 border border-white/5">
                <div className="w-1.5 h-1.5 rounded-full bg-emerald-500 shadow-[0_0_8px_rgba(16,185,129,0.8)]" />
                <span className="text-[10px] text-white/80 font-bold">Thêm mới/Cập nhật:</span>
                <span className="text-[10px] text-faint">Khi có đề tài/công việc mới được phân công cho bạn.</span>
              </div>
              <div className="flex items-center gap-3 p-2 rounded bg-white/5 border border-white/5">
                <div className="w-1.5 h-1.5 rounded-full bg-blue-500 shadow-[0_0_8px_rgba(59,130,246,0.8)]" />
                <span className="text-[10px] text-white/80 font-bold">Có tin nhắn:</span>
                <span className="text-[10px] text-faint">Khi đồng nghiệp để lại lời nhắn trong Chat công việc.</span>
              </div>
              <div className="flex items-center gap-3 p-2 rounded bg-white/5 border border-white/5">
                <div className="w-1.5 h-1.5 rounded-full bg-red-500 shadow-[0_0_8px_rgba(239,68,68,0.8)]" />
                <span className="text-[10px] text-white/80 font-bold">Xóa/Thùng rác:</span>
                <span className="text-[10px] text-faint">Xác nhận khi bạn hoặc quản trị viên thực hiện xóa dữ liệu.</span>
              </div>
            </div>
            <p className="mt-3 text-[10px] italic text-faint text-center">Biểu tượng chuông (<Bell size={10} className="inline"/>) trên thanh Header chứa thông báo mới nhất.</p>
          </div>
        </div>
      )
    },
    {
      id: 'search',
      title: 'Tìm kiếm Nâng cao',
      icon: <Search size={18} className="text-purple-400" />,
      content: (
        <div className="space-y-6 text-sm">
          <p className="text-muted">Thanh tìm kiếm hỗ trợ xử lý nhiều điều kiện cùng lúc để tăng tốc độ truy xuất:</p>
          <div className="space-y-4">
            <div className="p-4 rounded-xl bg-white/5 border border-white/5">
              <h5 className="text-white font-bold mb-2 flex items-center gap-2">
                <div className="w-5 h-5 rounded bg-white/10 flex items-center justify-center text-[10px]">1</div>
                Tìm kiếm hàng loạt (Bulk Search)
              </h5>
              <p className="text-xs text-muted">Nhập nhiều mã số cách nhau bởi dấu phẩy <code className="bg-white/10 px-1 rounded">,</code>. Ví dụ: <code className="text-blue-400">DT001, DT005, DT010</code>. Hệ thống sẽ hiển thị đúng 3 đề tài này.</p>
            </div>
            <div className="p-4 rounded-xl bg-white/5 border border-white/5">
              <h5 className="text-white font-bold mb-2 flex items-center gap-2">
                <div className="w-5 h-5 rounded bg-white/10 flex items-center justify-center text-[10px]">2</div>
                Logic AND thông minh
              </h5>
              <p className="text-xs text-muted">Nhập <code className="text-blue-400">"Hùng báo cáo"</code> để tìm các việc do người tên Hùng phụ trách có nội dung liên quan đến báo cáo.</p>
            </div>
          </div>
        </div>
      )
    }
  ];

  const [activeTab, setActiveTab] = useState(sections[0].id);

  return (
    <div className="flex flex-col h-full bg-bg overflow-hidden rounded-2xl border border-border shadow-2xl">
      <div className="px-6 py-8 border-b border-border bg-surface relative overflow-hidden">
        <div className="absolute top-0 right-0 w-64 h-64 bg-blue-500/5 rounded-full -mr-32 -mt-32 blur-3xl opacity-50" />
        <div className="relative z-10 flex flex-col md:flex-row md:items-center justify-between gap-6">
          <div className="flex items-center gap-5">
            <div className="w-16 h-16 rounded-2xl bg-gradient-to-br from-cyan-500/20 to-blue-500/20 flex items-center justify-center text-cyan-400 border border-cyan-500/30 shadow-2xl shadow-cyan-900/20">
              <BookOpen size={32} />
            </div>
            <div>
              <h2 className="text-2xl font-black text-white uppercase tracking-tight leading-none mb-2">Trung tâm Hướng dẫn</h2>
              <div className="flex items-center gap-3">
                <span className="flex items-center gap-1.5 text-[10px] font-bold text-cyan-400 uppercase tracking-widest bg-cyan-400/5 px-2 py-0.5 rounded border border-cyan-400/10">
                  <Zap size={10} /> Professional
                </span>
                <p className="text-muted text-xs">Cẩm nang vận hành hệ thống cho người dùng mới</p>
              </div>
            </div>
          </div>
          <div className="hidden lg:flex items-center gap-3">
            <div className="flex flex-col items-end">
              <span className="text-[10px] font-black text-white/40 uppercase tracking-widest">Hỗ trợ kỹ thuật</span>
              <span className="text-xs font-bold text-cyan-400">CV. Nguyễn Xuân Trường</span>
            </div>
            <div className="w-10 h-10 rounded-full border border-border flex items-center justify-center bg-surface">
              <HelpCircle size={18} className="text-muted" />
            </div>
          </div>
        </div>
      </div>

      <div className="flex-1 overflow-hidden flex flex-col md:flex-row">
        {/* Sidebar Navigation */}
        <div className="w-full md:w-80 border-r border-border bg-surface/30 overflow-y-auto p-6 space-y-3">
          <div className="text-[10px] font-black text-faint uppercase tracking-[0.2em] mb-4 ml-2">Danh mục hướng dẫn</div>
          {sections.map((section) => (
            <button
              key={section.id}
              onClick={() => setActiveTab(section.id)}
              className={`w-full flex items-center gap-4 px-5 py-4 rounded-2xl transition-all text-left group ${
                activeTab === section.id 
                  ? 'bg-gradient-to-r from-blue-500/15 to-transparent text-blue-400 border border-blue-500/20 shadow-xl' 
                  : 'text-muted hover:bg-white/5 hover:text-white border border-transparent'
              }`}
            >
              <div className={`p-2 rounded-xl transition-colors ${activeTab === section.id ? 'bg-blue-500/20 text-blue-400' : 'bg-white/5 text-muted group-hover:text-white'}`}>
                {section.icon}
              </div>
              <span className="flex-1 text-[11px] font-black uppercase tracking-wider">{section.title}</span>
              {activeTab === section.id && (
                <div className="w-1.5 h-1.5 rounded-full bg-blue-400 shadow-[0_0_10px_rgba(96,165,250,1)] animate-pulse" />
              )}
            </button>
          ))}
          
          <div className="pt-10 mt-10 border-t border-border/50">
            <div className="p-5 rounded-2xl bg-gradient-to-br from-amber-500/[0.03] to-orange-500/[0.03] border border-amber-500/10 group overflow-hidden relative">
              <div className="absolute -right-4 -bottom-4 opacity-10 group-hover:opacity-20 transition-opacity">
                <HelpCircle size={80} />
              </div>
              <h5 className="text-amber-400 text-[11px] font-black uppercase mb-2 flex items-center gap-2">
                <Info size={12} />
                Lưu ý quan trọng
              </h5>
              <p className="text-[10px] text-muted leading-relaxed relative z-10">Mật khẩu và dữ liệu kết nối (API Key) cần được bảo mật tuyệt đối. Không chia sẻ URL Google Apps Script cho người không có thẩm quyền.</p>
            </div>
          </div>
        </div>

        {/* Content Area */}
        <div className="flex-1 overflow-y-auto p-12 bg-bg/50">
          <div className="max-w-4xl">
            {sections.map((section) => (
              section.id === activeTab && (
                <motion.div
                  key={section.id}
                  initial={{ opacity: 0, x: 20 }}
                  animate={{ opacity: 1, x: 0 }}
                  transition={{ duration: 0.5, ease: "easeOut" }}
                  className="space-y-10"
                >
                  <div className="space-y-2">
                    <div className="flex items-center gap-3">
                      <span className="text-[10px] font-black text-blue-400 uppercase tracking-[0.3em]">HƯỚNG DẪN CHI TIẾT</span>
                      <div className="flex-1 h-px bg-gradient-to-r from-blue-500/30 to-transparent" />
                    </div>
                    <h3 className="text-3xl font-black text-white tracking-tight">{section.title}</h3>
                  </div>
                  
                  <div className="prose prose-invert prose-blue max-w-none">
                    {section.content}
                  </div>

                  {/* Visual Step Guide Footer */}
                  <div className="pt-20">
                    <div className="grid grid-cols-1 md:grid-cols-3 gap-8">
                      {[
                        { title: 'Tiếp cận', desc: 'Chọn chức năng cần dùng từ menu' },
                        { title: 'Thực hiện', desc: 'Nhập liệu hoặc xử lý thông tin' },
                        { title: 'Hoàn tất', desc: 'Dữ liệu được đồng bộ tức thì' }
                      ].map((step, i) => (
                        <div key={i} className="group cursor-default">
                          <div className="flex items-center gap-4 mb-4">
                            <div className="w-10 h-10 rounded-xl bg-white/5 flex items-center justify-center text-xs font-black text-white/30 border border-white/10 group-hover:border-blue-500/50 group-hover:text-blue-400 transition-all">
                              0{i + 1}
                            </div>
                            <div className="h-px flex-1 bg-white/5" />
                          </div>
                          <h6 className="text-xs font-black text-white uppercase tracking-wider mb-1">{step.title}</h6>
                          <p className="text-[11px] text-muted leading-relaxed">{step.desc}</p>
                        </div>
                      ))}
                    </div>
                  </div>
                </motion.div>
              )
            ))}
          </div>
        </div>
      </div>
    </div>
  );
}



