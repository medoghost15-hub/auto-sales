import React, { useState, useRef, useEffect, useMemo } from 'react';
import * as XLSX from 'xlsx';
import { 
  Phone, 
  Upload, 
  Play, 
  Square, 
  Clock, 
  CheckCircle2, 
  Circle, 
  PhoneCall,
  Trash2,
  Settings2,
  FileSpreadsheet,
  AlertCircle,
  StickyNote,
  Calendar,
  Check,
  ListFilter,
  Bell,
  Languages,
  Download,
  FileUp,
  X,
  Mic,
  MicOff,
  ThumbsUp,
  ThumbsDown,
  PhoneOff,
  History,
  ChevronDown,
  ChevronRight,
  FolderArchive,
  Cloud,
  LogOut
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { cn } from './lib/utils';
import { getItem, setItem, clearAll } from './lib/storage';

type CallStatus = 'PENDING' | 'CALLING' | 'COMPLETED' | 'SKIPPED';
type CallOutcome = 'INTERESTED' | 'NOT_INTERESTED' | 'NO_ANSWER' | 'POSTPONED' | 'SKIP' | 'NONE';

interface Contact {
  id: string;
  name: string;
  phone: string;
  status: CallStatus;
  outcome: CallOutcome;
  notes?: string;
  reminderTime?: string;
  notified?: boolean;
}

interface ImportGroup {
  id: string;
  filename: string;
  date: string;
  contacts: Contact[];
  isExpanded: boolean;
}

const translations = {
  en: {
    title: "Auto Sales",
    subtitle: "Automated call sequence manager for Excel/CSV lists.",
    import: "Import List",
    reminders: "Reminders",
    settings: "Settings",
    config: "Configuration",
    delay: "Delay between calls (seconds)",
    opMode: "Operation Mode",
    simulation: "Simulation",
    manual: "Manual (tel:)",
    start: "Start Sequence",
    stop: "Stop Sequence",
    stats: "Statistics",
    completed: "Completed",
    remaining: "Remaining",
    contactList: "Contact List",
    remindersList: "Reminders & Deferred Calls",
    noContacts: "Import an Excel or CSV file to get started",
    noReminders: "No reminders set yet",
    formatHint: "Format: Column A (Name), Column B (Phone)",
    notes: "Notes",
    notesPlaceholder: "Enter call notes...",
    setReminder: "Set Follow-up Time",
    doneNext: "Save & Next",
    remindAt: "Follow-up at",
    language: "Language",
    backup: "Backup Data",
    restore: "Restore Backup",
    close: "Close",
    arabic: "Arabic",
    english: "English",
    total: "total",
    outcome: "Outcome",
    interested: "Interested",
    notInterested: "Not Interested",
    noAnswer: "No Answer",
    postponed: "Postponed",
    skip: "Skip",
    voiceNote: "Voice to Text",
    listening: "Listening...",
    errorFile: "Failed to parse file. Please use a valid Excel or CSV file.",
    errorNoContacts: "No valid contacts found. Ensure column A is Name and column B is Phone.",
    backupSuccess: "Backup downloaded successfully.",
    restoreSuccess: "Backup restored successfully.",
    restoreError: "Failed to restore backup. Invalid file format.",
    archive: "Archive",
    importedOn: "Imported on",
    noImports: "No imports yet",
    resetApp: "Reset App",
    resetConfirm: "Are you sure you want to clear all data? This cannot be undone.",
    theme: "Theme",
    light: "Light",
    dark: "Dark",
    profile: "Profile",
    name: "Name",
    avatar: "Avatar",
    save: "Save",
    editProfile: "Edit Profile",
    googleLogin: "Login with Google",
    googleLogout: "Logout",
    syncCloud: "Cloud Sync",
    syncSuccess: "Sync successful",
    syncError: "Sync failed",
    trialExpired: "Trial Period Expired",
    trialDaysLeft: "days left in trial",
    activationRequired: "Activation Required",
    contactSupport: "To get your activation code, please contact us via WhatsApp:",
    enterCode: "Enter activation code here",
    activate: "Activate Now",
    invalidCode: "Invalid activation code",
    deviceId: "Device ID:",
    activatedSuccess: "App activated successfully! Thank you.",
    trialStatus: "Status: Trial Period",
    edit: "Edit",
    search: "Search contacts...",
    editContact: "Edit Contact",
    phoneNumber: "Phone Number",
    update: "Update",
    cancel: "Cancel"
  },
  ar: {
    title: "أوتو سيلز",
    subtitle: "مدير تسلسل المكالمات الآلي لقوائم Excel/CSV.",
    import: "استيراد القائمة",
    reminders: "التنبيهات",
    settings: "الإعدادات",
    config: "التكوين",
    delay: "التأخير بين المكالمات (بالثواني)",
    opMode: "وضع التشغيل",
    simulation: "محاكاة",
    manual: "يدوي (tel:)",
    start: "بدء التسلسل",
    stop: "إيقاف التسلسل",
    stats: "الإحصائيات",
    completed: "مكتمل",
    remaining: "متبقي",
    contactList: "قائمة الجهات",
    remindersList: "التنبيهات والمكالمات المؤجلة",
    noContacts: "قم باستيراد ملف Excel أو CSV للبدء",
    noReminders: "لا توجد تنبيهات محددة بعد",
    formatHint: "التنسيق: العمود أ (الاسم)، العمود ب (الهاتف)",
    notes: "ملاحظات",
    notesPlaceholder: "أدخل ملاحظات المكالمة...",
    setReminder: "تحديد موعد المتابعة",
    doneNext: "حفظ والتالي",
    remindAt: "متابعة في",
    language: "اللغة",
    backup: "نسخة احتياطية",
    restore: "استعادة النسخة",
    close: "إغلاق",
    arabic: "العربية",
    english: "الإنجليزية",
    total: "إجمالي",
    outcome: "النتيجة",
    interested: "مهتم",
    notInterested: "غير مهتم",
    noAnswer: "لم يرد",
    postponed: "تأجيل",
    skip: "تخطي",
    voiceNote: "كتابة صوتية",
    listening: "جاري الاستماع...",
    errorFile: "فشل في تحليل الملف. يرجى استخدام ملف Excel أو CSV صالح.",
    errorNoContacts: "لم يتم العثور على جهات اتصال صالحة. تأكد من أن العمود أ هو الاسم والعمود ب هو الهاتف.",
    backupSuccess: "تم تحميل النسخة الاحتياطية بنجاح.",
    restoreSuccess: "تم استعادة النسخة الاحتياطية بنجاح.",
    restoreError: "فشل استعادة النسخة الاحتياطية. تنسيق ملف غير صالح.",
    archive: "الأرشيف",
    importedOn: "تم الاستيراد في",
    noImports: "لا توجد ملفات مستوردة بعد",
    resetApp: "إعادة ضبط التطبيق",
    resetConfirm: "هل أنت متأكد من مسح جميع البيانات؟ لا يمكن التراجع عن هذه الخطوة.",
    theme: "المظهر",
    light: "نهاري",
    dark: "ليلي",
    profile: "الملف الشخصي",
    name: "الاسم",
    avatar: "الصورة الشخصية",
    save: "حفظ",
    editProfile: "تعديل الملف الشخصي",
    googleLogin: "تسجيل الدخول بجوجل",
    googleLogout: "تسجيل الخروج",
    syncCloud: "مزامنة سحابية",
    syncSuccess: "تمت المزامنة بنجاح",
    syncError: "فشل المزامنة",
    trialExpired: "انتهت الفترة التجريبية",
    trialDaysLeft: "أيام متبقية في الفترة التجريبية",
    activationRequired: "التطبيق يحتاج إلى تفعيل",
    contactSupport: "للحصول على كود التفعيل، يرجى التواصل عبر واتساب:",
    enterCode: "أدخل كود التفعيل هنا",
    activate: "تفعيل الآن",
    invalidCode: "كود التفعيل غير صحيح",
    deviceId: "معرف الجهاز:",
    activatedSuccess: "تم تفعيل التطبيق بنجاح! شكراً لك.",
    trialStatus: "الحالة: فترة تجريبية",
    edit: "تعديل",
    search: "بحث عن جهات اتصال...",
    editContact: "تعديل جهة الاتصال",
    phoneNumber: "رقم الهاتف",
    update: "تحديث",
    cancel: "إلغاء"
  }
};

const ContactItem: React.FC<{ 
  contact: Contact, 
  index: number, 
  t: any, 
  isRTL: boolean, 
  language: string,
  onEdit: (contact: Contact) => void
}> = ({ contact, index, t, isRTL, language, onEdit }) => (
  <motion.div
    layout
    initial={{ opacity: 0, x: -20 }}
    animate={{ opacity: 1, x: 0 }}
    exit={{ opacity: 0, scale: 0.95 }}
    transition={{ delay: Math.min(index * 0.05, 0.5) }}
    className={cn(
      "group p-4 rounded-xl border transition-all flex flex-col gap-3",
      contact.status === 'CALLING' 
        ? "bg-blue-600/10 border-blue-500/50 ring-1 ring-blue-500/20" 
        : "bg-white dark:bg-zinc-900/50 border-zinc-200 dark:border-zinc-800 hover:border-blue-500/30 shadow-sm dark:shadow-none"
    )}
  >
    <div className="flex items-center justify-between">
      <div className="flex items-center gap-4">
        <div className={cn(
          "w-10 h-10 rounded-full flex items-center justify-center shrink-0",
          contact.status === 'COMPLETED' ? "bg-emerald-500/20 text-emerald-600 dark:text-emerald-400" :
          contact.status === 'SKIPPED' ? "bg-zinc-500/20 text-zinc-600 dark:text-zinc-400" :
          contact.status === 'CALLING' ? "bg-blue-500/20 text-blue-600 dark:text-blue-400 animate-pulse" :
          "bg-zinc-100 dark:bg-zinc-800 text-zinc-400 dark:text-zinc-500"
        )}>
          {contact.status === 'COMPLETED' ? <CheckCircle2 className="w-5 h-5" /> :
           contact.status === 'SKIPPED' ? <PhoneOff className="w-5 h-5" /> :
           contact.status === 'CALLING' ? <Phone className="w-5 h-5" /> :
           <Circle className="w-5 h-5" />}
        </div>
        <div>
          <h3 className="font-medium text-zinc-900 dark:text-zinc-200">{contact.name}</h3>
          <p className="text-sm text-zinc-500 font-mono">{contact.phone}</p>
        </div>
      </div>

      <div className="flex items-center gap-3">
        {contact.outcome !== 'NONE' && (
          <span className={cn(
            "text-[10px] font-bold px-2 py-0.5 rounded uppercase tracking-tighter",
            contact.outcome === 'INTERESTED' ? "bg-emerald-500/10 text-emerald-400 border border-emerald-500/20" :
            contact.outcome === 'NOT_INTERESTED' ? "bg-red-500/10 text-red-400 border border-red-500/20" :
            contact.outcome === 'NO_ANSWER' ? "bg-amber-500/10 text-amber-400 border border-amber-500/20" :
            contact.outcome === 'SKIP' ? "bg-zinc-500/10 text-zinc-400 border border-zinc-500/20" :
            "bg-blue-500/10 text-blue-400 border border-blue-500/20"
          )}>
            {t[contact.outcome.toLowerCase() as keyof typeof t]}
          </span>
        )}
        <span className={cn(
          "text-[10px] font-bold px-2 py-1 rounded uppercase tracking-tighter",
          contact.status === 'COMPLETED' ? "text-emerald-500" :
          contact.status === 'SKIPPED' ? "text-zinc-500" :
          contact.status === 'CALLING' ? "text-blue-400" :
          "text-zinc-600"
        )}>
          {contact.status}
        </span>
        <button 
          onClick={(e) => {
            e.stopPropagation();
            onEdit(contact);
          }}
          className="p-1.5 rounded-md text-zinc-500 hover:text-blue-400 hover:bg-blue-500/10 transition-all md:opacity-0 md:group-hover:opacity-100 opacity-100"
          title={t.edit}
        >
          <Settings2 className="w-3.5 h-3.5" />
        </button>
      </div>
    </div>

    {(contact.notes || contact.reminderTime) && (
      <div className={cn("space-y-2", isRTL ? "pr-14" : "pl-14")}>
        {contact.notes && (
          <div className="flex items-start gap-2 text-xs text-zinc-500 dark:text-zinc-400 bg-zinc-100 dark:bg-black/20 p-2 rounded-lg border border-zinc-200 dark:border-white/5">
            <StickyNote className="w-3 h-3 mt-0.5 shrink-0 text-amber-600 dark:text-amber-500/50" />
            <p className="italic">{contact.notes}</p>
          </div>
        )}
        {contact.reminderTime && (
          <div className="flex items-center gap-2 text-xs text-amber-400/80 font-medium">
            <Calendar className="w-3 h-3" />
            <span>{t.remindAt}: {new Date(contact.reminderTime).toLocaleString(language === 'ar' ? 'ar-EG' : 'en-US')}</span>
          </div>
        )}
      </div>
    )}
  </motion.div>
);

export default function App() {
  const [isLoaded, setIsLoaded] = useState(false);
  const [importGroups, setImportGroups] = useState<ImportGroup[]>([]);
  const [isCalling, setIsCalling] = useState(false);
  const [delaySeconds, setDelaySeconds] = useState(5);
  const [activeContactId, setActiveContactId] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [mode, setMode] = useState<'SIMULATION' | 'MANUAL'>('SIMULATION');
  const [isEditingNotes, setIsEditingNotes] = useState(false);
  const [activeNote, setActiveNote] = useState('');
  const [activeOutcome, setActiveOutcome] = useState<CallOutcome>('NONE');
  const [isListening, setIsListening] = useState(false);
  const [reminderDate, setReminderDate] = useState('');
  const [showReminders, setShowReminders] = useState(false);
  const [language, setLanguage] = useState<'en' | 'ar'>('ar');
  const [showSettings, setShowSettings] = useState(false);
  const [theme, setTheme] = useState<'dark' | 'light'>('dark');
  const [profile, setProfile] = useState<{ name: string; avatar: string }>({ name: '', avatar: '' });
  const [googleUser, setGoogleUser] = useState<{ email: string; name: string; picture: string } | null>(null);
  
  // Activation & Trial State
  const [isActivated, setIsActivated] = useState(false);
  const [firstRunDate, setFirstRunDate] = useState<number | null>(null);
  const [deviceId, setDeviceId] = useState('');
  const [activationInput, setActivationInput] = useState('');
  const [showActivationOverlay, setShowActivationOverlay] = useState(false);
  const [searchTerm, setSearchTerm] = useState('');
  const [editingContact, setEditingContact] = useState<Contact | null>(null);

  // Initial Data Load from IndexedDB
  useEffect(() => {
    const loadData = async () => {
      try {
        const savedGroups = await getItem<ImportGroup[]>('auto_sales_groups');
        const savedDelay = await getItem<number>('auto_sales_delay');
        const savedMode = await getItem<'SIMULATION' | 'MANUAL'>('auto_sales_mode');
        const savedLang = await getItem<'en' | 'ar'>('auto_sales_lang');
        const savedTheme = await getItem<'dark' | 'light'>('auto_sales_theme');
        const savedProfile = await getItem<{ name: string; avatar: string }>('auto_sales_profile');
        const savedGoogleUser = await getItem<{ email: string; name: string; picture: string }>('auto_sales_google_user');
        
        // Load Activation Data
        const savedActivated = await getItem<boolean>('auto_sales_activated');
        const savedFirstRun = await getItem<number>('auto_sales_first_run');
        let savedDeviceId = await getItem<string>('auto_sales_device_id');

        if (!savedDeviceId) {
          savedDeviceId = Math.random().toString(36).substring(2, 10).toUpperCase();
          await setItem('auto_sales_device_id', savedDeviceId);
        }
        setDeviceId(savedDeviceId);

        if (savedActivated) {
          setIsActivated(true);
        } else {
          const now = Date.now();
          if (!savedFirstRun) {
            await setItem('auto_sales_first_run', now);
            setFirstRunDate(now);
          } else {
            setFirstRunDate(savedFirstRun);
            // Check if 3 days have passed (3 * 24 * 60 * 60 * 1000)
            const threeDays = 3 * 24 * 60 * 60 * 1000;
            if (now - savedFirstRun > threeDays) {
              setShowActivationOverlay(true);
            }
          }
        }

        if (savedGoogleUser) setGoogleUser(savedGoogleUser);

        // Migration from localStorage if IndexedDB is empty
        if (!savedGroups && localStorage.getItem('auto_sales_groups')) {
          const lsGroups = JSON.parse(localStorage.getItem('auto_sales_groups') || '[]');
          const lsDelay = parseInt(localStorage.getItem('auto_sales_delay') || '5');
          const lsMode = localStorage.getItem('auto_sales_mode') as 'SIMULATION' | 'MANUAL' || 'SIMULATION';
          const lsLang = localStorage.getItem('auto_sales_lang') as 'en' | 'ar' || 'ar';
          const lsTheme = localStorage.getItem('auto_sales_theme') as 'dark' | 'light' || 'dark';
          const lsProfile = JSON.parse(localStorage.getItem('auto_sales_profile') || '{"name":"","avatar":""}');

          setImportGroups(lsGroups);
          setDelaySeconds(lsDelay);
          setMode(lsMode);
          setLanguage(lsLang);
          setTheme(lsTheme);
          setProfile(lsProfile);
        } else {
          if (savedGroups) setImportGroups(savedGroups);
          if (savedDelay) setDelaySeconds(savedDelay);
          if (savedMode) setMode(savedMode);
          if (savedLang) setLanguage(savedLang);
          if (savedTheme) setTheme(savedTheme);
          if (savedProfile) setProfile(savedProfile);
        }
      } catch (err) {
        console.error("Failed to load data from IndexedDB", err);
      } finally {
        setIsLoaded(true);
      }
    };

    loadData();
  }, []);

  // Persistence Effects
  useEffect(() => {
    if (!isLoaded) return;
    setItem('auto_sales_theme', theme);
    if (theme === 'light') {
      document.documentElement.classList.add('light');
    } else {
      document.documentElement.classList.remove('light');
    }
  }, [theme, isLoaded]);

  useEffect(() => {
    if (!isLoaded) return;
    setItem('auto_sales_profile', profile);
  }, [profile, isLoaded]);

  useEffect(() => {
    if (!isLoaded) return;
    setItem('auto_sales_groups', importGroups);
  }, [importGroups, isLoaded]);

  useEffect(() => {
    if (!isLoaded) return;
    setItem('auto_sales_lang', language);
  }, [language, isLoaded]);

  useEffect(() => {
    if (!isLoaded) return;
    setItem('auto_sales_delay', delaySeconds);
  }, [delaySeconds, isLoaded]);

  useEffect(() => {
    if (!isLoaded) return;
    setItem('auto_sales_mode', mode);
  }, [mode, isLoaded]);

  useEffect(() => {
    if (!isLoaded) return;
    setItem('auto_sales_google_user', googleUser);
  }, [googleUser, isLoaded]);

  const handleGoogleLogin = async () => {
    try {
      const resp = await fetch('/api/auth/google/url');
      const { url } = await resp.json();
      
      const popup = window.open(url, 'google_oauth', 'width=500,height=600');
      
      const handleMessage = (event: MessageEvent) => {
        if (event.data?.type === 'GOOGLE_AUTH_SUCCESS') {
          // In a real app, you'd fetch the user info from your backend
          // using the code. For now, we'll simulate a successful login.
          setGoogleUser({
            email: "user@gmail.com",
            name: "Google User",
            picture: "https://picsum.photos/seed/google/100/100"
          });
          setError(t.syncSuccess);
          window.removeEventListener('message', handleMessage);
        }
      };
      
      window.addEventListener('message', handleMessage);
    } catch (err) {
      setError(t.syncError);
    }
  };

  const handleGoogleLogout = () => {
    setGoogleUser(null);
  };

  const handleActivate = async () => {
    // Simple logic: Code is "AS-" + reverse of deviceId
    const expectedCode = `AS-${deviceId.split('').reverse().join('')}`;
    if (activationInput.trim().toUpperCase() === expectedCode) {
      setIsActivated(true);
      setShowActivationOverlay(false);
      await setItem('auto_sales_activated', true);
      setError(t.activatedSuccess);
    } else {
      setError(t.invalidCode);
    }
  };

  const getRemainingDays = () => {
    if (!firstRunDate) return 3;
    const diff = Date.now() - firstRunDate;
    const daysLeft = 3 - Math.floor(diff / (24 * 60 * 60 * 1000));
    return Math.max(0, daysLeft);
  };

  const handleUpdateContact = async (updatedContact: Contact) => {
    setImportGroups(prev => prev.map(group => ({
      ...group,
      contacts: group.contacts.map(c => c.id === updatedContact.id ? updatedContact : c)
    })));
    setEditingContact(null);
  };

  const allContacts = useMemo(() => importGroups.flatMap(g => g.contacts), [importGroups]);
  const reminders = useMemo(() => allContacts.filter(c => c.reminderTime), [allContacts]);

  const filteredGroups = importGroups.map(group => ({
    ...group,
    contacts: group.contacts.filter(contact => 
      contact.name.toLowerCase().includes(searchTerm.toLowerCase()) ||
      contact.phone.includes(searchTerm)
    )
  })).filter(group => group.contacts.length > 0 || searchTerm === '');

  const filteredReminders = reminders.filter(contact =>
    contact.name.toLowerCase().includes(searchTerm.toLowerCase()) ||
    contact.phone.includes(searchTerm)
  );
  
  const t = translations[language];
  const isRTL = language === 'ar';
  
  const fileInputRef = useRef<HTMLInputElement>(null);
  const backupInputRef = useRef<HTMLInputElement>(null);
  const avatarInputRef = useRef<HTMLInputElement>(null);
  const timerRef = useRef<NodeJS.Timeout | null>(null);

  const handleAvatarUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      const data = evt.target?.result as string;
      setProfile(prev => ({ ...prev, avatar: data }));
    };
    reader.readAsDataURL(file);
  };

  // Request notification permission on mount
  useEffect(() => {
    if ("Notification" in window && Notification.permission === "default") {
      Notification.requestPermission();
    }
  }, []);

  // Check for due reminders
  useEffect(() => {
    const interval = setInterval(() => {
      const now = new Date();
      let hasUpdates = false;
      const updatedGroups = importGroups.map(group => {
        let groupUpdated = false;
        const updatedContacts = group.contacts.map(contact => {
          if (contact.reminderTime && !contact.notified) {
            const reminderTime = new Date(contact.reminderTime);
            if (reminderTime <= now && contact.status !== 'COMPLETED') {
              // Trigger Notification
              if (Notification.permission === "granted") {
                new Notification(`${isRTL ? 'تنبيه' : 'Reminder'}: Call ${contact.name}`, {
                  body: `${isRTL ? 'مكالمة مجدولة لـ' : 'Scheduled call for'} ${contact.phone}`,
                  icon: "/favicon.ico"
                });
              }
              groupUpdated = true;
              hasUpdates = true;
              return { ...contact, notified: true };
            }
          }
          return contact;
        });
        return groupUpdated ? { ...group, contacts: updatedContacts } : group;
      });

      if (hasUpdates) {
        setImportGroups(updatedGroups);
      }
    }, 10000); // Check every 10 seconds

    return () => clearInterval(interval);
  }, [importGroups, isRTL]);

  // Handle File Upload
  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = evt.target?.result;
        if (!data) return;
        const wb = XLSX.read(data, { type: 'array' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const rows = XLSX.utils.sheet_to_json(ws, { header: 1 }) as any[][];

        const importedContacts: Contact[] = rows
          .slice(1) // Skip header
          .filter(row => row[1]) // Must have phone
          .map((row) => ({
            id: crypto.randomUUID(),
            name: String(row[0] || 'Unknown'),
            phone: String(row[1]),
            status: 'PENDING',
            outcome: 'NONE',
            notified: false
          }));

        if (importedContacts.length === 0) {
          setError(t.errorNoContacts);
          return;
        }

        const newGroup: ImportGroup = {
          id: crypto.randomUUID(),
          filename: file.name,
          date: new Date().toLocaleString(language === 'ar' ? 'ar-EG' : 'en-US'),
          contacts: importedContacts,
          isExpanded: true
        };

        setImportGroups(prev => [...prev, newGroup]);
        setError(null);
      } catch (err) {
        setError(t.errorFile);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleBackup = () => {
    const dataStr = JSON.stringify({
      importGroups,
      delaySeconds,
      mode,
      language
    }, null, 2);
    const dataUri = 'data:application/json;charset=utf-8,'+ encodeURIComponent(dataStr);
    
    const exportFileDefaultName = `autocall-backup-${new Date().toISOString().split('T')[0]}.json`;
    
    const linkElement = document.createElement('a');
    linkElement.setAttribute('href', dataUri);
    linkElement.setAttribute('download', exportFileDefaultName);
    linkElement.click();
    setError(t.backupSuccess);
  };

  const handleRestore = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const content = evt.target?.result as string;
        const data = JSON.parse(content);
        
        if (data.importGroups) {
          setImportGroups(data.importGroups);
          if (data.delaySeconds) setDelaySeconds(data.delaySeconds);
          if (data.mode) setMode(data.mode);
          if (data.language) setLanguage(data.language);
          setError(t.restoreSuccess);
        } else if (data.contacts) {
          // Legacy support for single list backups
          const legacyGroup: ImportGroup = {
            id: crypto.randomUUID(),
            filename: "Restored Backup",
            date: new Date().toLocaleString(language === 'ar' ? 'ar-EG' : 'en-US'),
            contacts: data.contacts,
            isExpanded: true
          };
          setImportGroups([legacyGroup]);
          setError(t.restoreSuccess);
        } else {
          setError(t.restoreError);
        }
      } catch (err) {
        setError(t.restoreError);
      }
    };
    reader.readAsText(file);
  };

  const handleReset = async () => {
    if (window.confirm(t.resetConfirm)) {
      await clearAll();
      const keys = ['auto_sales_groups', 'auto_sales_lang', 'auto_sales_delay', 'auto_sales_mode', 'auto_sales_theme', 'auto_sales_profile'];
      keys.forEach(k => localStorage.removeItem(k));
      window.location.reload();
    }
  };

  const startCalling = () => {
    const hasPending = importGroups.some(g => g.contacts.some(c => c.status === 'PENDING'));
    if (!hasPending) return;
    setIsCalling(true);
    setError(null);
  };

  const stopCalling = () => {
    setIsCalling(false);
    if (timerRef.current) clearTimeout(timerRef.current);
    setActiveContactId(null);
  };

  const clearList = () => {
    stopCalling();
    setImportGroups([]);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const updateContactStatus = (id: string, status: CallStatus, extra?: Partial<Contact>) => {
    setImportGroups(prev => prev.map(group => ({
      ...group,
      contacts: group.contacts.map(c => c.id === id ? { 
        ...c, 
        status, 
        ...extra,
        // Reset notified if a new reminder time is set
        notified: extra?.reminderTime ? false : c.notified 
      } : c)
    })));
  };

  const handleFinishNotes = () => {
    if (activeContactId !== null) {
      const finalStatus = activeOutcome === 'SKIP' ? 'SKIPPED' : 'COMPLETED';
      updateContactStatus(activeContactId, finalStatus, { 
        notes: activeNote, 
        outcome: activeOutcome,
        reminderTime: reminderDate || undefined 
      });
      setIsEditingNotes(false);
      setActiveNote('');
      setActiveOutcome('NONE');
      setReminderDate('');
    }
  };

  const toggleListening = () => {
    if (!('webkitSpeechRecognition' in window) && !('SpeechRecognition' in window)) {
      setError("Speech recognition not supported in this browser.");
      return;
    }

    if (isListening) {
      setIsListening(false);
      return;
    }

    const SpeechRecognition = (window as any).SpeechRecognition || (window as any).webkitSpeechRecognition;
    const recognition = new SpeechRecognition();
    recognition.lang = language === 'ar' ? 'ar-SA' : 'en-US';
    recognition.continuous = false;
    recognition.interimResults = false;

    recognition.onstart = () => setIsListening(true);
    recognition.onend = () => setIsListening(false);
    recognition.onerror = () => setIsListening(false);
    recognition.onresult = (event: any) => {
      const transcript = event.results[0][0].transcript;
      setActiveNote(prev => prev + (prev ? ' ' : '') + transcript);
    };

    recognition.start();
  };

  // Calling Loop Logic
  useEffect(() => {
    if (!isCalling || isEditingNotes) return;

    const runLoop = async () => {
      const allContacts = importGroups.flatMap(g => g.contacts);
      // Find first pending contact
      const nextIndex = allContacts.findIndex(c => c.status === 'PENDING');
      
      if (nextIndex === -1) {
        setIsCalling(false);
        setActiveContactId(null);
        return;
      }

      const contact = allContacts[nextIndex];
      setActiveContactId(contact.id);

      // Step 1: Mark as Calling
      updateContactStatus(contact.id, 'CALLING');

      if (mode === 'MANUAL') {
        window.location.href = `tel:${contact.phone}`;
      }
      
      // Automatically open notes field
      setIsEditingNotes(true);
      setActiveNote(contact.notes || '');
      setReminderDate(contact.reminderTime || '');
    };

    runLoop();

    return () => {
      if (timerRef.current) clearTimeout(timerRef.current);
    };
  }, [isCalling, importGroups, isEditingNotes, mode]);

  if (!isLoaded) {
    return (
      <div className="min-h-screen bg-zinc-950 flex items-center justify-center">
        <div className="flex flex-col items-center gap-4">
          <div className="w-12 h-12 border-4 border-blue-500 border-t-transparent rounded-full animate-spin" />
          <p className="text-zinc-400 font-medium animate-pulse">جاري تحميل البيانات...</p>
        </div>
      </div>
    );
  }

  if (showActivationOverlay && !isActivated) {
    return (
      <div className="min-h-screen bg-zinc-950 flex items-center justify-center p-6" dir={isRTL ? "rtl" : "ltr"}>
        <motion.div 
          initial={{ opacity: 0, scale: 0.9 }}
          animate={{ opacity: 1, scale: 1 }}
          className="glass max-w-md w-full p-8 rounded-3xl border-red-500/30 text-center space-y-6"
        >
          <div className="w-20 h-20 bg-red-500/20 rounded-full flex items-center justify-center mx-auto mb-4">
            <AlertCircle className="w-10 h-10 text-red-500" />
          </div>
          <h2 className="text-2xl font-bold text-white">{t.trialExpired}</h2>
          <p className="text-zinc-400 text-sm leading-relaxed">
            {t.activationRequired}. {t.contactSupport}
          </p>
          
          <div className="bg-zinc-900 p-4 rounded-2xl border border-zinc-800 space-y-2">
            <p className="text-emerald-400 font-bold text-lg">+201094376356</p>
            <div className="pt-2 border-t border-zinc-800">
              <p className="text-[10px] text-zinc-500 uppercase tracking-widest mb-1">{t.deviceId}</p>
              <p className="font-mono text-blue-400 font-bold">{deviceId}</p>
            </div>
          </div>

          <div className="space-y-3">
            <input 
              type="text" 
              value={activationInput}
              onChange={(e) => setActivationInput(e.target.value)}
              placeholder={t.enterCode}
              className="input-field w-full text-center font-mono tracking-widest uppercase"
            />
            <button 
              onClick={handleActivate}
              className="btn-primary w-full py-3 bg-blue-600 hover:bg-blue-500 shadow-lg shadow-blue-600/20"
            >
              <Check className="w-5 h-5" />
              {t.activate}
            </button>
          </div>
        </motion.div>
      </div>
    );
  }

  return (
    <div className={cn("min-h-screen p-3 md:p-8 max-w-4xl mx-auto transition-colors duration-300", isRTL && "font-sans", theme === 'light' ? "bg-zinc-50 text-zinc-900" : "bg-zinc-950 text-zinc-100")} dir={isRTL ? "rtl" : "ltr"}>
      {/* Header */}
      <header className="mb-8 flex flex-col md:flex-row md:items-center justify-between gap-6">
        <div className="flex items-center gap-4">
          {profile.avatar ? (
            <img 
              src={profile.avatar} 
              alt={profile.name} 
              className="w-14 h-14 rounded-full object-cover border-2 border-blue-500/30 shadow-lg"
              referrerPolicy="no-referrer"
            />
          ) : (
            <div className="w-14 h-14 rounded-full bg-blue-500/10 flex items-center justify-center border-2 border-blue-500/30 text-blue-500 shadow-lg">
              <PhoneCall className="w-8 h-8" />
            </div>
          )}
          <div>
            <h1 className="text-2xl md:text-3xl font-bold tracking-tight text-blue-500 flex items-center gap-2">
              {profile.name || t.title}
            </h1>
            <p className="text-zinc-500 dark:text-zinc-400 text-sm">{t.subtitle}</p>
          </div>
        </div>
        
        <div className="grid grid-cols-3 gap-2 w-full md:w-auto">
          <button 
            onClick={() => setShowReminders(!showReminders)}
            className={cn(
              "btn-secondary h-9 px-2 text-[11px] flex-1 min-w-0",
              showReminders && "bg-blue-600/20 border-blue-500 text-blue-400"
            )}
          >
            <Bell className="w-3.5 h-3.5 shrink-0" />
            <span className="truncate">{t.reminders}</span>
          </button>
          <button 
            onClick={() => fileInputRef.current?.click()}
            className="btn-secondary h-9 px-2 text-[11px] flex-1 min-w-0"
          >
            <Upload className="w-3.5 h-3.5 shrink-0" />
            <span className="truncate">{t.import}</span>
          </button>
          <button 
            onClick={() => setShowSettings(true)}
            className="btn-secondary h-9 px-2 text-[11px] flex-1 min-w-0"
          >
            <Settings2 className="w-3.5 h-3.5 shrink-0" />
            <span className="truncate">{t.settings}</span>
          </button>
          <input 
            type="file" 
            ref={fileInputRef}
            onChange={handleFileUpload}
            accept=".xlsx, .xls, .csv"
            className="hidden"
          />
        </div>
        {importGroups.length > 0 && (
          <div className="flex justify-end md:justify-start">
            <button onClick={clearList} className="p-2 text-zinc-500 hover:text-red-400 transition-colors">
              <Trash2 className="w-5 h-5" />
            </button>
          </div>
        )}
      </header>

      {/* Settings Modal */}
      <AnimatePresence>
        {showSettings && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/60 backdrop-blur-sm">
            <motion.div 
              initial={{ opacity: 0, scale: 0.9, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.9, y: 20 }}
              className="glass w-full max-w-md rounded-2xl p-6 relative overflow-hidden"
            >
              <button 
                onClick={() => setShowSettings(false)}
                className="absolute top-4 right-4 p-1 text-zinc-500 hover:text-zinc-100 transition-colors"
              >
                <X className="w-5 h-5" />
              </button>

              <h2 className="text-xl font-bold mb-6 flex items-center gap-2">
                <Settings2 className="w-6 h-6 text-blue-400" />
                {t.settings}
              </h2>

              <div className="space-y-6">
                {/* Language Selection */}
                <div>
                  <label className="text-sm text-zinc-500 dark:text-zinc-400 block mb-3 flex items-center gap-2">
                    <Languages className="w-4 h-4" />
                    {t.language}
                  </label>
                  <div className="grid grid-cols-2 gap-2">
                    <button 
                      onClick={() => setLanguage('en')}
                      className={cn(
                        "px-3 py-2 rounded-lg text-sm font-medium transition-all border",
                        language === 'en' ? "bg-blue-600/20 border-blue-500 text-blue-400" : "bg-zinc-100 dark:bg-zinc-900 border-zinc-200 dark:border-zinc-800 text-zinc-500"
                      )}
                    >
                      {t.english}
                    </button>
                    <button 
                      onClick={() => setLanguage('ar')}
                      className={cn(
                        "px-3 py-2 rounded-lg text-sm font-medium transition-all border",
                        language === 'ar' ? "bg-blue-600/20 border-blue-500 text-blue-400" : "bg-zinc-100 dark:bg-zinc-900 border-zinc-200 dark:border-zinc-800 text-zinc-500"
                      )}
                    >
                      {t.arabic}
                    </button>
                  </div>
                </div>

                {/* Theme Selection */}
                <div>
                  <label className="text-sm text-zinc-500 dark:text-zinc-400 block mb-3 flex items-center gap-2">
                    <ListFilter className="w-4 h-4" />
                    {t.theme}
                  </label>
                  <div className="grid grid-cols-2 gap-2">
                    <button 
                      onClick={() => setTheme('light')}
                      className={cn(
                        "px-3 py-2 rounded-lg text-sm font-medium transition-all border flex items-center justify-center gap-2",
                        theme === 'light' ? "bg-blue-600/20 border-blue-500 text-blue-400" : "bg-zinc-100 dark:bg-zinc-900 border-zinc-200 dark:border-zinc-800 text-zinc-500"
                      )}
                    >
                      <Circle className="w-4 h-4" />
                      {t.light}
                    </button>
                    <button 
                      onClick={() => setTheme('dark')}
                      className={cn(
                        "px-3 py-2 rounded-lg text-sm font-medium transition-all border flex items-center justify-center gap-2",
                        theme === 'dark' ? "bg-blue-600/20 border-blue-500 text-blue-400" : "bg-zinc-100 dark:bg-zinc-900 border-zinc-200 dark:border-zinc-800 text-zinc-500"
                      )}
                    >
                      <Square className="w-4 h-4" />
                      {t.dark}
                    </button>
                  </div>
                </div>

                {/* Google Sync Section */}
                <div className="pt-4 border-t border-zinc-200 dark:border-white/10">
                  <label className="text-sm text-zinc-500 dark:text-zinc-400 block mb-3 flex items-center gap-2">
                    <Cloud className="w-4 h-4" />
                    {t.syncCloud}
                  </label>
                  {googleUser ? (
                    <div className="flex items-center justify-between bg-zinc-100 dark:bg-zinc-900 p-3 rounded-xl border border-zinc-200 dark:border-zinc-800">
                      <div className="flex items-center gap-3">
                        <img src={googleUser.picture} alt="Google" className="w-8 h-8 rounded-full" referrerPolicy="no-referrer" />
                        <div>
                          <p className="text-xs font-bold text-zinc-200">{googleUser.name}</p>
                          <p className="text-[10px] text-zinc-500">{googleUser.email}</p>
                        </div>
                      </div>
                      <button 
                        onClick={handleGoogleLogout}
                        className="p-2 text-zinc-500 hover:text-red-400 transition-colors"
                      >
                        <LogOut className="w-4 h-4" />
                      </button>
                    </div>
                  ) : (
                    <button 
                      onClick={handleGoogleLogin}
                      className="btn-secondary w-full flex items-center justify-center gap-3 bg-white dark:bg-white text-black hover:bg-zinc-100 border-none"
                    >
                      <img src="https://www.google.com/favicon.ico" className="w-4 h-4" alt="Google" />
                      {t.googleLogin}
                    </button>
                  )}
                </div>

                {/* Profile Settings */}
                <div className="pt-4 border-t border-zinc-200 dark:border-white/10">
                  <label className="text-sm text-zinc-500 dark:text-zinc-400 block mb-3 flex items-center gap-2">
                    <Settings2 className="w-4 h-4" />
                    {t.profile}
                  </label>
                  <div className="space-y-4">
                    <div className="flex items-center gap-4">
                      <div 
                        onClick={() => avatarInputRef.current?.click()}
                        className="w-16 h-16 rounded-full bg-zinc-100 dark:bg-zinc-900 border-2 border-dashed border-zinc-300 dark:border-zinc-700 flex items-center justify-center cursor-pointer hover:border-blue-500 transition-colors overflow-hidden"
                      >
                        {profile.avatar ? (
                          <img src={profile.avatar} alt="Avatar" className="w-full h-full object-cover" referrerPolicy="no-referrer" />
                        ) : (
                          <Upload className="w-6 h-6 text-zinc-400" />
                        )}
                      </div>
                      <div className="flex-1">
                        <input 
                          type="text" 
                          value={profile.name}
                          onChange={(e) => setProfile(prev => ({ ...prev, name: e.target.value }))}
                          placeholder={t.name}
                          className="input-field w-full text-sm"
                        />
                      </div>
                      <input 
                        type="file" 
                        ref={avatarInputRef}
                        onChange={handleAvatarUpload}
                        accept="image/*"
                        className="hidden"
                      />
                    </div>
                  </div>
                </div>

                {/* Backup & Restore */}
                <div className="pt-4 border-t border-zinc-200 dark:border-white/10 space-y-3">
                  <button 
                    onClick={handleBackup}
                    className="btn-secondary w-full justify-start"
                  >
                    <Download className="w-4 h-4" />
                    {t.backup}
                  </button>
                  <button 
                    onClick={() => backupInputRef.current?.click()}
                    className="btn-secondary w-full justify-start"
                  >
                    <FileUp className="w-4 h-4" />
                    {t.restore}
                  </button>
                  <button 
                    onClick={handleReset}
                    className="btn-secondary w-full justify-start text-red-400 hover:bg-red-500/10 border-red-500/20"
                  >
                    <Trash2 className="w-4 h-4" />
                    {t.resetApp}
                  </button>
                  <input 
                    type="file" 
                    ref={backupInputRef}
                    onChange={handleRestore}
                    accept=".json"
                    className="hidden"
                  />
                </div>

                <button 
                  onClick={() => setShowSettings(false)}
                  className="btn-primary w-full mt-4"
                >
                  {t.close}
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

          {/* Trial Status Badge */}
          {!isActivated && (
            <div className="mb-6 p-3 bg-blue-500/10 border border-blue-500/20 rounded-xl flex items-center justify-between text-xs">
              <div className="flex items-center gap-2 text-blue-400">
                <Clock className="w-4 h-4" />
                <span>{t.trialStatus}</span>
              </div>
              <div className="font-bold text-blue-400">
                {getRemainingDays()} {t.trialDaysLeft}
              </div>
            </div>
          )}

          {error && (
            <motion.div 
              initial={{ opacity: 0, y: -10 }}
              animate={{ opacity: 1, y: 0 }}
              className="mb-6 p-4 bg-blue-500/10 border border-blue-500/20 rounded-xl flex items-center gap-3 text-blue-400"
            >
              <AlertCircle className="w-5 h-5 shrink-0" />
              <p>{error}</p>
            </motion.div>
          )}

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-6">
        {/* Controls Panel */}
        <div className="lg:col-span-1 space-y-6">
          {/* Active Call Section */}
          <AnimatePresence>
            {isEditingNotes && activeContactId !== null && (
              <motion.section 
                initial={{ opacity: 0, scale: 0.9 }}
                animate={{ opacity: 1, scale: 1 }}
                exit={{ opacity: 0, scale: 0.9 }}
                className="glass rounded-2xl p-6 border-blue-500/30 bg-blue-50 dark:bg-blue-600/5 ring-1 ring-blue-500/20"
              >
                {(() => {
                  const contact = allContacts.find(c => c.id === activeContactId);
                  if (!contact) return null;
                  return (
                    <>
                      <div className="flex items-center gap-3 mb-4">
                        <div className="w-10 h-10 rounded-full bg-blue-500/20 text-blue-600 dark:text-blue-400 flex items-center justify-center animate-pulse">
                          <Phone className="w-5 h-5" />
                        </div>
                        <div>
                          <h3 className="font-bold text-blue-600 dark:text-blue-400">{contact.name}</h3>
                          <p className="text-xs text-zinc-500 dark:text-zinc-400 font-mono">{contact.phone}</p>
                        </div>
                      </div>

                      <div className="space-y-4">
                        <div>
                          <label className="text-xs text-zinc-500 dark:text-zinc-400 uppercase tracking-wider font-semibold mb-2 block">{t.outcome}</label>
                          <div className="grid grid-cols-2 gap-2">
                            <button 
                              onClick={() => setActiveOutcome('INTERESTED')}
                              className={cn(
                                "flex items-center justify-center gap-2 p-2 rounded-lg text-xs font-medium border transition-all",
                                activeOutcome === 'INTERESTED' ? "bg-emerald-600/20 border-emerald-500 text-emerald-600 dark:text-emerald-400" : "bg-white dark:bg-zinc-900 border-zinc-200 dark:border-zinc-800 text-zinc-500"
                              )}
                            >
                              <ThumbsUp className="w-3.5 h-3.5" />
                              {t.interested}
                            </button>
                            <button 
                              onClick={() => setActiveOutcome('NOT_INTERESTED')}
                              className={cn(
                                "flex items-center justify-center gap-2 p-2 rounded-lg text-xs font-medium border transition-all",
                                activeOutcome === 'NOT_INTERESTED' ? "bg-red-600/20 border-red-500 text-red-600 dark:text-red-400" : "bg-white dark:bg-zinc-900 border-zinc-200 dark:border-zinc-800 text-zinc-500"
                              )}
                            >
                              <ThumbsDown className="w-3.5 h-3.5" />
                              {t.notInterested}
                            </button>
                            <button 
                              onClick={() => setActiveOutcome('NO_ANSWER')}
                              className={cn(
                                "flex items-center justify-center gap-2 p-2 rounded-lg text-xs font-medium border transition-all",
                                activeOutcome === 'NO_ANSWER' ? "bg-amber-600/20 border-amber-500 text-amber-600 dark:text-amber-400" : "bg-white dark:bg-zinc-900 border-zinc-200 dark:border-zinc-800 text-zinc-500"
                              )}
                            >
                              <PhoneOff className="w-3.5 h-3.5" />
                              {t.noAnswer}
                            </button>
                            <button 
                              onClick={() => setActiveOutcome('POSTPONED')}
                              className={cn(
                                "flex items-center justify-center gap-2 p-2 rounded-lg text-xs font-medium border transition-all",
                                activeOutcome === 'POSTPONED' ? "bg-blue-600/20 border-blue-500 text-blue-600 dark:text-blue-400" : "bg-white dark:bg-zinc-900 border-zinc-200 dark:border-zinc-800 text-zinc-500"
                              )}
                            >
                              <History className="w-3.5 h-3.5" />
                              {t.postponed}
                            </button>
                            <button 
                              onClick={() => setActiveOutcome('SKIP')}
                              className={cn(
                                "flex items-center justify-center gap-2 p-2 rounded-lg text-xs font-medium border transition-all",
                                activeOutcome === 'SKIP' ? "bg-zinc-600/20 border-zinc-500 text-zinc-600 dark:text-zinc-400" : "bg-white dark:bg-zinc-900 border-zinc-200 dark:border-zinc-800 text-zinc-500"
                              )}
                            >
                              <X className="w-3.5 h-3.5" />
                              {t.skip}
                            </button>
                          </div>
                        </div>

                        <div>
                          <div className="flex items-center justify-between mb-1">
                            <label className="text-xs text-zinc-500 dark:text-zinc-400 uppercase tracking-wider font-semibold block">{t.notes}</label>
                            <button 
                              onClick={toggleListening}
                              className={cn(
                                "flex items-center gap-1 text-[10px] px-2 py-0.5 rounded-full border transition-all",
                                isListening ? "bg-red-500/20 border-red-500 text-red-600 dark:text-red-400 animate-pulse" : "bg-zinc-100 dark:bg-zinc-800 border-zinc-200 dark:border-zinc-700 text-zinc-500 dark:text-zinc-400 hover:text-zinc-900 dark:hover:text-zinc-200"
                              )}
                            >
                              {isListening ? <MicOff className="w-3 h-3" /> : <Mic className="w-3 h-3" />}
                              {isListening ? t.listening : t.voiceNote}
                            </button>
                          </div>
                          <textarea 
                            value={activeNote}
                            onChange={(e) => setActiveNote(e.target.value)}
                            placeholder={t.notesPlaceholder}
                            className="input-field w-full h-20 resize-none text-sm"
                          />
                        </div>

                        <div>
                          <label className="text-xs text-zinc-500 dark:text-zinc-400 uppercase tracking-wider font-semibold mb-1 block">{t.setReminder}</label>
                          <div className="flex items-center gap-2">
                            <Calendar className="w-4 h-4 text-zinc-500" />
                            <input 
                              type="datetime-local" 
                              value={reminderDate}
                              onChange={(e) => setReminderDate(e.target.value)}
                              className="input-field w-full text-xs"
                            />
                          </div>
                        </div>

                        <button 
                          onClick={handleFinishNotes}
                          className="btn-primary w-full py-2 bg-emerald-600 hover:bg-emerald-500 shadow-lg shadow-emerald-600/20"
                        >
                          <Check className="w-4 h-4" />
                          {t.doneNext}
                        </button>
                      </div>
                    </>
                  );
                })()}
              </motion.section>
            )}
          </AnimatePresence>

          <section className="glass rounded-2xl p-6">
            <h2 className="text-lg font-semibold mb-4 flex items-center gap-2">
              <Settings2 className="w-5 h-5 text-blue-400" />
              {t.config}
            </h2>
            
            <div className="space-y-4">
              <div>
                <label className="text-sm text-zinc-400 block mb-2">{t.delay}</label>
                <div className="flex items-center gap-3">
                  <Clock className="w-5 h-5 text-zinc-500" />
                  <input 
                    type="number" 
                    value={delaySeconds}
                    onChange={(e) => setDelaySeconds(Math.max(1, parseInt(e.target.value) || 1))}
                    className="input-field w-full"
                    min="1"
                    disabled={isCalling}
                  />
                </div>
              </div>

              <div>
                <label className="text-sm text-zinc-400 block mb-2">{t.opMode}</label>
                <div className="grid grid-cols-2 gap-2">
                  <button 
                    onClick={() => setMode('SIMULATION')}
                    className={cn(
                      "px-3 py-2 rounded-lg text-sm font-medium transition-all border",
                      mode === 'SIMULATION' ? "bg-blue-600/20 border-blue-500 text-blue-400" : "bg-zinc-900 border-zinc-800 text-zinc-500"
                    )}
                    disabled={isCalling}
                  >
                    {t.simulation}
                  </button>
                  <button 
                    onClick={() => setMode('MANUAL')}
                    className={cn(
                      "px-3 py-2 rounded-lg text-sm font-medium transition-all border",
                      mode === 'MANUAL' ? "bg-blue-600/20 border-blue-500 text-blue-400" : "bg-zinc-900 border-zinc-800 text-zinc-500"
                    )}
                    disabled={isCalling}
                  >
                    {t.manual}
                  </button>
                </div>
              </div>
            </div>

            <div className="mt-8 space-y-3">
              {!isCalling ? (
                <button 
                  onClick={startCalling}
                  disabled={allContacts.length === 0}
                  className="btn-primary w-full py-3 text-lg shadow-lg shadow-blue-600/20"
                >
                  <Play className="w-5 h-5 fill-current" />
                  {t.start}
                </button>
              ) : (
                <button 
                  onClick={stopCalling}
                  className="btn-secondary w-full py-3 text-lg border-red-500/50 text-red-400 hover:bg-red-500/10"
                >
                  <Square className="w-5 h-5 fill-current" />
                  {t.stop}
                </button>
              )}
            </div>
          </section>

          {importGroups.length > 0 && (
            <section className="glass rounded-2xl p-6">
              <h3 className="text-sm font-medium text-zinc-400 uppercase tracking-wider mb-4">{t.stats}</h3>
              <div className="grid grid-cols-2 gap-3">
                <div className="bg-zinc-900/50 p-3 rounded-xl border border-zinc-800">
                  <div className="text-xl font-bold text-emerald-400">{allContacts.filter(c => c.outcome === 'INTERESTED').length}</div>
                  <div className="text-[10px] text-zinc-500 uppercase tracking-tighter">{t.interested}</div>
                </div>
                <div className="bg-zinc-900/50 p-3 rounded-xl border border-zinc-800">
                  <div className="text-xl font-bold text-red-400">{allContacts.filter(c => c.outcome === 'NOT_INTERESTED').length}</div>
                  <div className="text-[10px] text-zinc-500 uppercase tracking-tighter">{t.notInterested}</div>
                </div>
                <div className="bg-zinc-900/50 p-3 rounded-xl border border-zinc-800">
                  <div className="text-xl font-bold text-amber-400">{allContacts.filter(c => c.outcome === 'NO_ANSWER').length}</div>
                  <div className="text-[10px] text-zinc-500 uppercase tracking-tighter">{t.noAnswer}</div>
                </div>
                <div className="bg-zinc-900/50 p-3 rounded-xl border border-zinc-800">
                  <div className="text-xl font-bold text-blue-400">{allContacts.filter(c => c.outcome === 'POSTPONED').length}</div>
                  <div className="text-[10px] text-zinc-500 uppercase tracking-tighter">{t.postponed}</div>
                </div>
                <div className="bg-zinc-900/50 p-3 rounded-xl border border-zinc-800">
                  <div className="text-xl font-bold text-zinc-400">{allContacts.filter(c => c.outcome === 'SKIP').length}</div>
                  <div className="text-[10px] text-zinc-500 uppercase tracking-tighter">{t.skip}</div>
                </div>
              </div>
              <div className="mt-4 pt-4 border-t border-white/5 grid grid-cols-2 gap-3">
                <div className="flex flex-col">
                  <span className="text-lg font-bold text-zinc-300">{allContacts.filter(c => c.status === 'PENDING').length}</span>
                  <span className="text-[10px] text-zinc-500 uppercase tracking-tighter">{t.remaining}</span>
                </div>
                <div className="flex flex-col">
                  <span className="text-lg font-bold text-zinc-300">{allContacts.length}</span>
                  <span className="text-[10px] text-zinc-500 uppercase tracking-tighter">{t.total}</span>
                </div>
              </div>
            </section>
          )}
        </div>

        {/* List Panel */}
        <div className="lg:col-span-2">
          <div className="glass rounded-2xl overflow-hidden flex flex-col h-[700px]">
            <div className="p-4 border-b border-white/10 flex items-center justify-between bg-white/5">
              <h2 className="font-semibold flex items-center gap-2">
                {showReminders ? (
                  <Bell className="w-5 h-5 text-amber-400" />
                ) : (
                  <FolderArchive className="w-5 h-5 text-blue-400" />
                )}
                {showReminders ? t.remindersList : t.archive}
                <span className="text-xs font-normal text-zinc-500 ml-2">
                  ({(showReminders ? reminders : allContacts).length} {t.total})
                </span>
              </h2>
              
              <div className="flex items-center gap-2">
                <div className="relative">
                  <ListFilter className="w-4 h-4 absolute left-2.5 top-1/2 -translate-y-1/2 text-zinc-500" />
                  <input 
                    type="text"
                    value={searchTerm}
                    onChange={(e) => setSearchTerm(e.target.value)}
                    placeholder={t.search}
                    className="bg-zinc-900/50 border border-zinc-800 rounded-lg pl-9 pr-3 py-1.5 text-xs focus:outline-none focus:ring-1 focus:ring-blue-500/50 w-32 md:w-48 transition-all"
                  />
                </div>
                <button 
                  onClick={() => setShowReminders(false)}
                  className={cn(
                    "p-1.5 rounded-md transition-all",
                    !showReminders ? "bg-zinc-800 text-zinc-100" : "text-zinc-500 hover:text-zinc-300"
                  )}
                >
                  <ListFilter className="w-4 h-4" />
                </button>
              </div>
            </div>

            <div className="flex-1 overflow-y-auto p-4 space-y-4 custom-scrollbar">
              <AnimatePresence mode="popLayout">
                {showReminders ? (
                  filteredReminders.length === 0 ? (
                    <motion.div 
                      initial={{ opacity: 0 }}
                      animate={{ opacity: 1 }}
                      className="h-full flex flex-col items-center justify-center text-zinc-500 space-y-4"
                    >
                      <div className="w-16 h-16 rounded-full bg-zinc-900 flex items-center justify-center">
                        <Bell className="w-8 h-8" />
                      </div>
                      <p>{t.noReminders}</p>
                    </motion.div>
                  ) : (
                    filteredReminders.map((contact, index) => (
                      <ContactItem key={contact.id} contact={contact} index={index} t={t} isRTL={isRTL} language={language} onEdit={setEditingContact} />
                    ))
                  )
                ) : importGroups.length === 0 ? (
                  <motion.div 
                    initial={{ opacity: 0 }}
                    animate={{ opacity: 1 }}
                    className="h-full flex flex-col items-center justify-center text-zinc-500 space-y-4"
                  >
                    <div className="w-16 h-16 rounded-full bg-zinc-900 flex items-center justify-center">
                      <Upload className="w-8 h-8" />
                    </div>
                    <p>{t.noImports}</p>
                    <p className="text-xs text-zinc-600">{t.formatHint}</p>
                  </motion.div>
                ) : (
                  filteredGroups.map((group) => (
                    <div key={group.id} className="space-y-2">
                      <button 
                        onClick={() => setImportGroups(prev => prev.map(g => g.id === group.id ? { ...g, isExpanded: !g.isExpanded } : g))}
                        className="w-full flex items-center justify-between p-3 rounded-xl bg-zinc-900/80 border border-zinc-800 hover:border-zinc-700 transition-all group"
                      >
                        <div className="flex items-center gap-3">
                          <div className="w-8 h-8 rounded-lg bg-blue-500/10 text-blue-400 flex items-center justify-center">
                            <FileSpreadsheet className="w-4 h-4" />
                          </div>
                          <div className="text-left">
                            <h3 className="text-sm font-bold text-zinc-200 group-hover:text-blue-400 transition-colors">{group.filename}</h3>
                            <p className="text-[10px] text-zinc-500">{t.importedOn}: {group.date}</p>
                          </div>
                        </div>
                        <div className="flex items-center gap-3">
                          <span className="text-[10px] font-mono text-zinc-500 bg-zinc-800 px-2 py-0.5 rounded">
                            {group.contacts.filter(c => c.status === 'COMPLETED').length}/{group.contacts.length}
                          </span>
                          {group.isExpanded ? <ChevronDown className="w-4 h-4 text-zinc-500" /> : <ChevronRight className="w-4 h-4 text-zinc-500" />}
                        </div>
                      </button>
                      
                      <AnimatePresence>
                        {group.isExpanded && (
                          <motion.div 
                            initial={{ height: 0, opacity: 0 }}
                            animate={{ height: 'auto', opacity: 1 }}
                            exit={{ height: 0, opacity: 0 }}
                            className="overflow-hidden space-y-2 px-1"
                          >
                            {group.contacts.map((contact, index) => (
                              <ContactItem key={contact.id} contact={contact} index={index} t={t} isRTL={isRTL} language={language} onEdit={setEditingContact} />
                            ))}
                          </motion.div>
                        )}
                      </AnimatePresence>
                    </div>
                  ))
                )}
              </AnimatePresence>
            </div>
          </div>
        </div>
      </div>

      {/* Edit Contact Modal */}
      <AnimatePresence>
        {editingContact && (
          <div className="fixed inset-0 z-[60] flex items-center justify-center p-4 bg-black/60 backdrop-blur-sm">
            <motion.div 
              initial={{ opacity: 0, scale: 0.9, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.9, y: 20 }}
              className="glass w-full max-w-md rounded-2xl p-6 relative overflow-hidden"
            >
              <button 
                onClick={() => setEditingContact(null)}
                className="absolute top-4 right-4 p-1 text-zinc-500 hover:text-zinc-100 transition-colors"
              >
                <X className="w-5 h-5" />
              </button>

              <h2 className="text-xl font-bold mb-6 flex items-center gap-2">
                <Settings2 className="w-5 h-5 text-blue-400" />
                {t.editContact}
              </h2>

              <div className="space-y-4">
                <div>
                  <label className="text-xs text-zinc-500 uppercase tracking-wider mb-1 block">{t.name}</label>
                  <input 
                    type="text" 
                    value={editingContact.name}
                    onChange={(e) => setEditingContact({ ...editingContact, name: e.target.value })}
                    className="input-field w-full"
                  />
                </div>
                <div>
                  <label className="text-xs text-zinc-500 uppercase tracking-wider mb-1 block">{t.phoneNumber}</label>
                  <input 
                    type="text" 
                    value={editingContact.phone}
                    onChange={(e) => setEditingContact({ ...editingContact, phone: e.target.value })}
                    className="input-field w-full font-mono"
                  />
                </div>
                <div>
                  <label className="text-xs text-zinc-500 uppercase tracking-wider mb-1 block">{t.outcome}</label>
                  <select 
                    value={editingContact.outcome}
                    onChange={(e) => setEditingContact({ ...editingContact, outcome: e.target.value as CallOutcome })}
                    className="input-field w-full"
                  >
                    <option value="NONE">{t.none}</option>
                    <option value="INTERESTED">{t.interested}</option>
                    <option value="NOT_INTERESTED">{t.notInterested}</option>
                    <option value="NO_ANSWER">{t.noAnswer}</option>
                    <option value="POSTPONED">{t.postponed}</option>
                    <option value="SKIP">{t.skip}</option>
                  </select>
                </div>
                <div>
                  <label className="text-xs text-zinc-500 uppercase tracking-wider mb-1 block">{t.notes}</label>
                  <textarea 
                    value={editingContact.notes || ''}
                    onChange={(e) => setEditingContact({ ...editingContact, notes: e.target.value })}
                    className="input-field w-full h-24 resize-none"
                  />
                </div>

                <div className="flex gap-3 pt-4">
                  <button 
                    onClick={() => setEditingContact(null)}
                    className="btn-secondary flex-1"
                  >
                    {t.cancel}
                  </button>
                  <button 
                    onClick={() => handleUpdateContact(editingContact)}
                    className="btn-primary flex-1"
                  >
                    {t.update}
                  </button>
                </div>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>

      <style>{`
        .custom-scrollbar::-webkit-scrollbar {
          width: 6px;
        }
        .custom-scrollbar::-webkit-scrollbar-track {
          background: transparent;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb {
          background: #27272a;
          border-radius: 10px;
        }
        .custom-scrollbar::-webkit-scrollbar-thumb:hover {
          background: #3f3f46;
        }
      `}</style>
    </div>
  );
}
