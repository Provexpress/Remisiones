import { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowDownRight,
  ArrowRight,
  ArrowUpRight,
  BadgeDollarSign,
  Boxes,
  CalendarClock,
  CalendarRange,
  CheckCircle2,
  ChevronDown,
  CircleDollarSign,
  Cloud,
  Download,
  Eye,
  FileSpreadsheet,
  FileText,
  LayoutDashboard,
  Filter,
  ListChecks,
  LoaderCircle,
  Lock,
  LogIn,
  LogOut,
  Mail,
  PackageCheck,
  PlusCircle,
  RefreshCw,
  RotateCcw,
  Search,
  ShieldCheck,
  TrendingDown,
  TrendingUp,
  TriangleAlert,
  Upload,
  UsersRound,
  X,
  Zap,
} from 'lucide-react';
import {
  Area,
  AreaChart,
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  ComposedChart,
  LabelList,
  Legend,
  Line,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import { getExistingProfile, loadSharePointWorkbook, signIn, signOut } from './lib/auth';
import { CORPORATE_DIRECTORY, resolveUserAccess, canSendNotifications } from './lib/permissions';
import {
  AGE_ORDER,
  aggregateBy,
  buildAgeBreakdown,
  buildDailySeries,
  buildInitialCohortSeries,
  diffDays,
  exportOpenRemisionesToExcel,
  exportWithdrawnRemisionesToExcel,
  formatCutoff,
  formatDateTime,
  formatTimeOnly,
  getInitialCohortWithdrawnRecords,
  normalizeText,
  parseRemisionesWorkbook,
  summarize,
} from './lib/remisiones';
import type { AgeBreakdownItem, DailyPoint, DataSource, FileMetadata, InitialCohortPoint, ParsedWorkbook, Remision, Summary, UserProfile, WithdrawnRemisionDetail } from './types';
import { EmailNotificationModal } from './components/EmailNotificationModal';
import { LiveMonitorView } from './components/LiveMonitorView';
import { syncLiveRemisiones, buildWorkbookFromSupabase, formatTodayIso, type LiveProduct } from './lib/remisionesApi';
import {
  extractPeriodStructure,
  filterCutoffsByPeriod,
  getPeriodDescription,
  type PeriodFilterState,
  type PeriodStructure,
} from './lib/periodFilter';
import { PeriodFilterControl } from './components/PeriodFilterControl';

type Phase = 'welcome' | 'loading' | 'ready' | 'error';
type View = 'evolucion' | 'gestion' | 'live' | 'detail';

const currency = new Intl.NumberFormat('es-CO', {
  style: 'currency',
  currency: 'COP',
  maximumFractionDigits: 0,
});
const compactCurrency = new Intl.NumberFormat('es-CO', {
  style: 'currency',
  currency: 'COP',
  notation: 'compact',
  compactDisplay: 'short',
  maximumFractionDigits: 1,
});
const number = new Intl.NumberFormat('es-CO', { maximumFractionDigits: 0 });
const percent = new Intl.NumberFormat('es-CO', { style: 'percent', maximumFractionDigits: 1 });
const PIE_COLORS = ['#0066cc', '#30b96b', '#ff9f0a', '#af52de', '#ff453a', '#64d2ff'];

function App() {
  const [phase, setPhase] = useState<Phase>('welcome');
  const [user, setUser] = useState<UserProfile | null>(null);
  const [workbook, setWorkbook] = useState<ParsedWorkbook | null>(null);
  const [source, setSource] = useState<DataSource>('supabase');
  const [metadata, setMetadata] = useState<FileMetadata | null>(null);
  const [error, setError] = useState('');
  const [loadingMessage, setLoadingMessage] = useState('Cargando cortes y tablero en tiempo real…');
  const fileInput = useRef<HTMLInputElement>(null);

  const parseAndShow = async (buffer: ArrayBuffer, nextSource: DataSource, nextMetadata: FileMetadata) => {
    setLoadingMessage('Leyendo datos y grupos comerciales…');
    const parsed = await parseRemisionesWorkbook(buffer, {
      lastModifiedDateTime: nextMetadata.lastModifiedDateTime,
    });
    if (parsed.cutoffDateTime) {
      nextMetadata.lastModifiedDateTime = parsed.cutoffDateTime;
    }
    setWorkbook(parsed);
    setSource(nextSource);
    setMetadata(nextMetadata);
    setPhase('ready');
  };

  const loadFromSupabase = async (activeProfile?: UserProfile) => {
    setError('');
    setPhase('loading');
    setLoadingMessage('Cargando cortes y tablero en tiempo real…');
    try {
      const parsed = await buildWorkbookFromSupabase();
      setWorkbook(parsed);
      setSource('supabase');
      setMetadata({
        name: 'Supabase Cloud (Tiempo Real)',
        lastModifiedDateTime: parsed.cutoffDateTime,
      });
      setPhase('ready');

      // Auto-detección matutina: si el corte de hoy (en hora Colombia) aún no existe en Supabase,
      // sincronizar en segundo plano con el ERP para que el día de hoy aparezca automáticamente.
      const today = formatTodayIso();
      if (!parsed.cutoffs.includes(today)) {
        void (async () => {
          try {
            await syncLiveRemisiones();
            const fresh = await buildWorkbookFromSupabase();
            setWorkbook(fresh);
            setMetadata({
              name: 'Supabase Cloud (Tiempo Real)',
              lastModifiedDateTime: fresh.cutoffDateTime,
            });
          } catch (syncErr) {
            console.warn('Auto-sync matutino con ERP omitido o fallido:', syncErr);
          }
        })();
      }
    } catch (err) {
      console.warn('Supabase no disponible, intentando SharePoint como respaldo:', err);
      void loadRemote(activeProfile || user || undefined);
    }
  };

  const loadRemote = async (profile?: UserProfile) => {
    setError('');
    setPhase('loading');
    setLoadingMessage('Conectando con Microsoft 365…');
    try {
      const activeProfile = profile || await signIn();
      setUser(activeProfile);
      setLoadingMessage('Descargando Remisiones.xlsx desde SharePoint…');
      const result = await loadSharePointWorkbook();
      await parseAndShow(result.buffer, 'sharepoint', result.metadata);
    } catch (reason) {
      const message = reason instanceof Error ? reason.message : 'No fue posible cargar el archivo.';
      setError(message);
      setPhase('error');
    }
  };

  const handleMicrosoftSignIn = async () => {
    setError('');
    setPhase('loading');
    setLoadingMessage('Conectando con Microsoft 365…');
    try {
      const activeProfile = await signIn();
      setUser(activeProfile);
      await loadFromSupabase(activeProfile);
    } catch (reason) {
      const message = reason instanceof Error ? reason.message : 'No fue posible iniciar sesión con Microsoft.';
      setError(message);
      setPhase('error');
    }
  };

  useEffect(() => {
    let mounted = true;
    const initialize = async () => {
      try {
        const profile = await getExistingProfile();
        if (mounted && profile) {
          setUser(profile);
          void loadFromSupabase(profile);
        }
      } catch {
        // Sin sesión previa: permanecer en pantalla de inicio de Microsoft 365
      }
    };
    void initialize();
    return () => { mounted = false; };
    // La carga inicial solo se ejecuta al montar
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const handleLocalFile = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;
    setError('');
    setPhase('loading');
    setLoadingMessage('Abriendo el Excel local…');
    try {
      await parseAndShow(await file.arrayBuffer(), 'local', {
        name: file.name,
        size: file.size,
        lastModifiedDateTime: new Date(file.lastModified).toISOString(),
      });
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : 'No fue posible leer el Excel local.');
      setPhase('error');
    } finally {
      event.target.value = '';
    }
  };

  const refresh = async () => {
    if (source === 'supabase') {
      if (!user) {
        await handleMicrosoftSignIn();
        return;
      }
      setPhase('loading');
      setLoadingMessage('Sincronizando con ERP en vivo y Supabase…');
      try {
        await syncLiveRemisiones();
      } catch (syncErr) {
        console.warn('Error sincronizando con ERP en vivo, recargando Supabase:', syncErr);
      }
      await loadFromSupabase(user);
    }
    else if (source === 'sharepoint') await loadRemote(user || undefined);
    else fileInput.current?.click();
  };

  const logout = async () => {
    if (user) await signOut().catch(() => undefined);
    setUser(null);
    setWorkbook(null);
    setMetadata(null);
    setPhase('welcome');
  };

  return (
    <>
      <input
        ref={fileInput}
        className="visually-hidden"
        type="file"
        accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        onChange={handleLocalFile}
      />
      {phase === 'loading' && <LoadingScreen message={loadingMessage} />}
      {(phase === 'welcome' || phase === 'error') && (
        <WelcomeScreen
          error={error}
          onMicrosoft={() => void handleMicrosoftSignIn()}
          onLocal={() => fileInput.current?.click()}
        />
      )}
      {phase === 'ready' && workbook && (
        <Dashboard
          data={workbook}
          user={user}
          source={source}
          metadata={metadata}
          onRefresh={() => void refresh()}
          onLogout={() => void logout()}
          onUpdateWorkbook={(updated) => setWorkbook(updated)}
        />
      )}
    </>
  );
}

function WelcomeScreen({
  error,
  onMicrosoft,
  onLocal,
}: {
  error: string;
  onMicrosoft: () => void;
  onLocal: () => void;
}) {
  return (
    <main className="welcome-shell">
      <section className="welcome-copy">
        <div className="brand-lockup">
          <img src="/Logo.webp" alt="Provexpress" />
          <span>Control operativo</span>
        </div>
        <div className="eyebrow"><ShieldCheck size={16} /> Portal corporativo</div>
        <h1>Remisiones abiertas,<br /><span>bajo control.</span></h1>
        <p>
          Revisa el pendiente por facturar, identifica los casos críticos y sigue la gestión diaria
          de cada equipo desde una sola vista.
        </p>
        {error && (
          <div className="welcome-error" role="alert">
            <TriangleAlert size={19} />
            <div><strong>No pudimos completar el acceso</strong><span>{error}</span></div>
          </div>
        )}
        <div className="welcome-actions">
          <button className="button button-primary button-large" onClick={onMicrosoft}>
            <LogIn size={19} /> Iniciar con Microsoft
          </button>
          <button className="button button-secondary button-large" onClick={onLocal}>
            <Upload size={19} /> Abrir Excel local
          </button>
        </div>
        <div className="trust-row">
          <span><CheckCircle2 size={16} /> Acceso obligatorio con cuenta Provexpress</span>
          <span><Cloud size={16} /> Tablero en tiempo real y SharePoint</span>
        </div>
      </section>
      <aside className="welcome-visual" aria-label="Resumen del portal">
        <div className="visual-orb visual-orb-one" />
        <div className="visual-orb visual-orb-two" />
        <div className="preview-window">
          <div className="preview-toolbar"><i /><i /><i /><span>Remisiones · Provexpress</span></div>
          <div className="preview-content">
            <div className="preview-label">PENDIENTE TOTAL</div>
            <div className="preview-amount">$ 3.600 MM</div>
            <div className="preview-change">Seguimiento diario consolidado</div>
            <div className="preview-chart">
              {[34, 46, 39, 58, 51, 68, 62, 79, 72, 88, 82, 94].map((height, index) => (
                <span key={index} style={{ height: `${height}%` }} />
              ))}
            </div>
            <div className="preview-cards">
              <div><span>Remisiones</span><strong>674</strong></div>
              <div><span>&gt;30 días</span><strong>105</strong></div>
              <div><span>Equipos</span><strong>4</strong></div>
            </div>
          </div>
        </div>
      </aside>
    </main>
  );
}

function LoadingScreen({ message }: { message: string }) {
  return (
    <main className="loading-screen" aria-live="polite">
      <div className="loading-card">
        <img src="/Logo.webp" alt="Provexpress" />
        <div className="loading-icon"><LoaderCircle size={26} /></div>
        <h2>Preparando tu vista</h2>
        <p>{message}</p>
        <div className="loading-track"><span /></div>
      </div>
    </main>
  );
}

function Dashboard({
  data,
  user,
  source,
  metadata,
  onRefresh,
  onLogout,
  onUpdateWorkbook,
}: {
  data: ParsedWorkbook;
  user: UserProfile | null;
  source: DataSource;
  metadata: FileMetadata | null;
  onRefresh: () => void;
  onLogout: () => void;
  onUpdateWorkbook?: (newWorkbook: ParsedWorkbook) => void;
}) {
  const EVOLUCION_CUTOFF = '2026-09-03';
  const latestCutoff = data.cutoffs.at(-1) || '';
  // Gestión only uses cutoffs AFTER the base date
  const gestionCutoffs = data.cutoffs.filter((c) => c > EVOLUCION_CUTOFF);
  const [view, setView] = useState<View>(() => (gestionCutoffs.length > 0 ? 'gestion' : 'evolucion'));
  const [detailTab, setDetailTab] = useState<'open' | 'withdrawn' | 'new'>('open');
  const [cutoff, setCutoff] = useState(latestCutoff);
  const [director, setDirector] = useState('Todos');
  const [employee, setEmployee] = useState('Todos');
  const [statusFilter, setStatusFilter] = useState('Todos');
  const [ageFilter, setAgeFilter] = useState('Todos');
  const [amountFilter, setAmountFilter] = useState('Todos');
  const [sortBy, setSortBy] = useState<'total-desc' | 'total-asc' | 'age-desc' | 'age-asc'>('total-desc');
  const [query, setQuery] = useState('');
  const [page, setPage] = useState(1);
  const [evolucionRightTab, setEvolucionRightTab] = useState<'remisiones' | 'pie'>('pie');
  const [gestionRightTab, setGestionRightTab] = useState<'remisiones' | 'pie'>('pie');
  const [isEmailModalOpen, setIsEmailModalOpen] = useState(false);
  const refreshRef = useRef(onRefresh);

  // Estado y sincronización para el Monitor en Vivo (API)
  const [liveRecords, setLiveRecords] = useState<Remision[]>([]);
  const [liveEntrantes, setLiveEntrantes] = useState<Remision[]>([]);
  const [liveSalientes, setLiveSalientes] = useState<Remision[]>([]);
  const [liveSaldoAnterior, setLiveSaldoAnterior] = useState<number>(0);
  const [liveSaldoAnteriorCount, setLiveSaldoAnteriorCount] = useState<number>(0);
  const [liveCorteAnteriorFecha, setLiveCorteAnteriorFecha] = useState<string>('');
  const [liveLastSync, setLiveLastSync] = useState<string>('');
  const [liveIsSyncing, setLiveIsSyncing] = useState<boolean>(false);
  const [liveProductsMap, setLiveProductsMap] = useState<Map<number, LiveProduct[]>>(new Map());

  const handleSyncLiveApi = async () => {
    try {
      setLiveIsSyncing(true);
      const res = await syncLiveRemisiones();
      setLiveRecords(res.records);
      setLiveEntrantes(res.entrantes);
      setLiveSalientes(res.salientes);
      setLiveSaldoAnterior(res.saldoAnterior);
      setLiveSaldoAnteriorCount(res.saldoAnteriorCount || 0);
      setLiveCorteAnteriorFecha(res.corteAnteriorFecha || '2026-09-25');
      setLiveLastSync(`${res.cutoff} ${res.cutoffTime}`);
      if (res.productsMap) {
        setLiveProductsMap(res.productsMap);
      }

      // Actualizar automáticamente los demás tableros (Gestión, Evolución, Detalle y correos)
      if (onUpdateWorkbook) {
        const nextCutoffs = Array.from(new Set([...data.cutoffs, res.cutoff])).sort();
        const otherRecords = data.records.filter((r) => r.cutoff !== res.cutoff);
        const updatedWorkbook: ParsedWorkbook = {
          ...data,
          cutoffs: nextCutoffs,
          records: [...otherRecords, ...res.records],
          cutoffDateTime: new Date().toISOString(),
          cutoffTimeDisplay: res.cutoffTime,
        };
        onUpdateWorkbook(updatedWorkbook);
        setCutoff(res.cutoff);
      }
    } catch (err: any) {
      console.error('Error sincronizando API:', err);
      alert(`Error al sincronizar con la API del ERP: ${err.message || err}`);
    } finally {
      setLiveIsSyncing(false);
    }
  };

  useEffect(() => {
    if (view === 'live' && !liveIsSyncing) {
      handleSyncLiveApi();
    }
  }, [view]);

  const prevLatestCutoffRef = useRef(latestCutoff);
  useEffect(() => {
    if (data.cutoffs.length) {
      if (!cutoff || !data.cutoffs.includes(cutoff) || (latestCutoff && latestCutoff !== prevLatestCutoffRef.current)) {
        setCutoff(latestCutoff);
      }
      prevLatestCutoffRef.current = latestCutoff;
    }
  }, [data.cutoffs, cutoff, latestCutoff]);

  const matchesAgeFilter = (age: number, ageRange: string, filter: string): boolean => {
    if (filter === 'Todos') return true;
    if (filter === '>30 días' || filter === 'Crítico (>30 días)' || filter === 'Crítico' || filter === 'Vencidas (>30 días)') return age > 30;
    if (filter === 'Gestión comercial (16-30 días)' || filter === 'Gestión comercial' || filter === 'Por vencer (16-30 días)' || filter === '16-30 días') return age > 15 && age <= 30;
    if (filter === 'Al día (0-15 días)' || filter === 'Al día' || filter === '0-15 días') return age <= 15;
    if (filter === 'Crítico (>60 días)' || filter === 'Críticas (>60 días)' || filter === '>60 días') return age > 60;
    if (filter === 'Crítico (31-60 días)' || filter === 'Vencida (31-60 días)' || filter === '31-60 días') return age > 30 && age <= 60;
    return ageRange === filter;
  };

  const matchesAmountFilter = (amountStatus: string, filter: string): boolean => {
    if (filter === 'Todos') return true;
    if (filter === 'Alto valor (> $5M)') return amountStatus === 'Alto valor (> $5M)';
    if (filter === 'Cuantía media ($1M - $5M)' || filter === 'Valor medio ($1M - $5M)') {
      return amountStatus === 'Cuantía media ($1M - $5M)' || amountStatus === 'Valor medio ($1M - $5M)';
    }
    if (filter === 'Menor cuantía (< $1M)' || filter === 'Menor valor (< $1M)') {
      return amountStatus === 'Menor cuantía (< $1M)' || amountStatus === 'Menor valor (< $1M)';
    }
    return amountStatus === filter;
  };

  // ── Control de acceso y visibilidad por roles (RBAC) ──────────────────────
  const [simulatedEmail, setSimulatedEmail] = useState<string | null>(null);

  const rawDirectors = useMemo(
    () => [...new Set(data.records.map((record) => record.director))].sort((a, b) => a.localeCompare(b, 'es')),
    [data.records],
  );
  const rawEmployees = useMemo(
    () => [...new Set(data.records.map((record) => record.employee))].sort((a, b) => a.localeCompare(b, 'es')),
    [data.records],
  );

  const realAccess = useMemo(
    () => resolveUserAccess(user?.email, rawDirectors, rawEmployees),
    [user?.email, rawDirectors, rawEmployees],
  );

  const activeEmail = simulatedEmail !== null ? simulatedEmail : user?.email || null;
  const userAccess = useMemo(
    () => resolveUserAccess(activeEmail, rawDirectors, rawEmployees),
    [activeEmail, rawDirectors, rawEmployees],
  );

  const isRealAdmin = source === 'local' || (Boolean(user?.email) && realAccess.role === 'admin');

  // Permiso exclusivo para el módulo de notificaciones comerciales por correo.
  // Restringido estrictamente a: especialista.preventa@provexpress.com.co y c.estrategica@provexpress.com.co.
  const canNotify = useMemo(() => {
    if (user?.email) {
      if (!canSendNotifications(user.email)) return false;
      if (simulatedEmail !== null && !canSendNotifications(simulatedEmail)) return false;
      return true;
    }
    if (source === 'local') {
      if (simulatedEmail !== null) return canSendNotifications(simulatedEmail);
      return true;
    }
    return false;
  }, [user?.email, simulatedEmail, source]);

  // Sincronización automática de filtros al cambiar de rol o simulación
  const prevSimulatedEmailRef = useRef<string | null | undefined>(undefined);
  useEffect(() => {
    if (prevSimulatedEmailRef.current !== simulatedEmail) {
      if (userAccess.role === 'director' && userAccess.lockedDirector) {
        setDirector(userAccess.lockedDirector);
        setEmployee('Todos');
      } else if (userAccess.role === 'executive') {
        if (userAccess.lockedDirector) setDirector(userAccess.lockedDirector);
        if (userAccess.lockedEmployee) setEmployee(userAccess.lockedEmployee);
      } else if (userAccess.role === 'admin') {
        setDirector('Todos');
        setEmployee('Todos');
      }
      prevSimulatedEmailRef.current = simulatedEmail;
    }
  }, [simulatedEmail, userAccess]);

  // Mantener filtros bloqueados según el rol activo
  useEffect(() => {
    if (userAccess.role === 'director' && userAccess.lockedDirector && director !== userAccess.lockedDirector) {
      setDirector(userAccess.lockedDirector);
    }
    if (userAccess.role === 'executive') {
      if (userAccess.lockedDirector && director !== userAccess.lockedDirector) {
        setDirector(userAccess.lockedDirector);
      }
      if (userAccess.lockedEmployee && employee !== userAccess.lockedEmployee) {
        setEmployee(userAccess.lockedEmployee);
      }
    }
  }, [userAccess, director, employee]);

  const availableDirectors = useMemo(() => {
    if (userAccess.lockedDirector) {
      return [userAccess.lockedDirector];
    }
    return ['Todos', ...rawDirectors];
  }, [userAccess.lockedDirector, rawDirectors]);

  const availableEmployees = useMemo(() => {
    if (userAccess.lockedEmployee) {
      return [userAccess.lockedEmployee];
    }
    if (userAccess.role === 'director') {
      return ['Todos', ...userAccess.allowedEmployees];
    }
    const scoped = director === 'Todos' ? data.records : data.records.filter((record) => record.director === director);
    return ['Todos', ...[...new Set(scoped.map((record) => record.employee))].sort((a, b) => a.localeCompare(b, 'es'))];
  }, [userAccess, director, data.records]);

  const handleDirectorChange = (nextDirector: string) => {
    if (userAccess.lockedDirector) return;
    setDirector(nextDirector);
  };

  const handleEmployeeChange = (nextEmployee: string) => {
    if (userAccess.lockedEmployee) return;
    if (userAccess.role === 'director' && nextEmployee !== 'Todos' && !userAccess.allowedEmployees.includes(nextEmployee)) {
      return;
    }
    setEmployee(nextEmployee);
    if (nextEmployee !== 'Todos') {
      setEvolucionRightTab('remisiones');
      setGestionRightTab('remisiones');
    } else {
      setEvolucionRightTab('pie');
      setGestionRightTab('pie');
    }
  };

  const resetAllFilters = () => {
    setDirector(userAccess.lockedDirector || 'Todos');
    setEmployee(userAccess.lockedEmployee || 'Todos');
    setStatusFilter('Todos');
    setAgeFilter('Todos');
    setAmountFilter('Todos');
    setQuery('');
    setEvolucionRightTab('pie');
    setGestionRightTab('pie');
  };

  const hasDirectorFilter = !userAccess.lockedDirector && director !== 'Todos';
  const hasEmployeeFilter = !userAccess.lockedEmployee && employee !== 'Todos';

  const activeFiltersCount =
    (hasDirectorFilter ? 1 : 0) +
    (hasEmployeeFilter ? 1 : 0) +
    (statusFilter !== 'Todos' ? 1 : 0) +
    (ageFilter !== 'Todos' ? 1 : 0) +
    (amountFilter !== 'Todos' ? 1 : 0) +
    (query ? 1 : 0);

  const hasActiveFilters = activeFiltersCount > 0;

  const directors = rawDirectors;
  const employees = availableEmployees;

  const baseCutoffRecords = useMemo(
    () => data.records.filter((record) => record.cutoff === cutoff),
    [data.records, cutoff],
  );

  const currentRecords = useMemo(() => {
    return baseCutoffRecords.filter((record) => {
      if (director !== 'Todos' && record.director !== director) return false;
      if (employee !== 'Todos' && record.employee !== employee) return false;
      if (statusFilter !== 'Todos' && record.alert !== statusFilter) return false;
      if (!matchesAmountFilter(record.amountStatus, amountFilter)) return false;
      if (!matchesAgeFilter(record.age, record.ageRange, ageFilter)) return false;
      return true;
    });
  }, [baseCutoffRecords, director, employee, statusFilter, amountFilter, ageFilter]);

  const currentSummary = useMemo(() => summarize(currentRecords), [currentRecords]);
  const previousCutoff = data.cutoffs.filter((date) => date < cutoff).at(-1) || '';
  const previousSummary = useMemo(
    () => summarize(data.records.filter((record) =>
      record.cutoff === previousCutoff &&
      (director === 'Todos' || record.director === director) &&
      (employee === 'Todos' || record.employee === employee) &&
      (statusFilter === 'Todos' || record.alert === statusFilter) &&
      matchesAmountFilter(record.amountStatus, amountFilter) &&
      matchesAgeFilter(record.age, record.ageRange, ageFilter)
    )),
    [data.records, previousCutoff, director, employee, statusFilter, amountFilter, ageFilter],
  );

  const initialCutoffDate = useMemo(() => {
    return data.cutoffs.find((c) => c === '2026-09-03') || data.cutoffs[0];
  }, [data.cutoffs]);

  const periodRecords = useMemo(
    () => data.records.filter((record) =>
      (director === 'Todos' || record.director === director) &&
      (employee === 'Todos' || record.employee === employee)),
    [data.records, director, employee],
  );
  const daily = useMemo(() => buildDailySeries(periodRecords, [], initialCutoffDate), [periodRecords, initialCutoffDate]);
  const currentDailyPoint = useMemo(
    () => daily.find((d) => d.cutoff === cutoff) || daily.at(-1),
    [daily, cutoff],
  );

  // ── Filtro de Periodos (Mes & Semana) para Trazabilidad y Desmonte ──
  const periodStructure = useMemo(
    () => extractPeriodStructure(data.cutoffs),
    [data.cutoffs],
  );

  const [managementPeriodFilter, setManagementPeriodFilter] = useState<PeriodFilterState>({
    mode: 'current-week',
    monthKey: 'all',
    weekKey: 'all',
  });

  const filteredDaily = useMemo(() => {
    const matchingCutoffs = new Set(
      filterCutoffsByPeriod(data.cutoffs, managementPeriodFilter, periodStructure),
    );
    const matched = daily.filter((d) => matchingCutoffs.has(d.cutoff));
    return matched.length > 0 ? matched : daily;
  }, [daily, data.cutoffs, managementPeriodFilter, periodStructure]);

  const managementTimelineTotals = useMemo(() => {
    const targetDaily = filteredDaily.length > 0 ? filteredDaily : daily;
    const operationalDays = targetDaily.filter((d) => d.cutoff !== EVOLUCION_CUTOFF);
    const totalMoneyEntered = operationalDays.reduce((sum, d) => sum + (d.newValue || 0), 0);
    const totalDocsEntered = operationalDays.reduce((sum, d) => sum + (d.newCount || 0), 0);
    const totalMoneyExited = operationalDays.reduce((sum, d) => sum + (d.withdrawn || 0), 0);
    const totalDocsExited = operationalDays.reduce((sum, d) => sum + (d.withdrawnCount || 0), 0);
    const totalInitialExited = operationalDays.reduce((sum, d) => sum + (d.withdrawnInitialCount || 0), 0);
    const totalNewExited = operationalDays.reduce((sum, d) => sum + (d.withdrawnNewCount || 0), 0);
    const netPeriodDelta = totalMoneyEntered - totalMoneyExited;
    return {
      totalMoneyEntered,
      totalDocsEntered,
      totalMoneyExited,
      totalDocsExited,
      totalInitialExited,
      totalNewExited,
      netPeriodDelta,
      isNetPeriodDown: netPeriodDelta < 0,
    };
  }, [filteredDaily, daily, EVOLUCION_CUTOFF]);

  const initialCohortSeries = useMemo(
    () => buildInitialCohortSeries(periodRecords, initialCutoffDate),
    [periodRecords, initialCutoffDate],
  );

  const allInitialCohortWithdrawnDetails = useMemo(
    () => getInitialCohortWithdrawnRecords(data.records, initialCutoffDate),
    [data.records, initialCutoffDate],
  );

  const filteredWithdrawnDetails = useMemo(() => {
    return allInitialCohortWithdrawnDetails.filter((r) => {
      if (director !== 'Todos' && r.director !== director) return false;
      if (employee !== 'Todos' && r.employee !== employee) return false;
      if (statusFilter !== 'Todos' && r.alert !== statusFilter) return false;
      if (!matchesAmountFilter(r.amountStatus, amountFilter)) return false;
      return true;
    });
  }, [allInitialCohortWithdrawnDetails, director, employee, statusFilter, amountFilter]);

  // ── Evolución: seguimiento dinámico a la base inicial entregada (03/09/2026) ──
  const initialCohortKeys = useMemo(() => {
    const baseRecs = data.records.filter((r) => r.cutoff === EVOLUCION_CUTOFF);
    return new Set(baseRecs.map((r) => r.stableKey));
  }, [data.records, EVOLUCION_CUTOFF]);

  const evolucionCutoffRecords = useMemo(() => {
    // Registros en la fecha evaluada que pertenecen a la entrega inicial del 03/09/2026
    const atCutoff = data.records.filter((r) => r.cutoff === cutoff && initialCohortKeys.has(r.stableKey));
    if (atCutoff.length > 0) return atCutoff;
    // Respaldo a la base inicial si la fecha actual no tiene registros de la cohorte
    return data.records.filter((r) => r.cutoff === EVOLUCION_CUTOFF);
  }, [data.records, cutoff, initialCohortKeys, EVOLUCION_CUTOFF]);

  const evolucionRecords = useMemo(
    () => evolucionCutoffRecords.filter((r) =>
      (director === 'Todos' || r.director === director) &&
      (employee === 'Todos' || r.employee === employee) &&
      (statusFilter === 'Todos' || r.alert === statusFilter) &&
      matchesAmountFilter(r.amountStatus, amountFilter) &&
      matchesAgeFilter(r.age, r.ageRange, ageFilter)),
    [evolucionCutoffRecords, director, employee, statusFilter, amountFilter, ageFilter],
  );
  const evolucionSummary = useMemo(() => summarize(evolucionRecords), [evolucionRecords]);
  const evolucionAgeBreakdownRecords = useMemo(
    () => evolucionCutoffRecords.filter((r) =>
      (director === 'Todos' || r.director === director) &&
      (employee === 'Todos' || r.employee === employee) &&
      (statusFilter === 'Todos' || r.alert === statusFilter) &&
      matchesAmountFilter(r.amountStatus, amountFilter)),
    [evolucionCutoffRecords, director, employee, statusFilter, amountFilter],
  );
  const evolucionAgeBreakdown = useMemo(() => buildAgeBreakdown(evolucionAgeBreakdownRecords), [evolucionAgeBreakdownRecords]);
  const evolucionAgeTotal = useMemo(
    () => evolucionAgeBreakdownRecords.reduce((sum, r) => sum + r.total, 0),
    [evolucionAgeBreakdownRecords],
  );
  const sortedEvolucionRecords = useMemo(
    () => [...evolucionRecords].sort((a, b) => b.total - a.total),
    [evolucionRecords],
  );
  const evolucionTop10 = useMemo(
    () => sortedEvolucionRecords.slice(0, 10),
    [sortedEvolucionRecords],
  );
  const evolucionSellerData = useMemo(
    () => aggregateBy(
      evolucionCutoffRecords.filter((r) =>
        (director === 'Todos' || r.director === director) &&
        (statusFilter === 'Todos' || r.alert === statusFilter) &&
        matchesAmountFilter(r.amountStatus, amountFilter) &&
        matchesAgeFilter(r.age, r.ageRange, ageFilter)),
      (r) => r.employee,
    ).slice(0, 12),
    [evolucionCutoffRecords, director, statusFilter, amountFilter, ageFilter],
  );
  const evolucionDirectorData = useMemo(
    () => aggregateBy(
      evolucionCutoffRecords.filter((r) =>
        (userAccess.lockedDirector ? r.director === userAccess.lockedDirector : (director === 'Todos' || r.director === director)) &&
        (userAccess.lockedEmployee ? r.employee === userAccess.lockedEmployee : (employee === 'Todos' || r.employee === employee)) &&
        (statusFilter === 'Todos' || r.alert === statusFilter) &&
        matchesAmountFilter(r.amountStatus, amountFilter) &&
        matchesAgeFilter(r.age, r.ageRange, ageFilter)),
      (r) => r.director,
    ),
    [evolucionCutoffRecords, userAccess.lockedDirector, userAccess.lockedEmployee, director, employee, statusFilter, amountFilter, ageFilter],
  );

  const initialCohortRecords = useMemo(
    () => data.records.filter((r) => r.cutoff === EVOLUCION_CUTOFF),
    [data.records, EVOLUCION_CUTOFF],
  );

  // Remisiones de la base 03/09 que ya salieron/cerraron al corte evaluado (todos los comerciales)
  const evolucionWithdrawnAllSellers = useMemo(() => {
    if (cutoff === EVOLUCION_CUTOFF) return [];
    const openKeysAtCutoff = new Set(
      data.records.filter((r) => r.cutoff === cutoff).map((r) => r.stableKey),
    );
    return initialCohortRecords.filter((record) => {
      if (openKeysAtCutoff.has(record.stableKey)) return false;
      if (director !== 'Todos' && record.director !== director) return false;
      if (employee !== 'Todos' && record.employee !== employee) return false;
      if (statusFilter !== 'Todos' && record.alert !== statusFilter) return false;
      if (!matchesAmountFilter(record.amountStatus, amountFilter)) return false;
      if (!matchesAgeFilter(record.age, record.ageRange, ageFilter)) return false;
      return true;
    });
  }, [cutoff, initialCohortRecords, data.records, director, employee, statusFilter, amountFilter, ageFilter]);

  const evolucionClosedBySeller = useMemo(() => {
    const map = new Map<string, { name: string; director: string; total: number; count: number }>();
    for (const r of evolucionWithdrawnAllSellers) {
      const cur = map.get(r.employee) || { name: r.employee, director: r.director, total: 0, count: 0 };
      cur.total += r.total;
      cur.count += 1;
      map.set(r.employee, cur);
    }
    return [...map.values()].sort((a, b) => b.total - a.total);
  }, [evolucionWithdrawnAllSellers]);

  // Remisiones de la base 03/09 que siguen abiertas (todos los comerciales)
  const evolucionOpenAllSellers = useMemo(() => {
    return evolucionCutoffRecords.filter((r) =>
      (director === 'Todos' || r.director === director) &&
      (employee === 'Todos' || r.employee === employee) &&
      (statusFilter === 'Todos' || r.alert === statusFilter) &&
      matchesAmountFilter(r.amountStatus, amountFilter) &&
      matchesAgeFilter(r.age, r.ageRange, ageFilter),
    );
  }, [evolucionCutoffRecords, director, employee, statusFilter, amountFilter, ageFilter]);

  const evolucionOpenBySeller = useMemo(() => {
    const map = new Map<string, { name: string; director: string; total: number; count: number }>();
    for (const r of evolucionOpenAllSellers) {
      const cur = map.get(r.employee) || { name: r.employee, director: r.director, total: 0, count: 0 };
      cur.total += r.total;
      cur.count += 1;
      map.set(r.employee, cur);
    }
    return [...map.values()].sort((a, b) => b.total - a.total);
  }, [evolucionOpenAllSellers]);

  const previousCutoffRecords = useMemo(
    () => data.records.filter((record) => record.cutoff === previousCutoff),
    [data.records, previousCutoff],
  );
  const currentKeysSet = useMemo(
    () => new Set(baseCutoffRecords.map((record) => record.stableKey)),
    [baseCutoffRecords],
  );
  const previousKeysSet = useMemo(
    () => new Set(previousCutoffRecords.map((record) => record.stableKey)),
    [previousCutoffRecords],
  );

  const withdrawnRecords = useMemo(() => {
    if (!previousCutoff) return [];
    return previousCutoffRecords.filter((record) => {
      if (currentKeysSet.has(record.stableKey)) return false;
      if (director !== 'Todos' && record.director !== director) return false;
      if (employee !== 'Todos' && record.employee !== employee) return false;
      if (statusFilter !== 'Todos' && record.alert !== statusFilter) return false;
      if (!matchesAmountFilter(record.amountStatus, amountFilter)) return false;
      if (!matchesAgeFilter(record.age, record.ageRange, ageFilter)) return false;
      return true;
    });
  }, [previousCutoff, previousCutoffRecords, currentKeysSet, director, employee, statusFilter, amountFilter, ageFilter]);

  const newRecords = useMemo(() => {
    if (!previousCutoff) return [];
    return currentRecords.filter((record) => !previousKeysSet.has(record.stableKey));
  }, [currentRecords, previousCutoff, previousKeysSet]);

  const managementWithdrawn = useMemo(() => {
    if (!previousCutoff) return [];
    return previousCutoffRecords.filter((record) => {
      if (currentKeysSet.has(record.stableKey)) return false;
      if (director !== 'Todos' && record.director !== director) return false;
      if (employee !== 'Todos' && record.employee !== employee) return false;
      if (statusFilter !== 'Todos' && record.alert !== statusFilter) return false;
      if (!matchesAmountFilter(record.amountStatus, amountFilter)) return false;
      if (!matchesAgeFilter(record.age, record.ageRange, ageFilter)) return false;
      return true;
    });
  }, [previousCutoff, previousCutoffRecords, currentKeysSet, director, employee, statusFilter, amountFilter, ageFilter]);

  const managementNew = useMemo(() => {
    if (!previousCutoff) return [];
    return baseCutoffRecords.filter((record) => {
      if (previousKeysSet.has(record.stableKey)) return false;
      if (director !== 'Todos' && record.director !== director) return false;
      if (employee !== 'Todos' && record.employee !== employee) return false;
      if (statusFilter !== 'Todos' && record.alert !== statusFilter) return false;
      if (!matchesAmountFilter(record.amountStatus, amountFilter)) return false;
      if (!matchesAgeFilter(record.age, record.ageRange, ageFilter)) return false;
      return true;
    });
  }, [baseCutoffRecords, previousCutoff, previousKeysSet, director, employee, statusFilter, amountFilter, ageFilter]);

  const withdrawnFromInitialCohort = useMemo(() => {
    return managementWithdrawn.filter((r) => initialCohortKeys.has(r.stableKey));
  }, [managementWithdrawn, initialCohortKeys]);
  const withdrawnFromInitialCohortTotal = useMemo(() => {
    return withdrawnFromInitialCohort.reduce((sum, r) => sum + r.total, 0);
  }, [withdrawnFromInitialCohort]);

  const closedBySeller = useMemo(() => {
    const map = new Map<string, { name: string; director: string; total: number; count: number }>();
    for (const r of managementWithdrawn) {
      const cur = map.get(r.employee) || { name: r.employee, director: r.director, total: 0, count: 0 };
      cur.total += r.total;
      cur.count += 1;
      map.set(r.employee, cur);
    }
    return [...map.values()].sort((a, b) => b.total - a.total);
  }, [managementWithdrawn]);

  const newBySeller = useMemo(() => {
    const map = new Map<string, { name: string; director: string; total: number; count: number }>();
    for (const r of managementNew) {
      const cur = map.get(r.employee) || { name: r.employee, director: r.director, total: 0, count: 0 };
      cur.total += r.total;
      cur.count += 1;
      map.set(r.employee, cur);
    }
    return [...map.values()].sort((a, b) => b.total - a.total);
  }, [managementNew]);

  const totalClosed = useMemo(() => managementWithdrawn.reduce((sum, r) => sum + r.total, 0), [managementWithdrawn]);
  const totalNew = useMemo(() => managementNew.reduce((sum, r) => sum + r.total, 0), [managementNew]);
  const closedMerchandise = useMemo(() => managementWithdrawn.reduce((sum, r) => sum + r.merchandise, 0), [managementWithdrawn]);
  const closedTax = useMemo(() => managementWithdrawn.reduce((sum, r) => sum + r.tax, 0), [managementWithdrawn]);
  const newMerchandise = useMemo(() => managementNew.reduce((sum, r) => sum + r.merchandise, 0), [managementNew]);
  const newTax = useMemo(() => managementNew.reduce((sum, r) => sum + r.tax, 0), [managementNew]);
  const netDifference = useMemo(() => totalNew - totalClosed, [totalNew, totalClosed]);
  const netCount = useMemo(() => managementNew.length - managementWithdrawn.length, [managementNew.length, managementWithdrawn.length]);

  const ageBreakdownRecords = useMemo(
    () => baseCutoffRecords.filter((r) =>
      (director === 'Todos' || r.director === director) &&
      (employee === 'Todos' || r.employee === employee) &&
      (statusFilter === 'Todos' || r.alert === statusFilter) &&
      matchesAmountFilter(r.amountStatus, amountFilter)),
    [baseCutoffRecords, director, employee, statusFilter, amountFilter],
  );
  const ageBreakdown = useMemo(() => buildAgeBreakdown(ageBreakdownRecords), [ageBreakdownRecords]);
  const ageTotalPending = useMemo(
    () => ageBreakdownRecords.reduce((sum, r) => sum + r.total, 0),
    [ageBreakdownRecords],
  );

  const directorFilterRecords = useMemo(
    () => baseCutoffRecords.filter((r) =>
      (userAccess.lockedDirector ? r.director === userAccess.lockedDirector : (director === 'Todos' || r.director === director)) &&
      (userAccess.lockedEmployee ? r.employee === userAccess.lockedEmployee : (employee === 'Todos' || r.employee === employee)) &&
      (statusFilter === 'Todos' || r.alert === statusFilter) &&
      matchesAmountFilter(r.amountStatus, amountFilter) &&
      matchesAgeFilter(r.age, r.ageRange, ageFilter)),
    [baseCutoffRecords, userAccess.lockedDirector, userAccess.lockedEmployee, director, employee, statusFilter, amountFilter, ageFilter],
  );
  const directorData = useMemo(() => aggregateBy(directorFilterRecords, (record) => record.director), [directorFilterRecords]);

  const sellerFilterRecords = useMemo(
    () => baseCutoffRecords.filter((r) =>
      (director === 'Todos' || r.director === director) &&
      (statusFilter === 'Todos' || r.alert === statusFilter) &&
      matchesAmountFilter(r.amountStatus, amountFilter) &&
      matchesAgeFilter(r.age, r.ageRange, ageFilter)),
    [baseCutoffRecords, director, statusFilter, amountFilter, ageFilter],
  );
  const sellerData = useMemo(() => aggregateBy(sellerFilterRecords, (record) => record.employee).slice(0, 12), [sellerFilterRecords]);

  const sortedCurrentRecords = useMemo(
    () => [...currentRecords].sort((a, b) => b.total - a.total),
    [currentRecords],
  );
  const top10Remisiones = useMemo(() => {
    return sortedCurrentRecords.slice(0, 10);
  }, [sortedCurrentRecords]);

  const targetRecords = useMemo(() => {
    if (detailTab === 'withdrawn') return withdrawnRecords;
    if (detailTab === 'new') return newRecords;
    return view === 'evolucion' ? evolucionRecords : currentRecords;
  }, [detailTab, withdrawnRecords, newRecords, view, evolucionRecords, currentRecords]);
  const detailRecords = useMemo(() => {
    const normalizedQuery = normalizeText(query);
    return targetRecords
      .filter((record) => !normalizedQuery || normalizeText([
        record.company,
        record.nit,
        record.employee,
        record.director,
        record.document,
        record.order,
      ].join(' ')).includes(normalizedQuery))
      .sort((a, b) => {
        if (sortBy === 'total-desc') return b.total - a.total || b.age - a.age;
        if (sortBy === 'total-asc') return a.total - b.total || b.age - a.age;
        if (sortBy === 'age-desc') return b.age - a.age || b.total - a.total;
        if (sortBy === 'age-asc') return a.age - b.age || b.total - a.total;
        return b.age - a.age;
      });
  }, [targetRecords, sortBy, query]);

  const pageSize = 20;
  const pageCount = Math.max(1, Math.ceil(detailRecords.length / pageSize));
  const visibleRows = detailRecords.slice((page - 1) * pageSize, page * pageSize);

  useEffect(() => setPage(1), [query, statusFilter, amountFilter, ageFilter, sortBy, cutoff, director, employee]);
  useEffect(() => { refreshRef.current = onRefresh; }, [onRefresh]);
  useEffect(() => {
    if (source !== 'sharepoint' && source !== 'supabase') return undefined;
    const interval = window.setInterval(() => refreshRef.current(), 10 * 60 * 1000);
    return () => window.clearInterval(interval);
  }, [source]);
  useEffect(() => {
    if (!userAccess.lockedEmployee && employee !== 'Todos' && !employees.includes(employee)) {
      setEmployee('Todos');
    }
  }, [director, employee, employees, userAccess.lockedEmployee]);

  useEffect(() => {
    if (!currentRecords.length) return;
    try {
      const raw = localStorage.getItem('provexpress_remisiones_history');
      const existing = raw ? JSON.parse(raw) : {};
      const point = daily.find((d) => d.cutoff === cutoff) || {
        cutoff,
        pending: currentSummary.pending,
        remissions: currentSummary.remissions,
        clients: currentSummary.clients,
        newValue: currentSummary.pending,
        newCount: currentSummary.remissions,
        previousBalance: 0,
        withdrawn: 0,
        withdrawnCount: 0,
        netManagement: 0,
        grossReduction: 0,
        overdueValue: currentSummary.overdueValue,
        overdueCount: currentSummary.overdueCount,
      };
      existing[cutoff] = point;
      localStorage.setItem('provexpress_remisiones_history', JSON.stringify(existing));
    } catch {
      // safe fallback
    }
  }, [cutoff, currentSummary, daily, currentRecords.length]);

  const exportCsv = () => {
    const headers = [
      'Fecha',
      'Hora',
      'Director',
      'Comercial',
      'NIT',
      'Empresa',
      'Remisión',
      'Pedido',
      'Emisión',
      'Días',
      'Estado_Días',
      'Mercancía',
      'IVA',
      'Total',
      'Estado_Monto',
      'Estado',
    ];
    const rows = detailRecords.map((record) => [
      record.cutoff,
      record.cutoffTime || '',
      record.director,
      record.employee,
      record.nit,
      record.company,
      record.document,
      record.order,
      record.issuedAt,
      record.age,
      record.daysStatus,
      record.merchandise,
      record.tax,
      record.total,
      record.amountStatus,
      record.alert,
    ]);
    const csv = [headers, ...rows].map((row) => row.map((cell) => `"${String(cell).replace(/"/g, '""')}"`).join(';')).join('\r\n');
    const url = URL.createObjectURL(new Blob([`\uFEFF${csv}`], { type: 'text/csv;charset=utf-8' }));
    const anchor = document.createElement('a');
    anchor.href = url;
    anchor.download = `remisiones-${cutoff}.csv`;
    anchor.click();
    URL.revokeObjectURL(url);
  };

  const [isExportingWithdrawn, setIsExportingWithdrawn] = useState(false);
  const [isExportingOpen, setIsExportingOpen] = useState(false);

  const handleDownloadOpenExcel = async () => {
    if (!sortedEvolucionRecords.length) return;
    try {
      setIsExportingOpen(true);
      const cleanDir = director !== 'Todos' ? `-${normalizeText(director).replace(/\s+/g, '_')}` : '';
      const cleanEmp = employee !== 'Todos' ? `-${normalizeText(employee).replace(/\s+/g, '_')}` : '';
      const filename = `remisiones-abiertas-criticas-${cutoff}${cleanDir}${cleanEmp}.xlsx`;
      await exportOpenRemisionesToExcel(sortedEvolucionRecords, filename);
    } catch (err) {
      console.error('Error al exportar remisiones abiertas a Excel:', err);
    } finally {
      setIsExportingOpen(false);
    }
  };

  const handleDownloadWithdrawnExcel = async () => {
    if (!filteredWithdrawnDetails.length) return;
    try {
      setIsExportingWithdrawn(true);
      const cleanEmp = employee !== 'Todos' ? `-${normalizeText(employee).replace(/\s+/g, '_')}` : '';
      const filename = `remisiones-salidas-evolucion-${cutoff}${cleanEmp}.xlsx`;
      await exportWithdrawnRemisionesToExcel(filteredWithdrawnDetails, filename);
    } catch (err) {
      console.error('Error al exportar remisiones salidas a Excel:', err);
    } finally {
      setIsExportingWithdrawn(false);
    }
  };

  const handleDownloadDailyWithdrawnExcel = async () => {
    if (!managementWithdrawn.length) return;
    try {
      setIsExportingWithdrawn(true);
      const details: WithdrawnRemisionDetail[] = managementWithdrawn.map((r) => ({
        document: r.document,
        order: r.order,
        employee: r.employee,
        director: r.director,
        group: r.group,
        nit: r.nit,
        company: r.company,
        merchandise: r.merchandise,
        tax: r.tax,
        total: r.total,
        issuedAt: r.issuedAt,
        initialCutoff: EVOLUCION_CUTOFF,
        exitCutoff: cutoff,
        daysToClose: diffDays(cutoff, r.issuedAt),
        daysInDesmonte: diffDays(cutoff, EVOLUCION_CUTOFF),
        initialAge: r.age,
        amountStatus: r.amountStatus,
        daysStatus: r.daysStatus,
        alert: r.alert,
      }));
      const cleanEmp = employee !== 'Todos' ? `-${normalizeText(employee).replace(/\s+/g, '_')}` : '';
      await exportWithdrawnRemisionesToExcel(details, `remisiones-cerradas-gestion-${cutoff}${cleanEmp}.xlsx`);
    } catch (err) {
      console.error('Error al exportar remisiones de gestión a Excel:', err);
    } finally {
      setIsExportingWithdrawn(false);
    }
  };

  const selectedEmployeeDirectoryInfo = useMemo(() => {
    if (employee === 'Todos') return null;
    const norm = normalizeText(employee);
    return (
      CORPORATE_DIRECTORY.find(
        (u) =>
          normalizeText(u.name) === norm ||
          u.aliases?.some((a) => normalizeText(a) === norm),
      ) || null
    );
  }, [employee]);

  const selectedEmployeeStats = useMemo(() => {
    if (employee === 'Todos') return null;
    const activeList = view === 'evolucion' ? evolucionRecords : currentRecords;
    const total = activeList.reduce((sum, r) => sum + r.total, 0);
    const count = activeList.length;
    const directorName =
      activeList[0]?.director ||
      selectedEmployeeDirectoryInfo?.directorName ||
      (director !== 'Todos' ? director : '');
    return {
      total,
      count,
      director: directorName,
    };
  }, [employee, view, evolucionRecords, currentRecords, selectedEmployeeDirectoryInfo, director]);

  const formattedCutoffWithTime = useMemo(() => {
    const dateLabel = formatCutoff(cutoff);
    return data.cutoffTimeDisplay ? `${dateLabel} · ${data.cutoffTimeDisplay}` : dateLabel;
  }, [cutoff, data.cutoffTimeDisplay]);

  const handleSelectView = (nextView: View) => {
    if (nextView === 'gestion') {
      if (cutoff === EVOLUCION_CUTOFF && latestCutoff > EVOLUCION_CUTOFF) {
        setCutoff(latestCutoff);
      }
    }
    setView(nextView);
  };

  return (
    <div className="app-shell">
      <header className="topbar">
        <div className="topbar-inner">
          <div className="app-brand">
            <img src="/Logo.webp" alt="Provexpress" />
            <span className="app-divider" />
            <div><strong>Remisiones</strong><small>Control de pendientes</small></div>
          </div>
          <nav className="segmented-nav" aria-label="Vistas">
            <button
              className={view === 'evolucion' ? 'active' : ''}
              onClick={() => handleSelectView('evolucion')}
              title="Evolución de la base inicial entregada el 03/09/2026 (Base fija, no entra nueva data)"
            >
              <TrendingUp size={16} /> Evolución (Base 03/09)
            </button>
            <button
              className={view === 'gestion' ? 'active' : ''}
              onClick={() => handleSelectView('gestion')}
              title="Gestión operativa día a día desde 04/09/2026 (Ingresos y Salidas)"
            >
              <CalendarRange size={16} />
              <span>Gestión (Desde 04/09)</span>
              {gestionCutoffs.length > 0 && (
                <span className="nav-tab-badge green">
                  {formatCutoff(latestCutoff, { day: '2-digit', month: '2-digit', year: undefined })}
                </span>
              )}
            </button>
            <button
              className={view === 'live' ? 'active' : ''}
              onClick={() => handleSelectView('live')}
              title="Monitor en tiempo real: Entradas y Salidas de remisiones directamente desde el ERP"
            >
              <Zap size={16} />
              <span>En Vivo (API)</span>
              <span className="nav-tab-badge green">LIVE</span>
            </button>
            <button
              className={view === 'detail' ? 'active' : ''}
              onClick={() => handleSelectView('detail')}
              title="Tabla detallada de remisiones"
            >
              <ListChecks size={16} /> Detalle
            </button>
          </nav>
          <div className="topbar-actions">
            {isRealAdmin && (
              <div
                className="role-simulator-wrapper"
                title="Simulador de perfiles: permite auditar la vista exacta de cualquier director o comercial"
              >
                <UsersRound size={14} className="simulator-icon" />
                <select
                  value={simulatedEmail || ''}
                  onChange={(e) => setSimulatedEmail(e.target.value || null)}
                  aria-label="Simular rol de usuario"
                  className="role-simulator-select"
                >
                  <option value="">👑 Acceso Total (Admin / Todos)</option>
                  <optgroup label="👑 Equipo de Gerencia (Acceso Total)">
                    <option value="juannovoa@provexpress.com.co">Juan Novoa — Gerencia General</option>
                    <option value="oscar.perez@provexpress.com.co">Óscar Pérez — Gerencia General</option>
                    <option value="rafael.novoa@provexpress.com.co">Rafael Novoa — Gerencia / Grupo Novoa</option>
                    <option value="c.estrategica@provexpress.com.co">Cuentas Estratégicas — Gerencia</option>
                    <option value="jefe.operaciones@provexpress.com.co">Jefe de Operaciones — Gerencia</option>
                    <option value="asis.facturacion@provexpress.com.co">Asistente de Facturación — Gerencia</option>
                    <option value="especialista.preventa@provexpress.com.co">Especialista Preventa — Gerencia</option>
                    <option value="preventa.software@provexpress.com.co">Preventa Software — Gerencia</option>
                  </optgroup>
                  <optgroup label="👔 Directores Comerciales de Grupo">
                    <option value="angelica.caballero@provexpress.com.co">Angélica Caballero — Grupo Caballero (11)</option>
                    <option value="oscar.beltran@provexpress.com.co">Óscar Beltrán — Grupo Beltrán (10)</option>
                    <option value="miller.romero@provexpress.com.co">Miller Romero — Grupo Romero (8)</option>
                  </optgroup>
                  <optgroup label="💼 Grupo Novoa (9 Comerciales)">
                    {CORPORATE_DIRECTORY.filter((u) => u.group === 1 && u.role === 'executive').map((u) => (
                      <option key={u.email} value={u.email}>{u.name} ({u.category || 'Ejecutivo'})</option>
                    ))}
                  </optgroup>
                  <optgroup label="💼 Grupo Caballero (11 Comerciales)">
                    {CORPORATE_DIRECTORY.filter((u) => u.group === 2 && u.role === 'executive').map((u) => (
                      <option key={u.email} value={u.email}>{u.name} ({u.category || 'Ejecutivo'})</option>
                    ))}
                  </optgroup>
                  <optgroup label="💼 Grupo Beltrán (10 Comerciales)">
                    {CORPORATE_DIRECTORY.filter((u) => u.group === 3 && u.role === 'executive').map((u) => (
                      <option key={u.email} value={u.email}>{u.name} ({u.category || 'Ejecutivo'})</option>
                    ))}
                  </optgroup>
                  <optgroup label="💼 Grupo Romero (8 Comerciales)">
                    {CORPORATE_DIRECTORY.filter((u) => u.group === 4 && u.role === 'executive').map((u) => (
                      <option key={u.email} value={u.email}>{u.name} ({u.category || 'Ejecutivo'})</option>
                    ))}
                  </optgroup>
                </select>
              </div>
            )}
            {canNotify && (
              <button
                type="button"
                className="btn-open-email-modal"
                onClick={() => setIsEmailModalOpen(true)}
                title="Notificar oportunidades de facturación por correo a cada comercial"
              >
                <Mail size={16} />
                <span>Notificar a Comerciales</span>
              </button>
            )}
            <button className="icon-button" onClick={onRefresh} title="Actualizar datos"><RefreshCw size={18} /></button>
            <div className="user-chip">
              <span className="avatar">{initials(userAccess.name || user?.name || 'Local')}</span>
              <div>
                <strong>{userAccess.name?.split(' ')[0] || user?.name?.split(' ')[0] || 'Vista local'}</strong>
                <small>{userAccess.role === 'admin' ? (source === 'supabase' ? 'Supabase Cloud' : source === 'sharepoint' ? 'Microsoft 365' : 'Excel local') : userAccess.label}</small>
              </div>
            </div>
            <button className="icon-button" onClick={onLogout} title="Salir"><LogOut size={18} /></button>
          </div>
        </div>
      </header>

      <main className="dashboard-main">
        {simulatedEmail !== null && (
          <aside className="simulation-banner" aria-label="Modo auditoría activo">
            <div className="simulation-banner-info">
              <Eye size={18} />
              <div>
                <strong>Modo Auditoría Activo: Simulando vista de {userAccess.name}</strong>
                <span>
                  {userAccess.label}
                  {userAccess.monthlyQuota ? ` · Cuota: ${currency.format(userAccess.monthlyQuota)}` : ''}
                  {userAccess.lockedEmployee ? ` · En Excel: "${userAccess.lockedEmployee}"` : ''}
                </span>
              </div>
            </div>
            <button
              type="button"
              className="simulation-banner-exit"
              onClick={() => setSimulatedEmail(null)}
              title="Regresar a la vista de Administrador General"
            >
              <X size={13} /> Volver a Acceso Total
            </button>
          </aside>
        )}

        {gestionCutoffs.length > 0 && latestCutoff > EVOLUCION_CUTOFF && (
          <section className="new-cutoff-notification-banner" aria-label="Notificación de nuevo corte">
            <div className="new-cutoff-banner-left">
              <span className="new-cutoff-pulse" />
              <CalendarRange size={18} />
              <div>
                <strong>Nuevo corte detectado: {formatCutoff(latestCutoff)}</strong>
                <span>
                  {data.records.filter((r) => r.cutoff === latestCutoff).length} remisiones en el portafolio actual
                  {view === 'evolucion' ? ' · Estás en la vista de Evolución de la Base Inicial (03/09)' : ' · Viendo la operación diaria'}
                </span>
              </div>
            </div>
            <div className="new-cutoff-banner-actions">
              {view === 'evolucion' ? (
                <button
                  type="button"
                  className="button button-primary cutoff-cta-btn"
                  onClick={() => { setView('gestion'); setCutoff(latestCutoff); }}
                >
                  <CalendarRange size={14} /> Ver Gestión Operativa ({formatCutoff(latestCutoff)}) →
                </button>
              ) : (
                <button
                  type="button"
                  className="button button-outline-purple cutoff-cta-btn"
                  onClick={() => { setView('evolucion'); setCutoff(latestCutoff); }}
                >
                  <TrendingUp size={14} /> Ver Desmonte en Evolución →
                </button>
              )}
            </div>
          </section>
        )}

        <section className="hero-row">
          <div>
            {userAccess.isRestricted && (
              <div className={`user-access-info-badge ${userAccess.role}`}>
                <ShieldCheck size={14} />
                <span>
                  {userAccess.role === 'director' ? (
                    <>Dirección Comercial: <b>{userAccess.groupName}</b> ({userAccess.allowedEmployees.length} comerciales a cargo)</>
                  ) : (
                    <>Portafolio Comercial: <b>{userAccess.name}</b> · Categoría <b>{userAccess.category || 'Ejecutivo'}</b>{userAccess.monthlyQuota ? ` · Cuota: ${currency.format(userAccess.monthlyQuota)}` : ''}</>
                  )}
                </span>
              </div>
            )}
            {view === 'evolucion' ? (
              <>
                <div className="eyebrow purple"><TrendingUp size={16} /> Base Inicial 03/09/2026</div>
                <h1>Evolución de la Base Inicial</h1>
                <p>
                  Seguimiento exclusivo a las {number.format(evolucionSummary.remissions)} remisiones entregadas el 03/09/2026 ({currency.format(evolucionSummary.pending)}).
                  <span className="hero-time-tag"> · Evaluando: <b>{formatCutoff(cutoff)}</b>{data.cutoffTimeDisplay ? ` (${data.cutoffTimeDisplay})` : ''}</span>
                </p>
              </>
            ) : view === 'gestion' ? (
              <>
                <div className="eyebrow blue"><CalendarRange size={16} /> Operación Diaria</div>
                <h1>Gestión: Seguimiento del Portafolio</h1>
                <p>
                  Control diario desde el 04/09/2026. Entradas nuevas, facturadas y balance de cada jornada.
                  <span className="hero-time-tag"> · Fecha: <b>{formatCutoff(cutoff)}</b>{data.cutoffTimeDisplay ? ` (${data.cutoffTimeDisplay})` : ''}</span>
                </p>
              </>
            ) : view === 'live' ? (
              <>
                <div className="eyebrow green"><Zap size={16} /> Monitor en Tiempo Real</div>
                <h1>En Vivo: Entradas y Salidas ERP</h1>
                <p>
                  Sincronización instantánea con el ERP. Consulta las remisiones que acaban de facturarse y las recién creadas.
                  {liveLastSync && <span className="hero-time-tag"> · Última consulta: <b>{liveLastSync}</b></span>}
                </p>
              </>
            ) : (
              <>
                <div className="eyebrow blue"><PackageCheck size={16} /> Listado Detallado</div>
                <h1>Detalle de Remisiones</h1>
                <p>
                  Consulta individual de documentos, filtros avanzados y búsqueda.
                  <span className="hero-time-tag"> · Fecha: <b>{formatCutoff(cutoff)}</b>{data.cutoffTimeDisplay ? ` (${data.cutoffTimeDisplay})` : ''}</span>
                </p>
              </>
            )}
          </div>
          <div className="source-card">
            <span className={`source-icon ${source}`}><FileSpreadsheet size={21} /></span>
            <div>
              <strong>{metadata?.name || 'Remisiones.xlsx'}</strong>
              <small>
                {source === 'supabase' ? 'Supabase Cloud (Tiempo Real)' : source === 'sharepoint' ? 'SharePoint' : 'Archivo local'}
                {data.cutoffTimeDisplay ? ` · Actualizado ${data.cutoffTimeDisplay}` : ''}
                {data.activeSheetName ? ` · ${data.activeSheetName}` : ''}
              </small>
            </div>
            <span className="source-status"><i /> Sincronizado</span>
          </div>
        </section>

        <section className="filter-bar" aria-label="Filtros del tablero">
          <SelectFilter
            label="Director"
            value={userAccess.lockedDirector || director}
            onChange={handleDirectorChange}
            options={availableDirectors}
            disabled={Boolean(userAccess.lockedDirector)}
            hint={userAccess.lockedDirector ? `Restringido por rol: ${userAccess.lockedDirector}` : undefined}
          />
          <SelectFilter
            label="Ejecutivo"
            value={userAccess.lockedEmployee || employee}
            onChange={handleEmployeeChange}
            options={availableEmployees}
            disabled={Boolean(userAccess.lockedEmployee)}
            hint={userAccess.lockedEmployee ? `Restringido por rol: ${userAccess.lockedEmployee}` : undefined}
          />
          <div className="filter-date-badge">
            <span className="filter-date-label">
              {view === 'evolucion' ? 'Corte evaluado:' : 'Fecha activa:'}
            </span>
            <strong className="filter-date-val">{formatCutoff(cutoff)}</strong>
            {cutoff === latestCutoff ? (
              <span className="filter-status-tag current">Al día</span>
            ) : (
              <button
                type="button"
                className="filter-return-today-btn"
                onClick={() => setCutoff(latestCutoff)}
                title="Volver a la fecha actual más reciente"
              >
                <RotateCcw size={12} /> Volver a hoy ({formatCutoff(latestCutoff)})
              </button>
            )}
          </div>
        </section>

        {hasActiveFilters && (
          <section className="active-filters-bar" aria-label="Filtros aplicados">
            <div className="active-filters-title">
              <Filter size={14} />
              <span>Filtros activos ({activeFiltersCount}):</span>
            </div>
            <div className="active-pills-wrap">
              {hasDirectorFilter && (
                <button
                  type="button"
                  className="filter-pill-chip"
                  onClick={() => setDirector('Todos')}
                  title="Toca para quitar filtro de director"
                >
                  <span>Director: <b>{director}</b></span>
                  <X size={13} />
                </button>
              )}
              {hasEmployeeFilter && (
                <button
                  type="button"
                  className="filter-pill-chip"
                  onClick={() => setEmployee('Todos')}
                  title="Toca para quitar filtro de comercial"
                >
                  <span>Comercial: <b>{employee}</b></span>
                  <X size={13} />
                </button>
              )}
              {ageFilter !== 'Todos' && (
                <button
                  type="button"
                  className="filter-pill-chip"
                  onClick={() => setAgeFilter('Todos')}
                  title="Toca para quitar filtro de días"
                >
                  <span>Días: <b>{ageFilter}</b></span>
                  <X size={13} />
                </button>
              )}
              {amountFilter !== 'Todos' && (
                <button
                  type="button"
                  className="filter-pill-chip"
                  onClick={() => setAmountFilter('Todos')}
                  title="Toca para quitar filtro de monto"
                >
                  <span>Monto: <b>{amountFilter}</b></span>
                  <X size={13} />
                </button>
              )}
              {statusFilter !== 'Todos' && (
                <button
                  type="button"
                  className="filter-pill-chip"
                  onClick={() => setStatusFilter('Todos')}
                  title="Toca para quitar filtro de estado"
                >
                  <span>Estado: <b>{statusFilter}</b></span>
                  <X size={13} />
                </button>
              )}
              {query && (
                <button
                  type="button"
                  className="filter-pill-chip"
                  onClick={() => setQuery('')}
                  title="Toca para limpiar búsqueda"
                >
                  <span>Búsqueda: <b>"{query}"</b></span>
                  <X size={13} />
                </button>
              )}
              <button
                type="button"
                className="clear-all-pill"
                onClick={resetAllFilters}
                title="Restablecer todos los filtros"
              >
                <RotateCcw size={13} /> Limpiar todo
              </button>
            </div>
          </section>
        )}

        {/* Banner destacado al enfocar un comercial */}
        {employee !== 'Todos' && selectedEmployeeStats && (
          <section className="selected-employee-banner" aria-label="Comercial enfocado">
            <div className="selected-employee-left">
              <div className="selected-employee-avatar">
                <UsersRound size={22} />
              </div>
              <div className="selected-employee-text">
                <div className="selected-employee-tag">
                  <span className="pill-dot" />
                  <span>Comercial enfocado</span>
                  {selectedEmployeeDirectoryInfo?.groupName && (
                    <small>· {selectedEmployeeDirectoryInfo.groupName}</small>
                  )}
                  {selectedEmployeeStats.director && (
                    <small> (Director: {selectedEmployeeStats.director})</small>
                  )}
                </div>
                <h3 className="selected-employee-name">{employee}</h3>
                <p className="selected-employee-metrics">
                  Saldo pendiente en este corte: <strong>{currency.format(selectedEmployeeStats.total)}</strong>
                  <span>·</span>
                  <strong>{number.format(selectedEmployeeStats.count)}</strong> {selectedEmployeeStats.count === 1 ? 'remisión abierta' : 'remisiones abiertas'}
                  {selectedEmployeeDirectoryInfo?.category && (
                    <>
                      <span>·</span>
                      <span>Categoría: <b>{selectedEmployeeDirectoryInfo.category}</b></span>
                    </>
                  )}
                  {selectedEmployeeDirectoryInfo?.monthlyQuota ? (
                    <>
                      <span>·</span>
                      <span>Cuota: <b>{currency.format(selectedEmployeeDirectoryInfo.monthlyQuota)}</b></span>
                    </>
                  ) : null}
                </p>
              </div>
            </div>
            <div className="selected-employee-actions">
              <button
                type="button"
                className="button button-primary button-small"
                onClick={() => { setView('detail'); setDetailTab('open'); }}
                title={`Ver las ${selectedEmployeeStats.count} remisiones de ${employee} en la tabla detallada`}
              >
                <FileText size={15} /> Ver sus {number.format(selectedEmployeeStats.count)} remisiones en tabla →
              </button>
              {!userAccess.lockedEmployee && (
                <button
                  type="button"
                  className="button button-secondary button-small"
                  onClick={() => handleEmployeeChange('Todos')}
                  title="Quitar filtro y ver todos los comerciales"
                >
                  <X size={15} /> Ver todos los comerciales
                </button>
              )}
            </div>
          </section>
        )}

        {view === 'evolucion' && (
          <>
            {/* ══ TABLERO 1: EVOLUCIÓN — BASE INICIAL 03/09/2026 ══════════════ */}

            {/* Gráficas de desmonte + timeline cards */}
            <InitialCohortEvolutionSection
              cohort={initialCohortSeries}
              currentCutoff={cutoff}
              onSelectCutoff={setCutoff}
              withdrawnCount={filteredWithdrawnDetails.length}
              onDownloadExcel={handleDownloadWithdrawnExcel}
              isExportingExcel={isExportingWithdrawn}
              cutoffs={data.cutoffs}
              periodStructure={periodStructure}
            />

            {/* 4 Módulos de análisis aplicados a la BASE INICIAL */}
            <section className="chart-grid">
              <AgeCompositionCard
                ageData={evolucionAgeBreakdown}
                totalPending={evolucionAgeTotal}
                activeRange={ageFilter}
                onSelectRange={(range) => {
                  setAgeFilter((current) => current === range ? 'Todos' : range);
                }}
              />

              {/* Top 10 — base 03/09 */}
              <ChartCard
                title={employee !== 'Todos' ? `Top remisiones de ${employee}` : "Top 10 remisiones de mayor valor"}
                subtitle={employee !== 'Todos' ? `Remisiones pendientes de ${employee} en la base inicial` : "Remisiones abiertas con mayor importe pendiente por facturar"}
                action={
                  <button
                    type="button"
                    className="top-remisiones-header-action"
                    onClick={() => { setView('detail'); setDetailTab('open'); setSortBy('total-desc'); }}
                    title={employee !== 'Todos' ? `Ver todas las remisiones de ${employee} en tabla` : "Ver todas las remisiones ordenadas por mayor valor"}
                  >
                    {employee !== 'Todos' ? `Ver todas las de ${employee.split(' ').slice(0, 2).join(' ')} en tabla →` : 'Ver todas en detalle →'}
                  </button>
                }
              >
                <div className="top-remisiones-list">
                  {evolucionTop10.length === 0 ? (
                    <div className="empty-state"><Search size={20} />No hay remisiones para los filtros seleccionados</div>
                  ) : (
                    evolucionTop10.map((record, idx) => {
                      const ageClass = record.age > 30 ? 'critical' : record.age > 15 ? 'warning' : 'ok';
                      return (
                        <div
                          key={record.id}
                          className="top-remision-item"
                          onClick={() => { setView('detail'); setDetailTab('open'); setQuery(record.document); }}
                          role="button"
                          tabIndex={0}
                          title={`Ver remisión ${record.document}`}
                        >
                          <div className="top-remision-left">
                            <span className={`top-remision-rank rank-${idx + 1}`}>#{idx + 1}</span>
                            <div className="top-remision-info">
                              <div className="top-remision-primary">
                                <strong className="top-remision-doc">{record.document}</strong>
                                <span className="top-remision-company" title={record.company}>{record.company}</span>
                              </div>
                              <div className="top-remision-meta">
                                <span className="top-remision-seller">{record.employee}</span>
                                <span>·</span>
                                <span className={`top-remision-age ${ageClass}`}>{record.age} días</span>
                              </div>
                            </div>
                          </div>
                          <div className="top-remision-right">
                            <strong className="top-remision-value">{currency.format(record.total)}</strong>
                            <span className="top-remision-action-hint">Ver detalle →</span>
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>
              </ChartCard>
            </section>

            <section className="chart-grid">
              {/* Comerciales — base 03/09 */}
              <ChartCard
                title="Ejecutivos comerciales con mayor saldo pendiente"
                subtitle={employee !== 'Todos' ? (userAccess.lockedEmployee ? `Comercial asignado: ${userAccess.lockedEmployee}` : `Filtrado por: ${employee} · Toca la barra seleccionada para quitar`) : 'Toca una barra para filtrar por comercial'}
                action={
                  employee !== 'Todos' && !userAccess.lockedEmployee ? (
                    <button
                      type="button"
                      className="top-remisiones-header-action"
                      onClick={() => handleEmployeeChange('Todos')}
                      title="Quitar filtro de comercial"
                    >
                      Quitar filtro ({employee.split(' ').slice(0, 2).join(' ')}) ✕
                    </button>
                  ) : undefined
                }
              >
                <ResponsiveContainer width="100%" height={300}>
                  <BarChart
                    data={evolucionSellerData}
                    margin={{ top: 8, right: 8, left: 0, bottom: 45 }}
                    onClick={(state: any) => {
                      const name =
                        state?.activeLabel ||
                        (typeof state?.activeIndex === 'number' ? evolucionSellerData[state.activeIndex]?.name : undefined) ||
                        (typeof state?.activeTooltipIndex === 'number' ? evolucionSellerData[state.activeTooltipIndex]?.name : undefined) ||
                        state?.activePayload?.[0]?.payload?.name;
                      if (name) handleEmployeeChange(employee === String(name) ? 'Todos' : String(name));
                    }}
                  >
                    <CartesianGrid stroke="#e8e8ed" vertical={false} />
                    <XAxis
                      dataKey="name"
                      interval={0}
                      angle={-32}
                      textAnchor="end"
                      height={80}
                      tickLine={false}
                      axisLine={false}
                      tick={(props: any) => {
                        const { x, y, payload } = props;
                        const fullName = String(payload?.value || '');
                        const isSelected = employee === fullName;
                        const shortName = fullName.split(' ').slice(0, 2).join(' ');
                        return (
                          <g transform={`translate(${x},${y})`}>
                            <text
                              x={0}
                              y={0}
                              dy={14}
                              textAnchor="end"
                              transform="rotate(-32)"
                              fill={isSelected ? '#7928ca' : '#475569'}
                              fontWeight={isSelected ? 700 : 500}
                              fontSize={11}
                              style={{ cursor: userAccess.lockedEmployee ? 'default' : 'pointer', userSelect: 'none' }}
                              onClick={(e) => {
                                e.stopPropagation();
                                if (!userAccess.lockedEmployee) {
                                  handleEmployeeChange(employee === fullName ? 'Todos' : fullName);
                                }
                              }}
                            >
                              {shortName}
                            </text>
                          </g>
                        );
                      }}
                    />
                    <YAxis tickFormatter={(v) => compactCurrency.format(v)} tickLine={false} axisLine={false} width={72} />
                    <Tooltip content={<CurrencyTooltip />} />
                    <Bar
                      dataKey="value"
                      name="Pendiente"
                      radius={[7, 7, 0, 0]}
                      maxBarSize={34}
                      cursor={userAccess.lockedEmployee ? 'default' : 'pointer'}
                      onClick={(data: any) => {
                        const name = data?.name || data?.payload?.name;
                        if (name) handleEmployeeChange(employee === String(name) ? 'Todos' : String(name));
                      }}
                    >
                      {evolucionSellerData.map((entry) => {
                        const isSelected = employee === entry.name;
                        return (
                          <Cell
                            key={entry.name}
                            fill={isSelected ? '#7928ca' : '#af52de'}
                            opacity={employee !== 'Todos' && !isSelected ? 0.35 : 1}
                            style={{ cursor: userAccess.lockedEmployee ? 'default' : 'pointer' }}
                            onClick={(e: any) => {
                              e?.stopPropagation?.();
                              handleEmployeeChange(employee === entry.name ? 'Todos' : entry.name);
                            }}
                          />
                        );
                      })}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </ChartCard>

              {/* Tarjeta dinámica: Remisiones de mayor valor / Dirección (Pie) */}
              <ChartCard
                title={
                  evolucionRightTab === 'remisiones'
                    ? employee !== 'Todos'
                      ? `Remisiones de mayor valor · ${employee}`
                      : 'Remisiones de mayor valor'
                    : 'Pendiente por dirección'
                }
                subtitle={
                  evolucionRightTab === 'remisiones'
                    ? employee !== 'Todos'
                      ? `${sortedEvolucionRecords.length} remisiones ordenadas por mayor importe pendiente`
                      : 'Remisiones abiertas de mayor importe en la base inicial'
                    : userAccess.lockedDirector
                      ? `Dirección asignada: ${userAccess.lockedDirector}`
                      : director !== 'Todos'
                        ? `Filtrado por: ${director} · Toca para quitar`
                        : 'Toca una dirección para filtrar todo el tablero'
                }
                action={
                  <div className="chart-header-actions-group">
                    <div className="chart-header-tabs">
                      <button
                        type="button"
                        className={`chart-tab-btn ${evolucionRightTab === 'remisiones' ? 'active' : ''}`}
                        onClick={() => setEvolucionRightTab('remisiones')}
                        title="Ver lista de remisiones de mayor valor"
                      >
                        <FileText size={12} />
                        <span>Remisiones {sortedEvolucionRecords.length > 0 ? `(${number.format(sortedEvolucionRecords.length)})` : ''}</span>
                      </button>
                      <button
                        type="button"
                        className={`chart-tab-btn ${evolucionRightTab === 'pie' ? 'active' : ''}`}
                        onClick={() => setEvolucionRightTab('pie')}
                        title="Ver gráfico circular por dirección"
                      >
                        <Boxes size={12} />
                        <span>Por dirección</span>
                      </button>
                    </div>
                    {evolucionRightTab === 'remisiones' && (
                      <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                        <button
                          type="button"
                          className="btn-download-excel small"
                          onClick={handleDownloadOpenExcel}
                          disabled={isExportingOpen || sortedEvolucionRecords.length === 0}
                          title={`Descargar Excel con las ${sortedEvolucionRecords.length} remisiones abiertas`}
                        >
                          <Download size={12} />
                          <span>{isExportingOpen ? 'Generando...' : `Excel (${number.format(sortedEvolucionRecords.length)})`}</span>
                        </button>
                        <button
                          type="button"
                          className="top-remisiones-header-action"
                          onClick={() => { setView('detail'); setDetailTab('open'); setSortBy('total-desc'); }}
                          title="Ver todas en la tabla de detalle"
                        >
                          Ver en tabla →
                        </button>
                      </div>
                    )}
                  </div>
                }
              >
                {evolucionRightTab === 'remisiones' ? (
                  <div className="top-remisiones-list" style={{ maxHeight: '280px' }}>
                    {sortedEvolucionRecords.length === 0 ? (
                      <div className="empty-state"><Search size={20} />No hay remisiones abiertas para los filtros seleccionados</div>
                    ) : (
                      sortedEvolucionRecords.map((record, idx) => {
                        const ageClass = record.age > 30 ? 'critical' : record.age > 15 ? 'warning' : 'ok';
                        return (
                          <div
                            key={record.id}
                            className="top-remision-item"
                            onClick={() => { setView('detail'); setDetailTab('open'); setQuery(record.document); }}
                            role="button"
                            tabIndex={0}
                            title={`Ver remisión ${record.document}`}
                          >
                            <div className="top-remision-left">
                              <span className={`top-remision-rank rank-${idx + 1}`}>#{idx + 1}</span>
                              <div className="top-remision-info">
                                <div className="top-remision-primary">
                                  <strong className="top-remision-doc">{record.document}</strong>
                                  <span className="top-remision-company" title={record.company}>{record.company}</span>
                                </div>
                                <div className="top-remision-meta">
                                  {employee === 'Todos' && (
                                    <>
                                      <span className="top-remision-seller">{record.employee}</span>
                                      <span>·</span>
                                    </>
                                  )}
                                  <span className={`top-remision-age ${ageClass}`}>{record.age} días</span>
                                  <span>·</span>
                                  <span>{formatCutoff(record.issuedAt)}</span>
                                </div>
                              </div>
                            </div>
                            <div className="top-remision-right">
                              <strong className="top-remision-value">{currency.format(record.total)}</strong>
                              <span className="top-remision-action-hint">Ver detalle →</span>
                            </div>
                          </div>
                        );
                      })
                    )}
                  </div>
                ) : (
                  <div className="donut-layout">
                    <ResponsiveContainer width="48%" height={260}>
                      <PieChart>
                        <Pie data={evolucionDirectorData} dataKey="value" nameKey="name"
                          innerRadius={64} outerRadius={94} paddingAngle={2} stroke="none" cursor={userAccess.lockedDirector ? 'default' : 'pointer'}
                          onClick={(entry: any) => {
                            if (entry?.name) handleDirectorChange(director === String(entry.name) ? 'Todos' : String(entry.name));
                          }}
                        >
                          {evolucionDirectorData.map((entry, index) => (
                            <Cell key={entry.name}
                              fill={PIE_COLORS[index % PIE_COLORS.length]}
                              opacity={director !== 'Todos' && director !== entry.name ? 0.35 : 1}
                              stroke={director === entry.name ? '#1d1d1f' : 'none'}
                              strokeWidth={director === entry.name ? 2 : 0}
                            />
                          ))}
                        </Pie>
                        <Tooltip formatter={(value) => currency.format(Number(value))} />
                      </PieChart>
                    </ResponsiveContainer>
                    <div className="legend-list">
                      {evolucionDirectorData.map((entry, index) => (
                        <button key={entry.name} type="button"
                          className={`legend-btn ${director === entry.name ? 'active' : ''}`}
                          onClick={() => handleDirectorChange(director === entry.name ? 'Todos' : entry.name)}
                          disabled={Boolean(userAccess.lockedDirector)}
                        >
                          <i style={{ background: PIE_COLORS[index % PIE_COLORS.length] }} />
                          <span>{entry.name}<small>{entry.count} remisiones</small></span>
                          <strong>{compactCurrency.format(entry.value)}</strong>
                        </button>
                      ))}
                    </div>
                  </div>
                )}
              </ChartCard>
            </section>

            {/* Comerciales: Facturación/Cierre de la base inicial vs Saldo Restante de la base */}
            <section className="management-sellers-columns">
              {/* Comerciales que cerraron remisiones de la base inicial */}
              <div className="mgmt-sellers-card closed-card">
                <div className="mgmt-sellers-header">
                  <div>
                    <div className="mgmt-sellers-tag green">
                      <CheckCircle2 size={13} /> Facturación y Cierre · Base 03/09
                    </div>
                    <h3>Comerciales que cerraron remisiones de la base</h3>
                    <p>
                      {evolucionClosedBySeller.length > 0
                        ? `${evolucionClosedBySeller.length} comercial${evolucionClosedBySeller.length === 1 ? '' : 'es'} lograron facturar o retirar saldo de la entrega inicial`
                        : cutoff === EVOLUCION_CUTOFF
                          ? 'Punto de partida (Línea base): aún no se registran salidas en esta fecha'
                          : 'No hay retiros registrados para los filtros seleccionados'}
                    </p>
                  </div>
                  <div className="mgmt-sellers-actions">
                    <button
                      type="button"
                      className="btn-download-excel small"
                      onClick={handleDownloadWithdrawnExcel}
                      disabled={isExportingWithdrawn || filteredWithdrawnDetails.length === 0}
                      title="Descargar archivo Excel con las remisiones facturadas y cerradas de la base inicial"
                    >
                      <Download size={13} />
                      <span>{isExportingWithdrawn ? 'Generando...' : `Excel Salidas (${number.format(filteredWithdrawnDetails.length)})`}</span>
                    </button>
                    {!userAccess.lockedEmployee && employee !== 'Todos' && (
                      <button
                        type="button"
                        className="mgmt-reset-filter-btn"
                        onClick={() => handleEmployeeChange('Todos')}
                        title="Quitar filtro de comercial"
                      >
                        Ver todos
                      </button>
                    )}
                  </div>
                </div>

                <div className="mgmt-sellers-list">
                  {evolucionClosedBySeller.length === 0 ? (
                    <div className="mgmt-empty-msg">
                      <span>
                        {cutoff === EVOLUCION_CUTOFF
                          ? 'En la fecha base (03/09/2026) todas las remisiones arrancaron abiertas. Al avanzar la fecha con nuevos cortes, aquí verás los comerciales que las facturaron.'
                          : 'No se registraron remisiones cerradas de la base para estos filtros.'}
                      </span>
                    </div>
                  ) : (
                    evolucionClosedBySeller.map((seller, idx) => {
                      const isSelected = employee === seller.name;
                      const isDimmed = employee !== 'Todos' && !isSelected;
                      const maxTotal = evolucionClosedBySeller[0]?.total || 1;
                      const pct = Math.round((seller.total / maxTotal) * 100);
                      return (
                        <div
                          key={seller.name}
                          className={`mgmt-seller-row green-row ${isSelected ? 'selected' : ''} ${isDimmed ? 'dimmed' : ''}`}
                          onClick={() => handleEmployeeChange(employee === seller.name ? 'Todos' : seller.name)}
                          role="button"
                          tabIndex={0}
                          title={isSelected ? `Toca para quitar filtro de ${seller.name}` : `Toca para filtrar por ${seller.name}`}
                        >
                          <span className="mgmt-seller-rank">{idx + 1}</span>
                          <div className="mgmt-seller-info">
                            <div className="mgmt-seller-top">
                              <strong className="mgmt-seller-name">{seller.name}</strong>
                              <span className="mgmt-seller-count green">
                                {seller.count} remisi{seller.count === 1 ? 'ón facturada' : 'ones facturadas'}
                              </span>
                            </div>
                            <div className="mgmt-seller-bar-track">
                              <div className="mgmt-seller-bar-fill green" style={{ width: `${pct}%` }} />
                            </div>
                            <div className="mgmt-seller-sub">
                              <small>{seller.director}</small>
                              <strong className="mgmt-seller-amount green">{currency.format(seller.total)}</strong>
                            </div>
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>
              </div>

              {/* Comerciales con saldo pendiente de la base inicial */}
              <div className="mgmt-sellers-card purple-card">
                <div className="mgmt-sellers-header">
                  <div>
                    <div className="mgmt-sellers-tag purple">
                      <Boxes size={13} /> Saldo Restante · Base 03/09
                    </div>
                    <h3>Comerciales con saldo restante de la base</h3>
                    <p>
                      {evolucionOpenBySeller.length > 0
                        ? `${evolucionOpenBySeller.length} comercial${evolucionOpenBySeller.length === 1 ? '' : 'es'} tienen remisiones aún abiertas de la entrega inicial`
                        : 'No hay saldo abierto registrado para los filtros seleccionados'}
                    </p>
                  </div>
                  {!userAccess.lockedEmployee && employee !== 'Todos' && (
                    <button
                      type="button"
                      className="mgmt-reset-filter-btn"
                      onClick={() => handleEmployeeChange('Todos')}
                      title="Quitar filtro de comercial"
                    >
                      Ver todos
                    </button>
                  )}
                </div>

                <div className="mgmt-sellers-list">
                  {evolucionOpenBySeller.length === 0 ? (
                    <div className="mgmt-empty-msg">
                      <span>No hay remisiones abiertas de la base para estos filtros.</span>
                    </div>
                  ) : (
                    evolucionOpenBySeller.map((seller, idx) => {
                      const isSelected = employee === seller.name;
                      const isDimmed = employee !== 'Todos' && !isSelected;
                      const maxTotal = evolucionOpenBySeller[0]?.total || 1;
                      const pct = Math.round((seller.total / maxTotal) * 100);
                      return (
                        <div
                          key={seller.name}
                          className={`mgmt-seller-row purple-row ${isSelected ? 'selected' : ''} ${isDimmed ? 'dimmed' : ''}`}
                          onClick={() => handleEmployeeChange(employee === seller.name ? 'Todos' : seller.name)}
                          role="button"
                          tabIndex={0}
                          title={isSelected ? `Toca para quitar filtro de ${seller.name}` : `Toca para filtrar por ${seller.name}`}
                        >
                          <span className="mgmt-seller-rank">{idx + 1}</span>
                          <div className="mgmt-seller-info">
                            <div className="mgmt-seller-top">
                              <strong className="mgmt-seller-name">{seller.name}</strong>
                              <span className="mgmt-seller-count purple">
                                {seller.count} remisi{seller.count === 1 ? 'ón pendiente' : 'ones pendientes'}
                              </span>
                            </div>
                            <div className="mgmt-seller-bar-track">
                              <div className="mgmt-seller-bar-fill purple" style={{ width: `${pct}%` }} />
                            </div>
                            <div className="mgmt-seller-sub">
                              <small>{seller.director}</small>
                              <strong className="mgmt-seller-amount purple">{currency.format(seller.total)}</strong>
                            </div>
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>
              </div>
            </section>
          </>
        )}

        {view === 'gestion' && (
          <>
            {/* ══ TABLERO 2: GESTIÓN — PORTAFOLIO ACTIVO DÍA A DÍA ══════════ */}
            <section className="management-overview-card">
              <div className="management-card-header">
                <div className="management-card-title">
                  <div className="management-icon-badge">
                    <CalendarRange size={22} />
                  </div>
                  <div>
                    <div className="management-eyebrow">
                      Gestión Operativa · Día a Día · {formattedCutoffWithTime}
                    </div>
                    <h2>Gestión: Seguimiento Diario del Portafolio Activo</h2>
                    <p>
                      {gestionCutoffs.length === 0
                        ? 'Aún no hay cortes de gestión registrados (04/09/2026 en adelante). Carga la hoja Base-SIS con nuevas fechas para activar este módulo.'
                        : previousCutoff
                          ? <>Control diario frente al día previo del <strong>{formatCutoff(previousCutoff)}</strong>{director !== 'Todos' ? ` · Dir.: ${director}` : ''}</>
                          : 'Control diario de toda la operación desde la primera fecha registrada'}
                    </p>
                  </div>
                </div>
                {previousCutoff && (
                  <div className="management-header-actions">
                    <button type="button" className="button button-outline-green"
                      onClick={() => { setView('detail'); setDetailTab('withdrawn'); }}
                      title="Ver remisiones facturadas">
                      <CheckCircle2 size={15} /> Ver facturadas ({number.format(managementWithdrawn.length)})
                    </button>
                    <button type="button" className="button button-outline-orange"
                      onClick={() => { setView('detail'); setDetailTab('new'); }}
                      title="Ver nuevas remisiones abiertas">
                      <PlusCircle size={15} /> Ver nuevas ({number.format(managementNew.length)})
                    </button>
                  </div>
                )}
              </div>

              {gestionCutoffs.length > 0 ? (
                <>
                  {/* KPI Cards */}
                  <div className="management-kpis-grid">
                    <div className="mgmt-kpi-item" role="button" tabIndex={0}
                      onClick={() => { setView('detail'); setDetailTab('open'); }}>
                      <div className="mgmt-kpi-top">
                        <span className="mgmt-kpi-label">Saldo Pendiente Total</span>
                        <span className="mgmt-kpi-badge blue">Día Actual</span>
                      </div>
                      <strong className="mgmt-kpi-value">{currency.format(currentSummary.pending)}</strong>
                      <div className="mgmt-kpi-foot">
                        <CircleDollarSign size={15} />
                        <span><strong>{number.format(currentSummary.remissions)}</strong> remisiones · <strong>{number.format(currentSummary.clients)}</strong> clientes</span>
                      </div>
                    </div>
                    <div className="mgmt-kpi-item warning" role={previousCutoff ? 'button' : undefined}
                      tabIndex={previousCutoff ? 0 : undefined}
                      onClick={previousCutoff ? () => { setView('detail'); setDetailTab('new'); } : undefined}>
                      <div className="mgmt-kpi-top">
                        <span className="mgmt-kpi-label">Nuevas Remisiones (Ingresos)</span>
                        <span className="mgmt-kpi-badge orange">Entradas</span>
                      </div>
                      <strong className="mgmt-kpi-value text-orange">
                        {previousCutoff ? `+${currency.format(totalNew)}` : currency.format(currentSummary.pending)}
                      </strong>
                      <div className="mgmt-kpi-foot">
                        <ArrowUpRight size={15} />
                        <span>{previousCutoff ? <span><strong>{number.format(managementNew.length)}</strong> remisiones nuevas</span> : 'Punto inicial'}</span>
                      </div>
                    </div>
                    <div className="mgmt-kpi-item success" role={previousCutoff ? 'button' : undefined}
                      tabIndex={previousCutoff ? 0 : undefined}
                      onClick={previousCutoff ? () => { setView('detail'); setDetailTab('withdrawn'); } : undefined}>
                      <div className="mgmt-kpi-top">
                        <span className="mgmt-kpi-label">Remisiones Facturadas (Salidas)</span>
                        <span className="mgmt-kpi-badge green">Retiradas</span>
                      </div>
                      <strong className="mgmt-kpi-value text-green">
                        {previousCutoff ? `-${currency.format(totalClosed)}` : '$ 0'}
                      </strong>
                      <div className="mgmt-kpi-foot">
                        <ArrowDownRight size={15} />
                        <span>
                          {previousCutoff ? (
                            <span>
                              <strong>{number.format(managementWithdrawn.length)}</strong> facturadas y cerradas
                              {withdrawnFromInitialCohort.length > 0 && (
                                <span style={{ display: 'block', fontSize: '11px', color: '#15803d', marginTop: '2px' }}>
                                  ({number.format(withdrawnFromInitialCohort.length)} eran de la base inicial 03/09 · bajan esa entrega)
                                </span>
                              )}
                            </span>
                          ) : 'Disponible con 2+ días'}
                        </span>
                      </div>
                    </div>
                    <div className={`mgmt-kpi-item ${netDifference <= 0 ? 'success' : 'warning'}`}>
                      <div className="mgmt-kpi-top">
                        <span className="mgmt-kpi-label">¿Subió o bajó el saldo hoy?</span>
                        <span className={`mgmt-kpi-badge ${netDifference <= 0 ? 'green' : 'orange'}`}>
                          {previousCutoff ? (netDifference <= 0 ? 'Disminuyó (Favorable)' : 'Aumentó') : 'Base inicial'}
                        </span>
                      </div>
                      <strong className={`mgmt-kpi-value ${netDifference <= 0 ? 'text-green' : 'text-orange'}`}>
                        {previousCutoff ? `${netDifference <= 0 ? '▼ -' : '▲ +'}${currency.format(Math.abs(netDifference))}` : '—'}
                      </strong>
                      <div className="mgmt-kpi-foot">
                        <span>
                          {previousCutoff
                            ? netDifference <= 0
                              ? `Favorable: -${compactCurrency.format(totalClosed)} facturadas, +${compactCurrency.format(totalNew)} nuevas`
                              : `Subió: +${compactCurrency.format(totalNew)} nuevas, solo -${compactCurrency.format(totalClosed)} facturadas`
                            : `Saldo inicial con ${number.format(currentSummary.remissions)} remisiones`}
                        </span>
                      </div>
                    </div>
                  </div>

                  {/* Gráfica Unificada de Gestión: Dinero ($), Salidas ($) y Remisiones (#) */}
                  <ManagementUnifiedChartCard
                    daily={daily}
                    currentCutoff={cutoff}
                    onSelectCutoff={setCutoff}
                  />

                  {/* Day Cards — seguimiento cronológico */}
                  <div className="management-daily-history-card">
                    <div className="management-table-header">
                      <div>
                        <div className="evolution-tag green">
                          <CheckCircle2 size={13} />
                          <span>Trazabilidad Operativa Día a Día</span>
                        </div>
                        <h3>Seguimiento Cronológico: {getPeriodDescription(managementPeriodFilter, periodStructure, filteredDaily.length)}</h3>
                        <small>Cada fila muestra cuántas remisiones entraron, cuántas salieron y si el saldo del portafolio activo subió o bajó.</small>
                      </div>
                      <div className="mgmt-legend-row">
                        <span className="mgmt-legend-item favorable-legend">▼ Saldo bajó (Favorable)</span>
                        <span className="mgmt-legend-item alert-legend">▲ Saldo subió</span>
                        <span className="mgmt-legend-item new-legend">⬆ Entraron</span>
                        <span className="mgmt-legend-item out-legend">⬇ Salieron</span>
                      </div>
                    </div>

                    {/* Filtro agradable por Mes y Semana */}
                    <PeriodFilterControl
                      filter={managementPeriodFilter}
                      onChangeFilter={setManagementPeriodFilter}
                      structure={periodStructure}
                      visibleDaysCount={filteredDaily.length}
                      totalDaysCount={daily.length}
                      theme="green"
                      title="Filtrar Trazabilidad Operativa"
                    />

                    {/* Tarjetas de Resumen Operativo: Total Dinero Entrado y Total Dinero Salido */}
                    <div className="timeline-summary-cards">
                      <div className="timeline-summary-card tone-orange">
                        <div className="timeline-summary-top">
                          <span className="timeline-summary-label">Total Dinero Entrado</span>
                          <span className="cohort-kpi-badge orange">Entradas</span>
                        </div>
                        <strong className="timeline-summary-value text-orange">
                          +{currency.format(managementTimelineTotals.totalMoneyEntered)}
                        </strong>
                        <span className="timeline-summary-sub">
                          <strong>+{number.format(managementTimelineTotals.totalDocsEntered)} rem.</strong> ingresadas en el periodo
                        </span>
                      </div>

                      <div className="timeline-summary-card tone-green">
                        <div className="timeline-summary-top">
                          <span className="timeline-summary-label">Total Dinero Salido</span>
                          <span className="cohort-kpi-badge green">Salidas</span>
                        </div>
                        <strong className="timeline-summary-value text-green">
                          -{currency.format(managementTimelineTotals.totalMoneyExited)}
                        </strong>
                        <span className="timeline-summary-sub">
                          <strong>-{number.format(managementTimelineTotals.totalDocsExited)} rem.</strong> facturadas / salidas en el periodo
                        </span>
                        {(managementTimelineTotals.totalInitialExited > 0 || managementTimelineTotals.totalNewExited > 0) && (
                          <span className="timeline-summary-breakdown">
                            {number.format(managementTimelineTotals.totalInitialExited)} de base inicial&nbsp;·&nbsp;{number.format(managementTimelineTotals.totalNewExited)} nuevas
                          </span>
                        )}
                      </div>

                      <div className="timeline-summary-card tone-blue">
                        <div className="timeline-summary-top">
                          <span className="timeline-summary-label">Variación Neta del Portafolio</span>
                          <span className={`cohort-kpi-badge ${managementTimelineTotals.isNetPeriodDown ? 'green' : 'orange'}`}>
                            {managementTimelineTotals.isNetPeriodDown ? 'Favorable' : 'Alerta'}
                          </span>
                        </div>
                        <strong className={`timeline-summary-value ${managementTimelineTotals.isNetPeriodDown ? 'text-green' : 'text-orange'}`}>
                          {managementTimelineTotals.isNetPeriodDown ? '▼ -' : '▲ +'}{currency.format(Math.abs(managementTimelineTotals.netPeriodDelta))}
                        </strong>
                        <span className="timeline-summary-sub">
                          {managementTimelineTotals.isNetPeriodDown
                            ? 'El dinero saliente superó las entradas (reducción neta)'
                            : 'Las entradas superaron las salidas en el periodo'}
                        </span>
                      </div>
                    </div>

                    <div className="mgmt-day-cards-list">
                      {filteredDaily.map((pt, idx, arr) => {
                        const isSelected = pt.cutoff === cutoff;
                        const isLatest = idx === arr.length - 1 && arr.length > 1;
                        const isInitial = pt.cutoff === EVOLUCION_CUTOFF;
                        const deltaVal = pt.pendingDelta ?? 0;
                        const pctVal = pt.pendingDeltaPct ?? 0;
                        const isValDown = deltaVal < 0;
                        const isValUp = deltaVal > 0;
                        const tone = isInitial ? 'base' : isValDown ? 'favorable' : isValUp ? 'alert' : 'neutral';
                        return (
                          <div key={pt.cutoff}
                            className={`mgmt-day-card tone-${tone} ${isSelected ? 'selected' : ''}`}
                            onClick={() => setCutoff(pt.cutoff)}
                            role="button" tabIndex={0}
                            title={`Ver datos del ${formatCutoff(pt.cutoff)}`}
                          >
                            <div className="mgmt-day-card-date">
                              <strong>{formatCutoff(pt.cutoff)}</strong>
                              <div className="mgmt-day-chips">
                                {isSelected && <span className="evolution-chip active">Activo</span>}
                                {isInitial && <span className="evolution-chip initial">Base inicial</span>}
                                {isLatest && !isSelected && <span className="evolution-chip latest">Hoy</span>}
                              </div>
                            </div>
                            <div className="mgmt-day-card-saldo">
                              <small className="mgmt-day-card-sublabel">Saldo total</small>
                              <strong className="mgmt-day-card-money">{currency.format(pt.pending)}</strong>
                              <small className="text-muted">{number.format(pt.remissions)} rem.</small>
                            </div>
                            <div className="mgmt-day-card-flow new">
                              <small className="mgmt-day-card-sublabel">⬆ Entraron</small>
                              {isInitial ? (
                                <span className="text-muted" style={{ fontSize: '11px' }}>Base de partida</span>
                              ) : pt.newCount > 0 ? (
                                <><strong className="mgmt-flow-new">+{number.format(pt.newCount)} rem.</strong>
                                  <small style={{ color: '#c2410c', fontSize: '10px', fontWeight: 650 }}>+{currency.format(pt.newValue)}</small></>
                              ) : <span className="text-muted" style={{ fontSize: '11px' }}>Sin nuevas</span>}
                            </div>
                            <div className="mgmt-day-card-flow out">
                              <small className="mgmt-day-card-sublabel">⬇ Salieron</small>
                              {isInitial ? (
                                <span className="text-muted" style={{ fontSize: '11px' }}>Punto cero</span>
                              ) : pt.withdrawnCount > 0 ? (
                                <>
                                  <strong className="mgmt-flow-out">-{number.format(pt.withdrawnCount)} rem.</strong>
                                  <small style={{ color: '#15803d', fontSize: '10px', fontWeight: 650 }}>-{currency.format(pt.withdrawn)}</small>
                                  {((pt.withdrawnInitialCount ?? 0) > 0 || (pt.withdrawnNewCount ?? 0) > 0) && (
                                    <span className="mgmt-flow-breakdown">
                                      {number.format(pt.withdrawnInitialCount ?? 0)} base inicial&nbsp;·&nbsp;{number.format(pt.withdrawnNewCount ?? 0)} nuevas
                                    </span>
                                  )}
                                </>
                              ) : <span className="text-muted" style={{ fontSize: '11px' }}>Sin salidas</span>}
                            </div>
                            <div className={`mgmt-day-card-balance tone-${tone}`}>
                              {isInitial ? (
                                <div className="mgmt-balance-body">
                                  <strong className="mgmt-balance-amount">$ 0</strong>
                                  <small className="mgmt-balance-pct">Línea base</small>
                                </div>
                              ) : (
                                <>
                                  <span className={`mgmt-balance-icon ${isValDown ? 'down-icon' : isValUp ? 'up-icon' : 'neutral-icon'}`}>
                                    {isValDown ? '▼' : isValUp ? '▲' : '—'}
                                  </span>
                                  <div className="mgmt-balance-body">
                                    <strong className="mgmt-balance-amount">
                                      {isValDown ? '-' : isValUp ? '+' : ''}{currency.format(Math.abs(deltaVal))}
                                    </strong>
                                    <small className="mgmt-balance-pct">
                                      {isValDown ? 'Bajó ' : isValUp ? 'Subió ' : ''}{percent.format(Math.abs(pctVal))}
                                    </small>
                                  </div>
                                </>
                              )}
                            </div>
                          </div>
                        );
                      })}
                    </div>
                  </div>
                </>
              ) : (
                <div className="evolution-single-notice" style={{ marginTop: '14px' }}>
                  <CalendarClock size={22} />
                  <div>
                    <strong>Aún no hay datos de gestión (04/09/2026 en adelante)</strong>
                    <p>
                      La gestión comenzará a registrarse cuando se cargue la hoja <strong>Base-SIS</strong> con cortes posteriores al 03/09/2026. Cada nuevo corte mostrará cuántas remisiones entraron, cuántas salieron y cómo evolucionó el saldo del portafolio activo.
                    </p>
                  </div>
                </div>
              )}
            </section>

            {/* 4 módulos aplicados al portafolio activo (cutoff seleccionado de gestión) */}
            <section className="chart-grid">
              <AgeCompositionCard
                ageData={ageBreakdown}
                totalPending={ageTotalPending}
                activeRange={ageFilter}
                onSelectRange={(range) => setAgeFilter((c) => c === range ? 'Todos' : range)}
              />

              <ChartCard
                title={employee !== 'Todos' ? `Top remisiones de ${employee}` : "Top 10 remisiones de mayor valor"}
                subtitle={employee !== 'Todos' ? `Remisiones pendientes de ${employee} en este corte` : "Remisiones abiertas con mayor importe pendiente por facturar"}
                action={
                  <button type="button" className="top-remisiones-header-action"
                    onClick={() => { setView('detail'); setDetailTab('open'); setSortBy('total-desc'); }}>
                    {employee !== 'Todos' ? `Ver todas las de ${employee.split(' ').slice(0, 2).join(' ')} en tabla →` : 'Ver todas en detalle →'}
                  </button>
                }
              >
                <div className="top-remisiones-list">
                  {top10Remisiones.length === 0 ? (
                    <div className="empty-state"><Search size={20} />No hay remisiones para los filtros seleccionados</div>
                  ) : (
                    top10Remisiones.map((record, idx) => {
                      const ageClass = record.age > 30 ? 'critical' : record.age > 15 ? 'warning' : 'ok';
                      return (
                        <div key={record.id} className="top-remision-item"
                          onClick={() => { setView('detail'); setDetailTab('open'); setQuery(record.document); }}
                          role="button" tabIndex={0} title={`Ver remisión ${record.document}`}>
                          <div className="top-remision-left">
                            <span className={`top-remision-rank rank-${idx + 1}`}>#{idx + 1}</span>
                            <div className="top-remision-info">
                              <div className="top-remision-primary">
                                <strong className="top-remision-doc">{record.document}</strong>
                                <span className="top-remision-company">{record.company}</span>
                              </div>
                              <div className="top-remision-meta">
                                <span className="top-remision-seller">{record.employee}</span>
                                <span>·</span>
                                <span className={`top-remision-age ${ageClass}`}>{record.age} días</span>
                              </div>
                            </div>
                          </div>
                          <div className="top-remision-right">
                            <strong className="top-remision-value">{currency.format(record.total)}</strong>
                            <span className="top-remision-action-hint">Ver detalle →</span>
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>
              </ChartCard>
            </section>

            <section className="chart-grid">
              <ChartCard
                title="Ejecutivos comerciales con mayor saldo pendiente"
                subtitle={employee !== 'Todos' ? (userAccess.lockedEmployee ? `Comercial asignado: ${userAccess.lockedEmployee}` : `Filtrado por: ${employee} · Toca la barra seleccionada para quitar`) : 'Toca una barra para filtrar por comercial'}
                action={
                  employee !== 'Todos' && !userAccess.lockedEmployee ? (
                    <button
                      type="button"
                      className="top-remisiones-header-action"
                      onClick={() => handleEmployeeChange('Todos')}
                      title="Quitar filtro de comercial"
                    >
                      Quitar filtro ({employee.split(' ').slice(0, 2).join(' ')}) ✕
                    </button>
                  ) : undefined
                }
              >
                <ResponsiveContainer width="100%" height={300}>
                  <BarChart data={sellerData} margin={{ top: 8, right: 8, left: 0, bottom: 45 }}
                    onClick={(state: any) => {
                      const name =
                        state?.activeLabel ||
                        (typeof state?.activeIndex === 'number' ? sellerData[state.activeIndex]?.name : undefined) ||
                        (typeof state?.activeTooltipIndex === 'number' ? sellerData[state.activeTooltipIndex]?.name : undefined) ||
                        state?.activePayload?.[0]?.payload?.name;
                      if (name) handleEmployeeChange(employee === String(name) ? 'Todos' : String(name));
                    }}>
                    <CartesianGrid stroke="#e8e8ed" vertical={false} />
                    <XAxis
                      dataKey="name"
                      interval={0}
                      angle={-32}
                      textAnchor="end"
                      height={80}
                      tickLine={false}
                      axisLine={false}
                      tick={(props: any) => {
                        const { x, y, payload } = props;
                        const fullName = String(payload?.value || '');
                        const isSelected = employee === fullName;
                        const shortName = fullName.split(' ').slice(0, 2).join(' ');
                        return (
                          <g transform={`translate(${x},${y})`}>
                            <text
                              x={0}
                              y={0}
                              dy={14}
                              textAnchor="end"
                              transform="rotate(-32)"
                              fill={isSelected ? '#7928ca' : '#475569'}
                              fontWeight={isSelected ? 700 : 500}
                              fontSize={11}
                              style={{ cursor: userAccess.lockedEmployee ? 'default' : 'pointer', userSelect: 'none' }}
                              onClick={(e) => {
                                e.stopPropagation();
                                if (!userAccess.lockedEmployee) {
                                  handleEmployeeChange(employee === fullName ? 'Todos' : fullName);
                                }
                              }}
                            >
                              {shortName}
                            </text>
                          </g>
                        );
                      }}
                    />
                    <YAxis tickFormatter={(v) => compactCurrency.format(v)} tickLine={false} axisLine={false} width={72} />
                    <Tooltip content={<CurrencyTooltip />} />
                    <Bar
                      dataKey="value"
                      name="Pendiente"
                      radius={[7, 7, 0, 0]}
                      maxBarSize={34}
                      cursor={userAccess.lockedEmployee ? 'default' : 'pointer'}
                      onClick={(data: any) => {
                        const name = data?.name || data?.payload?.name;
                        if (name) handleEmployeeChange(employee === String(name) ? 'Todos' : String(name));
                      }}
                    >
                      {sellerData.map((entry) => (
                        <Cell
                          key={entry.name}
                          fill={employee === entry.name ? '#7928ca' : '#af52de'}
                          opacity={employee !== 'Todos' && employee !== entry.name ? 0.35 : 1}
                          style={{ cursor: userAccess.lockedEmployee ? 'default' : 'pointer' }}
                          onClick={(e: any) => {
                            e?.stopPropagation?.();
                            handleEmployeeChange(employee === entry.name ? 'Todos' : entry.name);
                          }}
                        />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </ChartCard>

              {/* Tarjeta dinámica: Remisiones de mayor valor / Dirección (Pie) */}
              <ChartCard
                title={
                  gestionRightTab === 'remisiones'
                    ? employee !== 'Todos'
                      ? `Remisiones de mayor valor · ${employee}`
                      : 'Remisiones de mayor valor'
                    : 'Pendiente por dirección'
                }
                subtitle={
                  gestionRightTab === 'remisiones'
                    ? employee !== 'Todos'
                      ? `${sortedCurrentRecords.length} remisiones ordenadas por mayor importe pendiente`
                      : 'Remisiones abiertas de mayor importe en este corte'
                    : userAccess.lockedDirector
                      ? `Dirección asignada: ${userAccess.lockedDirector}`
                      : director !== 'Todos'
                        ? `Filtrado por: ${director} · Toca para quitar`
                        : 'Toca una dirección para filtrar todo el tablero'
                }
                action={
                  <div className="chart-header-actions-group">
                    <div className="chart-header-tabs">
                      <button
                        type="button"
                        className={`chart-tab-btn ${gestionRightTab === 'remisiones' ? 'active' : ''}`}
                        onClick={() => setGestionRightTab('remisiones')}
                        title="Ver lista de remisiones de mayor valor"
                      >
                        <FileText size={12} />
                        <span>Remisiones {sortedCurrentRecords.length > 0 ? `(${number.format(sortedCurrentRecords.length)})` : ''}</span>
                      </button>
                      <button
                        type="button"
                        className={`chart-tab-btn ${gestionRightTab === 'pie' ? 'active' : ''}`}
                        onClick={() => setGestionRightTab('pie')}
                        title="Ver gráfico circular por dirección"
                      >
                        <Boxes size={12} />
                        <span>Por dirección</span>
                      </button>
                    </div>
                    {gestionRightTab === 'remisiones' && (
                      <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
                        <button
                          type="button"
                          className="btn-download-excel small"
                          onClick={async () => {
                            if (!sortedCurrentRecords.length) return;
                            try {
                              setIsExportingOpen(true);
                              const cleanDir = director !== 'Todos' ? `-${normalizeText(director).replace(/\s+/g, '_')}` : '';
                              const cleanEmp = employee !== 'Todos' ? `-${normalizeText(employee).replace(/\s+/g, '_')}` : '';
                              await exportOpenRemisionesToExcel(sortedCurrentRecords, `remisiones-abiertas-gestion-${cutoff}${cleanDir}${cleanEmp}.xlsx`);
                            } catch (err) {
                              console.error('Error al exportar remisiones abiertas gestión a Excel:', err);
                            } finally {
                              setIsExportingOpen(false);
                            }
                          }}
                          disabled={isExportingOpen || sortedCurrentRecords.length === 0}
                          title={`Descargar Excel con las ${sortedCurrentRecords.length} remisiones abiertas`}
                        >
                          <Download size={12} />
                          <span>{isExportingOpen ? 'Generando...' : `Excel (${number.format(sortedCurrentRecords.length)})`}</span>
                        </button>
                        <button
                          type="button"
                          className="top-remisiones-header-action"
                          onClick={() => { setView('detail'); setDetailTab('open'); setSortBy('total-desc'); }}
                          title="Ver todas en la tabla de detalle"
                        >
                          Ver en tabla →
                        </button>
                      </div>
                    )}
                  </div>
                }
              >
                {gestionRightTab === 'remisiones' ? (
                  <div className="top-remisiones-list" style={{ maxHeight: '280px' }}>
                    {sortedCurrentRecords.length === 0 ? (
                      <div className="empty-state"><Search size={20} />No hay remisiones abiertas para los filtros seleccionados</div>
                    ) : (
                      sortedCurrentRecords.map((record, idx) => {
                        const ageClass = record.age > 30 ? 'critical' : record.age > 15 ? 'warning' : 'ok';
                        return (
                          <div
                            key={record.id}
                            className="top-remision-item"
                            onClick={() => { setView('detail'); setDetailTab('open'); setQuery(record.document); }}
                            role="button"
                            tabIndex={0}
                            title={`Ver remisión ${record.document}`}
                          >
                            <div className="top-remision-left">
                              <span className={`top-remision-rank rank-${idx + 1}`}>#{idx + 1}</span>
                              <div className="top-remision-info">
                                <div className="top-remision-primary">
                                  <strong className="top-remision-doc">{record.document}</strong>
                                  <span className="top-remision-company" title={record.company}>{record.company}</span>
                                </div>
                                <div className="top-remision-meta">
                                  {employee === 'Todos' && (
                                    <>
                                      <span className="top-remision-seller">{record.employee}</span>
                                      <span>·</span>
                                    </>
                                  )}
                                  <span className={`top-remision-age ${ageClass}`}>{record.age} días</span>
                                  <span>·</span>
                                  <span>{formatCutoff(record.issuedAt)}</span>
                                </div>
                              </div>
                            </div>
                            <div className="top-remision-right">
                              <strong className="top-remision-value">{currency.format(record.total)}</strong>
                              <span className="top-remision-action-hint">Ver detalle →</span>
                            </div>
                          </div>
                        );
                      })
                    )}
                  </div>
                ) : (
                  <div className="donut-layout">
                    <ResponsiveContainer width="48%" height={260}>
                      <PieChart>
                        <Pie data={directorData} dataKey="value" nameKey="name"
                          innerRadius={64} outerRadius={94} paddingAngle={2} stroke="none" cursor={userAccess.lockedDirector ? 'default' : 'pointer'}
                          onClick={(entry: any) => {
                            if (entry?.name) handleDirectorChange(director === String(entry.name) ? 'Todos' : String(entry.name));
                          }}>
                          {directorData.map((entry, index) => (
                            <Cell key={entry.name} fill={PIE_COLORS[index % PIE_COLORS.length]}
                              opacity={director !== 'Todos' && director !== entry.name ? 0.35 : 1}
                              stroke={director === entry.name ? '#1d1d1f' : 'none'}
                              strokeWidth={director === entry.name ? 2 : 0} />
                          ))}
                        </Pie>
                        <Tooltip formatter={(value) => currency.format(Number(value))} />
                      </PieChart>
                    </ResponsiveContainer>
                    <div className="legend-list">
                      {directorData.map((entry, index) => (
                        <button key={entry.name} type="button"
                          className={`legend-btn ${director === entry.name ? 'active' : ''}`}
                          onClick={() => handleDirectorChange(director === entry.name ? 'Todos' : entry.name)}
                          disabled={Boolean(userAccess.lockedDirector)}
                        >
                          <i style={{ background: PIE_COLORS[index % PIE_COLORS.length] }} />
                          <span>{entry.name}<small>{entry.count} remisiones</small></span>
                          <strong>{compactCurrency.format(entry.value)}</strong>
                        </button>
                      ))}
                    </div>
                  </div>
                )}
              </ChartCard>
            </section>

            {/* Comerciales: Facturación/Cierre del día vs Nuevos Ingresos del día */}
            <section className="management-sellers-columns">
              {/* Comerciales que cerraron remisiones */}
              <div className="mgmt-sellers-card closed-card">
                <div className="mgmt-sellers-header">
                  <div>
                    <div className="mgmt-sellers-tag green">
                      <CheckCircle2 size={13} /> Facturación y Cierre
                    </div>
                    <h3>Comerciales que cerraron remisiones</h3>
                    <p>
                      {closedBySeller.length > 0
                        ? `${closedBySeller.length} comercial${closedBySeller.length === 1 ? '' : 'es'} lograron facturar o retirar saldo`
                        : 'No hay retiros registrados para los filtros seleccionados'}
                    </p>
                  </div>
                  <div className="mgmt-sellers-actions">
                    <button
                      type="button"
                      className="btn-download-excel small"
                      onClick={handleDownloadDailyWithdrawnExcel}
                      disabled={isExportingWithdrawn || managementWithdrawn.length === 0}
                      title="Descargar archivo Excel con las remisiones facturadas y cerradas en este corte"
                    >
                      <Download size={13} />
                      <span>{isExportingWithdrawn ? 'Generando...' : `Excel Salidas (${number.format(managementWithdrawn.length)})`}</span>
                    </button>
                    {!userAccess.lockedEmployee && employee !== 'Todos' && (
                      <button
                        type="button"
                        className="mgmt-reset-filter-btn"
                        onClick={() => handleEmployeeChange('Todos')}
                        title="Quitar filtro de comercial"
                      >
                        Ver todos
                      </button>
                    )}
                  </div>
                </div>

                <div className="mgmt-sellers-list">
                  {closedBySeller.length === 0 ? (
                    <div className="mgmt-empty-msg">
                      <span>No se registraron remisiones cerradas para estos filtros.</span>
                    </div>
                  ) : (
                    closedBySeller.map((seller, idx) => {
                      const isSelected = employee === seller.name;
                      const isDimmed = employee !== 'Todos' && !isSelected;
                      const maxTotal = closedBySeller[0]?.total || 1;
                      const pct = Math.round((seller.total / maxTotal) * 100);
                      return (
                        <div
                          key={seller.name}
                          className={`mgmt-seller-row green-row ${isSelected ? 'selected' : ''} ${isDimmed ? 'dimmed' : ''}`}
                          onClick={() => handleEmployeeChange(employee === seller.name ? 'Todos' : seller.name)}
                          role="button"
                          tabIndex={0}
                          title={isSelected ? `Toca para quitar filtro de ${seller.name}` : `Toca para filtrar por ${seller.name}`}
                        >
                          <span className="mgmt-seller-rank">{idx + 1}</span>
                          <div className="mgmt-seller-info">
                            <div className="mgmt-seller-top">
                              <strong className="mgmt-seller-name">{seller.name}</strong>
                              <span className="mgmt-seller-count green">
                                {seller.count} remisi{seller.count === 1 ? 'ón cerrada' : 'ones cerradas'}
                              </span>
                            </div>
                            <div className="mgmt-seller-bar-track">
                              <div className="mgmt-seller-bar-fill green" style={{ width: `${pct}%` }} />
                            </div>
                            <div className="mgmt-seller-sub">
                              <small>{seller.director}</small>
                              <strong className="mgmt-seller-amount green">{currency.format(seller.total)}</strong>
                            </div>
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>
              </div>

              {/* Comerciales con nuevas remisiones */}
              <div className="mgmt-sellers-card new-card">
                <div className="mgmt-sellers-header">
                  <div>
                    <div className="mgmt-sellers-tag orange">
                      <PlusCircle size={13} /> Nuevos Ingresos
                    </div>
                    <h3>Comerciales con nuevas remisiones</h3>
                    <p>
                      {newBySeller.length > 0
                        ? `${newBySeller.length} comercial${newBySeller.length === 1 ? '' : 'es'} abrieron nuevas remisiones`
                        : 'No hay nuevas aperturas registradas para los filtros seleccionados'}
                    </p>
                  </div>
                  {!userAccess.lockedEmployee && employee !== 'Todos' && (
                    <button
                      type="button"
                      className="mgmt-reset-filter-btn"
                      onClick={() => handleEmployeeChange('Todos')}
                      title="Quitar filtro de comercial"
                    >
                      Ver todos
                    </button>
                  )}
                </div>

                <div className="mgmt-sellers-list">
                  {newBySeller.length === 0 ? (
                    <div className="mgmt-empty-msg">
                      <span>No se registraron nuevas remisiones para estos filtros.</span>
                    </div>
                  ) : (
                    newBySeller.map((seller, idx) => {
                      const isSelected = employee === seller.name;
                      const isDimmed = employee !== 'Todos' && !isSelected;
                      const maxTotal = newBySeller[0]?.total || 1;
                      const pct = Math.round((seller.total / maxTotal) * 100);
                      return (
                        <div
                          key={seller.name}
                          className={`mgmt-seller-row orange-row ${isSelected ? 'selected' : ''} ${isDimmed ? 'dimmed' : ''}`}
                          onClick={() => handleEmployeeChange(employee === seller.name ? 'Todos' : seller.name)}
                          role="button"
                          tabIndex={0}
                          title={isSelected ? `Toca para quitar filtro de ${seller.name}` : `Toca para filtrar por ${seller.name}`}
                        >
                          <span className="mgmt-seller-rank">{idx + 1}</span>
                          <div className="mgmt-seller-info">
                            <div className="mgmt-seller-top">
                              <strong className="mgmt-seller-name">{seller.name}</strong>
                              <span className="mgmt-seller-count orange">
                                {seller.count} remisi{seller.count === 1 ? 'ón nueva' : 'ones nuevas'}
                              </span>
                            </div>
                            <div className="mgmt-seller-bar-track">
                              <div className="mgmt-seller-bar-fill orange" style={{ width: `${pct}%` }} />
                            </div>
                            <div className="mgmt-seller-sub">
                              <small>{seller.director}</small>
                              <strong className="mgmt-seller-amount orange">{currency.format(seller.total)}</strong>
                            </div>
                          </div>
                        </div>
                      );
                    })
                  )}
                </div>
              </div>
            </section>
          </>
        )}

        {view === 'live' && (
          <LiveMonitorView
            records={liveRecords}
            entrantes={liveEntrantes}
            salientes={liveSalientes}
            lastSyncTime={liveLastSync}
            isLoading={liveIsSyncing}
            onSync={handleSyncLiveApi}
            productsMap={liveProductsMap}
            saldoAnterior={liveSaldoAnterior}
            saldoAnteriorCount={liveSaldoAnteriorCount}
            corteAnteriorFecha={liveCorteAnteriorFecha}
            daily={daily}
            allRecords={data.records}
            cutoffs={data.cutoffs}
          />
        )}

        {view === 'detail' && (
          <section className="detail-card">
            <div className="detail-header">
              <div>
                <div className="detail-title-wrap">
                  <h2>
                    {detailTab === 'withdrawn'
                      ? 'Remisiones retiradas (Cobradas / Facturadas)'
                      : detailTab === 'new'
                        ? 'Nuevas remisiones abiertas (Ingresadas recientemente)'
                        : 'Detalle de remisiones abiertas'}
                  </h2>
                  {previousCutoff && (
                    <div className="detail-tab-buttons">
                      <button
                        type="button"
                        className={`detail-tab-btn ${detailTab === 'open' ? 'active' : ''}`}
                        onClick={() => setDetailTab('open')}
                      >
                        Abiertas ({number.format(currentRecords.length)})
                      </button>
                      <button
                        type="button"
                        className={`detail-tab-btn new ${detailTab === 'new' ? 'active' : ''}`}
                        onClick={() => setDetailTab('new')}
                      >
                        Nuevas ({number.format(newRecords.length)})
                      </button>
                      <button
                        type="button"
                        className={`detail-tab-btn withdrawn ${detailTab === 'withdrawn' ? 'active' : ''}`}
                        onClick={() => setDetailTab('withdrawn')}
                      >
                        Retiradas ({number.format(withdrawnRecords.length)})
                      </button>
                    </div>
                  )}
                </div>
                <p>
                  {number.format(detailRecords.length)}{' '}
                  {detailTab === 'withdrawn'
                    ? 'remisiones facturadas / retiradas frente al día anterior'
                    : detailTab === 'new'
                      ? 'remisiones nuevas abiertas recientemente'
                      : 'registros'}
                  {statusFilter !== 'Todos' ? ` · Estado: ${statusFilter}` : ''}
                  {ageFilter !== 'Todos' ? ` · Días: ${ageFilter}` : ''}
                  {amountFilter !== 'Todos' ? ` · Monto: ${amountFilter}` : ''}
                  {director !== 'Todos' ? ` · Director: ${director}` : ''}
                  {employee !== 'Todos' ? ` · Comercial: ${employee}` : ''}
                  {` · ${formattedCutoffWithTime}`}
                </p>
              </div>
              <div className="detail-actions">
                <label className="search-box">
                  <Search size={17} />
                  <input
                    value={query}
                    onChange={(event) => setQuery(event.target.value)}
                    placeholder="Cliente, NIT, remisión, pedido…"
                  />
                </label>
                <SelectFilter
                  label="Estado"
                  value={statusFilter}
                  onChange={setStatusFilter}
                  options={[
                    'Todos',
                    'Crítico · Alto valor',
                    'Crítico',
                    'Gestión comercial · Alto valor',
                    'Gestión comercial',
                    'Al día · Alto valor',
                    'Al día',
                  ]}
                  compact
                />
                <SelectFilter
                  label="Días"
                  value={ageFilter}
                  onChange={setAgeFilter}
                  options={[
                    'Todos',
                    'Al día (0-15 días)',
                    'Gestión comercial (16-30 días)',
                    'Crítico (>30 días)',
                    'Crítico (>60 días)',
                  ]}
                  compact
                />
                <SelectFilter
                  label="Monto"
                  value={amountFilter}
                  onChange={setAmountFilter}
                  options={[
                    'Todos',
                    'Alto valor (> $5M)',
                    'Cuantía media ($1M - $5M)',
                    'Menor cuantía (< $1M)',
                  ]}
                  compact
                />
                <SelectFilter
                  label="Ordenar"
                  value={sortBy}
                  onChange={(val) => setSortBy(val as 'total-desc' | 'total-asc' | 'age-desc' | 'age-asc')}
                  options={['total-desc', 'total-asc', 'age-desc', 'age-asc']}
                  format={(val) => {
                    if (val === 'total-desc') return 'Mayor valor ($)';
                    if (val === 'total-asc') return 'Menor valor ($)';
                    if (val === 'age-desc') return 'Más días (Antiguas)';
                    return 'Menos días (Recientes)';
                  }}
                  compact
                />
                <button className="button button-secondary" onClick={exportCsv}>
                  <Download size={17} /> Exportar CSV
                </button>
              </div>
            </div>
            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <th>Cliente</th>
                    <th>Director</th>
                    <th>Comercial</th>
                    <th>Remisión</th>
                    <th>Pedido</th>
                    <th>Emisión</th>
                    <th className="numeric">Días</th>
                    <th className="numeric">Total</th>
                    <th>Estado</th>
                  </tr>
                </thead>
                <tbody>
                  {visibleRows.map((record) => (
                    <DetailRow
                      key={record.id}
                      record={record}
                      isWithdrawn={detailTab === 'withdrawn'}
                      isNew={Boolean((detailTab === 'open' || detailTab === 'new') && previousCutoff && !previousKeysSet.has(record.stableKey))}
                      onSelectDirector={(dir) => handleDirectorChange(director === dir ? 'Todos' : dir)}
                      onSelectEmployee={(emp) => handleEmployeeChange(employee === emp ? 'Todos' : emp)}
                      onSelectAge={(age) => setAgeFilter((current) => current === age ? 'Todos' : age)}
                      onSelectAmount={(amt) => setAmountFilter((current) => current === amt ? 'Todos' : amt)}
                      onSelectStatus={(st) => setStatusFilter((current) => current === st ? 'Todos' : st)}
                      onSelectCompany={(company) => setQuery((current) => current === company ? '' : company)}
                    />
                  ))}
                  {!visibleRows.length && (
                    <tr>
                      <td colSpan={9}>
                        <div className="empty-state">
                          <Search size={22} />
                          No hay resultados para estos filtros.
                        </div>
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
            <div className="pagination">
              <span>Mostrando {visibleRows.length ? (page - 1) * pageSize + 1 : 0}–{Math.min(page * pageSize, detailRecords.length)} de {detailRecords.length} remisiones</span>
              <div>
                <button disabled={page <= 1} onClick={() => setPage((value) => value - 1)}>Anterior</button>
                <span>Página {page} de {pageCount}</span>
                <button disabled={page >= pageCount} onClick={() => setPage((value) => value + 1)}>Siguiente</button>
              </div>
            </div>
          </section>
        )}

        <footer className="app-footer">
          <span>Provexpress · Control de remisiones abiertas</span>
          <span>
            {metadata?.lastModifiedDateTime
              ? `Archivo actualizado: ${formatDateTime(metadata.lastModifiedDateTime)}`
              : data.cutoffDateTime
                ? `Actualizado: ${formatDateTime(data.cutoffDateTime)}`
                : ''}
          </span>
        </footer>
      </main>

      {canNotify && (
        <EmailNotificationModal
          isOpen={isEmailModalOpen}
          onClose={() => setIsEmailModalOpen(false)}
          records={data.records}
          cutoffDate={cutoff}
          currentUserEmail={user?.email || (simulatedEmail || undefined)}
        />
      )}
    </div>
  );
}

function SelectFilter({
  label,
  value,
  options,
  onChange,
  format,
  compact = false,
  disabled = false,
  hint,
}: {
  label: string;
  value: string;
  options: string[];
  onChange: (value: string) => void;
  format?: (value: string) => string;
  compact?: boolean;
  disabled?: boolean;
  hint?: string;
}) {
  return (
    <label className={`select-filter ${compact ? 'compact' : ''} ${disabled ? 'disabled' : ''}`} title={hint}>
      <span>
        {label}
        {disabled && <span className="filter-lock-badge">🔒</span>}
      </span>
      <div>
        <select
          value={value}
          onChange={(event) => onChange(event.target.value)}
          disabled={disabled}
          aria-disabled={disabled}
        >
          {options.map((option) => (
            <option key={option} value={option}>
              {format ? format(option) : option}
            </option>
          ))}
        </select>
        <ChevronDown size={14} />
      </div>
    </label>
  );
}

function MetricCard({
  title,
  value,
  sub,
  icon,
  tone,
  current,
  previous,
  onClick,
  clickable = false,
}: {
  title: string;
  value: string;
  sub?: string;
  icon: React.ReactNode;
  tone: string;
  current: number;
  previous: number;
  onClick?: () => void;
  clickable?: boolean;
}) {
  const delta = previous ? (current - previous) / Math.abs(previous) : 0;
  const isUp = delta > 0;
  return (
    <article
      className={`metric-card ${tone} ${clickable ? 'clickable' : ''}`}
      onClick={onClick}
      role={clickable ? 'button' : undefined}
      tabIndex={clickable ? 0 : undefined}
    >
      <div className={`metric-icon ${tone}`}>{icon}</div>
      <span className="metric-title">{title}</span>
      <strong className="metric-value">{value}</strong>
      <div className="metric-caption">
        {sub ? <span>{sub}</span> : <span />}
        {previous > 0 && (
          <span className={isUp ? 'delta-up' : 'delta-down'}>
            {isUp ? <ArrowUpRight size={14} /> : <ArrowDownRight size={14} />}
            {percent.format(Math.abs(delta))}
          </span>
        )}
      </div>
    </article>
  );
}

function AgeCompositionCard({
  ageData,
  totalPending,
  activeRange = 'Todos',
  onSelectRange,
}: {
  ageData: AgeBreakdownItem[];
  totalPending: number;
  activeRange?: string;
  onSelectRange: (range: string) => void;
}) {
  const overdueItems = ageData.filter((item) => item.name === '31-60 días' || item.name === '>60 días');
  const overdueTotal = overdueItems.reduce((sum, item) => sum + item.value, 0);
  const overdueCount = overdueItems.reduce((sum, item) => sum + item.count, 0);
  const overduePercent = totalPending > 0 ? (overdueTotal / totalPending) * 100 : 0;
  const maxVal = Math.max(...ageData.map((d) => d.value), 1);
  const isOverdueActive =
    activeRange === '>30 días' ||
    activeRange === 'Crítico (>30 días)' ||
    activeRange === 'Crítico' ||
    activeRange === 'Vencidas (>30 días)';

  return (
    <article className="chart-card age-composition-card">
      <header className="age-card-header">
        <div>
          <h2>Composición por antigüedad</h2>
          <p>
            {activeRange !== 'Todos'
              ? `Filtrado por: ${activeRange} · Toca para quitar`
              : 'Toca un rango para filtrar todo el tablero'}
          </p>
        </div>
        <button
          type="button"
          className={`overdue-highlight-chip ${isOverdueActive ? 'active' : ''}`}
          onClick={() => onSelectRange('>30 días')}
          title={isOverdueActive ? 'Toca para quitar filtro de crítico' : 'Toca para filtrar remisiones críticas (>30 días)'}
        >
          <TriangleAlert size={16} />
          <div>
            <strong>Crítico &gt;30d: {currency.format(overdueTotal)}</strong>
            <small>{overdueCount} remisiones · {overduePercent.toFixed(1)}%</small>
          </div>
        </button>
      </header>

      <div className="age-bars-container">
        {ageData.map((item) => {
          const isSelected = activeRange === item.name || (activeRange === '>30 días' && (item.name === '31-60 días' || item.name === '>60 días'));
          const isDimmed = activeRange !== 'Todos' && !isSelected;
          const barWidthPercent = Math.max(5, (item.value / maxVal) * 100);
          return (
            <div
              key={item.name}
              className={`age-bar-row tone-${item.tone} ${isSelected ? 'active' : ''} ${isDimmed ? 'dimmed' : ''}`}
              onClick={() => onSelectRange(item.name)}
              role="button"
              tabIndex={0}
              title={isSelected ? `Toca para quitar filtro de ${item.name}` : `Toca para filtrar remisiones de ${item.name}`}
            >
              <div className="age-bar-label">
                <strong>{item.name}</strong>
                <span className={`age-pill ${item.tone}`}>{item.badge}</span>
              </div>
              <div className="age-bar-track">
                <div className={`age-bar-fill ${item.tone}`} style={{ width: `${barWidthPercent}%` }}>
                  <span className="age-bar-inline-val">{compactCurrency.format(item.value)}</span>
                </div>
              </div>
              <div className="age-bar-meta">
                <strong>{currency.format(item.value)}</strong>
                <span>{item.count} rem. · <b>{item.percent.toFixed(1)}%</b></span>
              </div>
            </div>
          );
        })}
      </div>

      <div className="age-card-footer">
        <span className="legend-item blue"><i /> Al día (0 a 15 días)</span>
        <span className="legend-item orange"><i /> Gestión comercial (16 a 30 días)</span>
        <span className="legend-item red"><i /> Crítico (&gt;30 días)</span>
      </div>
    </article>
  );
}

function CombinedCohortTooltip({
  active,
  payload,
}: {
  active?: boolean;
  payload?: Array<{ payload?: InitialCohortPoint; value?: number; name?: string; color?: string }>;
}) {
  if (!active || !payload?.length) return null;
  const point = payload[0]?.payload;
  if (!point) return null;
  return (
    <div className="chart-tooltip">
      <strong>📅 Corte: {formatCutoff(point.cutoff)}</strong>
      <span>
        <i style={{ background: '#0071e3' }} />
        Saldo en Dinero: <b>{currency.format(point.stillOpenPending)}</b>
      </span>
      {point.withdrawnPending > 0 && (
        <span style={{ color: '#15803d', fontSize: '11px', paddingLeft: '14px' }}>
          ▼ Bajó de la base: -{currency.format(point.withdrawnPending)} ({percent.format(point.recoveryPct)})
        </span>
      )}
      <span>
        <i style={{ background: '#8957d8' }} />
        Remisiones Restantes: <b>{number.format(point.stillOpenCount)} rem.</b>
      </span>
      {point.withdrawnCount > 0 && (
        <span style={{ color: '#15803d', fontSize: '11px', paddingLeft: '14px' }}>
          ▼ Salieron de la base: -{number.format(point.withdrawnCount)} rem.
        </span>
      )}
      <small style={{ color: '#8e8e93', marginTop: '4px', display: 'block', fontSize: '10px' }}>
        Toca para enfocar este corte en el tablero
      </small>
    </div>
  );
}

function InitialCohortEvolutionSection({
  cohort,
  currentCutoff,
  onSelectCutoff,
  withdrawnCount,
  onDownloadExcel,
  isExportingExcel,
  cutoffs,
  periodStructure,
}: {
  cohort: InitialCohortPoint[];
  currentCutoff: string;
  onSelectCutoff: (cutoff: string) => void;
  withdrawnCount?: number;
  onDownloadExcel?: () => void;
  isExportingExcel?: boolean;
  cutoffs?: string[];
  periodStructure?: PeriodStructure;
}) {
  const [chartMode, setChartMode] = useState<'both' | 'money' | 'docs'>('both');
  const initialPoint = cohort[0];
  const currentCohortPoint = cohort.find((c) => c.cutoff === currentCutoff) || cohort.at(-1);
  const latestCohortPoint = cohort[cohort.length - 1] || initialPoint;
  const isMultipleDays = cohort.length > 1;

  // ── Filtro de Periodos (Mes & Semana) para Desmonte ──
  const [desmontePeriodFilter, setDesmontePeriodFilter] = useState<PeriodFilterState>({
    mode: 'current-week',
    monthKey: 'all',
    weekKey: 'all',
  });

  const effectiveStructure = useMemo(
    () => periodStructure || extractPeriodStructure(cohort.map((c) => c.cutoff)),
    [periodStructure, cohort],
  );

  const effectiveCutoffs = useMemo(
    () => cutoffs || cohort.map((c) => c.cutoff),
    [cutoffs, cohort],
  );

  const filteredCohort = useMemo(() => {
    const matchingCutoffs = new Set(
      filterCutoffsByPeriod(effectiveCutoffs, desmontePeriodFilter, effectiveStructure),
    );
    const matched = cohort.filter((pt) => matchingCutoffs.has(pt.cutoff));
    return matched.length > 0 ? matched : cohort;
  }, [cohort, effectiveCutoffs, desmontePeriodFilter, effectiveStructure]);

  const yDomainCohortValue = useMemo(() => {
    const vals = cohort.map((d) => d.stillOpenPending).filter((v) => Number.isFinite(v) && v > 0);
    if (vals.length === 0) return [0, 1000];
    const min = Math.min(...vals);
    const max = Math.max(...vals);
    if (min === max) {
      return [Math.max(0, Math.floor(min * 0.85)), Math.ceil(max * 1.15)];
    }
    const diff = max - min;
    const padding = Math.max(diff * 0.35, max * 0.04);
    return [Math.max(0, Math.floor(min - padding)), Math.ceil(max + padding)];
  }, [cohort]);

  const yDomainCohortDocs = useMemo(() => {
    const vals = cohort.map((d) => d.stillOpenCount).filter((v) => Number.isFinite(v) && v > 0);
    if (vals.length === 0) return [0, 100];
    const min = Math.min(...vals);
    const max = Math.max(...vals);
    if (min === max) {
      return [Math.max(0, Math.floor(min * 0.85)), Math.ceil(max * 1.15)];
    }
    const diff = max - min;
    const padding = Math.max(Math.ceil(diff * 0.35), 6);
    return [Math.max(0, Math.floor(min - padding)), Math.ceil(max + padding)];
  }, [cohort]);

  if (!cohort.length || !initialPoint) return null;

  return (
    <section className="evolution-master-section" aria-label="Evolución y desmonte de la base inicial">
      {/* Cabecera Principal de Evolución con Base Inicial */}
      <div className="chart-card evolution-master-header-card">
        <div className="evolution-master-top">
          <div>
            <div className="evolution-tag purple">
              <TrendingUp size={13} />
              <span>Base Inicial {formatCutoff(initialPoint.cutoff)} · No entra nueva data</span>
            </div>
            <h2>Evolución: Desmonte de la Base Inicial Entregada ({formatCutoff(initialPoint.cutoff)})</h2>
            <p>
              Seguimiento exclusivo a las <strong>{number.format(initialPoint.initialCount)} remisiones</strong> entregadas el <strong>{formatCutoff(initialPoint.cutoff)}</strong> ({currency.format(initialPoint.initialPending)}). Muestra cómo ha bajado esa entrega inicial en dinero y en documentos con el paso del tiempo.
            </p>
          </div>
        </div>

        {/* Métricas de Desmonte (Lo que dibujó el usuario: Saldo, Salió, Bajó valor) */}
        <div className="cohort-kpis-grid">
          <div className="cohort-kpi-card">
            <div className="cohort-kpi-top">
              <span className="cohort-kpi-label">Base Inicial Entregada</span>
              <span className="cohort-kpi-badge blue">Base fija</span>
            </div>
            <strong className="cohort-kpi-value">{currency.format(initialPoint.initialPending)}</strong>
            <span className="cohort-kpi-sub">
              <strong>{number.format(initialPoint.initialCount)}</strong> remisiones entregadas el {formatCutoff(initialPoint.cutoff)}
            </span>
          </div>

          <div className="cohort-kpi-card">
            <div className="cohort-kpi-top">
              <span className="cohort-kpi-label">Saldo Restante Base</span>
              <span className="cohort-kpi-badge purple">{currentCutoff === initialPoint.cutoff ? 'Inicio' : 'Actual'}</span>
            </div>
            <strong className="cohort-kpi-value text-blue">
              {currency.format(currentCohortPoint?.stillOpenPending || 0)}
            </strong>
            <span className="cohort-kpi-sub">
              <strong>{number.format(currentCohortPoint?.stillOpenCount || 0)}</strong> remisiones aún abiertas de la base
            </span>
          </div>

          <div className="cohort-kpi-card highlight">
            <div className="cohort-kpi-top">
              <span className="cohort-kpi-label">¿Cuánto Dinero Bajó?</span>
              <span className="cohort-kpi-badge green">Facturado</span>
            </div>
            <strong className="cohort-kpi-value text-green">
              {(currentCohortPoint?.withdrawnPending || 0) > 0
                ? `▼ -${currency.format(currentCohortPoint!.withdrawnPending)}`
                : '$ 0'}
            </strong>
            <span className="cohort-kpi-sub">
              {(currentCohortPoint?.withdrawnPending || 0) > 0
                ? `Bajó de las que estaban ahí (${percent.format(currentCohortPoint?.recoveryPct || 0)})`
                : 'Punto de partida de la entrega'}
            </span>
          </div>

          <div className="cohort-kpi-card highlight">
            <div className="cohort-kpi-top">
              <span className="cohort-kpi-label">Documentos Salidos</span>
              <span className="cohort-kpi-badge green">Cerradas</span>
            </div>
            <strong className="cohort-kpi-value text-green">
              {(currentCohortPoint?.withdrawnCount || 0) > 0
                ? `▼ -${number.format(currentCohortPoint!.withdrawnCount)} rem.`
                : '0 rem.'}
            </strong>
            <span className="cohort-kpi-sub">
              de las <strong>{number.format(initialPoint.initialCount)}</strong> entregadas
            </span>
          </div>
        </div>
      </div>

      {/* Gráfica Unificada de Desmonte: Dinero ($) y Documentos (#) en una sola vista */}
      <article className="chart-card evolution-unified-chart-card">
        <header className="evolution-header">
          <div>
            <div className="evolution-tag-row">
              <div className="evolution-tag purple">
                <TrendingDown size={13} />
                <span>Desmonte Consolidado Base 03/09</span>
              </div>
              <div className="evolution-chart-type-pill">
                <button
                  type="button"
                  className={chartMode === 'both' ? 'active' : ''}
                  onClick={() => setChartMode('both')}
                  title="Ver ambas barras agrupadas: Dinero ($) y Remisiones (#)"
                >
                  Ambas Barras ($ y #)
                </button>
                <button
                  type="button"
                  className={chartMode === 'money' ? 'active' : ''}
                  onClick={() => setChartMode('money')}
                  title="Ver solo barra de Dinero ($)"
                >
                  Solo Dinero ($)
                </button>
                <button
                  type="button"
                  className={chartMode === 'docs' ? 'active' : ''}
                  onClick={() => setChartMode('docs')}
                  title="Ver solo barra de Remisiones (#)"
                >
                  Solo Docs (#)
                </button>
              </div>
            </div>
            <h2>Evolución del Desmonte: Dinero ($) y Remisiones (#)</h2>
            <p>
              Barras agrupadas de saldo pendiente en dinero y remisiones restantes de la base entregada el {formatCutoff(initialPoint.cutoff)}.
            </p>
          </div>

          <div className="evolution-unified-metrics">
            <div className="evolution-unified-metric-item">
              <span className="evolution-kpi-label">Saldo Dinero ({currentCohortPoint?.cutoff === currentCutoff ? 'Seleccionado' : 'Actual'})</span>
              <strong className="evolution-kpi-val text-blue">
                {compactCurrency.format(currentCohortPoint?.stillOpenPending || 0)}
              </strong>
              {(currentCohortPoint?.withdrawnPending || 0) > 0 ? (
                <span className="evolution-metric-badge-sub green">
                  ▼ -{compactCurrency.format(currentCohortPoint!.withdrawnPending)} ({percent.format(currentCohortPoint?.recoveryPct || 0)})
                </span>
              ) : (
                <span className="evolution-metric-badge-sub muted">Línea base</span>
              )}
            </div>
            <div className="evolution-unified-metric-sep" />
            <div className="evolution-unified-metric-item">
              <span className="evolution-kpi-label">Remisiones Restantes</span>
              <strong className="evolution-kpi-val text-purple">
                {number.format(currentCohortPoint?.stillOpenCount || 0)} rem.
              </strong>
              {(currentCohortPoint?.withdrawnCount || 0) > 0 ? (
                <span className="evolution-metric-badge-sub green">
                  ▼ -{number.format(currentCohortPoint!.withdrawnCount)} rem.
                </span>
              ) : (
                <span className="evolution-metric-badge-sub muted">Línea base</span>
              )}
            </div>
          </div>
        </header>

        <div className="evolution-chart-wrap">
          <ResponsiveContainer width="100%" height={290}>
            <BarChart
              data={cohort}
              margin={{ top: 28, right: 32, left: 10, bottom: 4 }}
              barGap={6}
              barCategoryGap="24%"
            >
              <CartesianGrid stroke="#ededf0" vertical={false} strokeDasharray="3 3" />
              <XAxis
                dataKey="cutoff"
                tickFormatter={(val) => formatCutoff(val, { day: '2-digit', month: '2-digit', year: undefined })}
                tickLine={false}
                axisLine={{ stroke: '#e5e5ea' }}
                tick={{ fontSize: 11, fill: '#636366' }}
              />

              {(chartMode === 'both' || chartMode === 'money') && (
                <YAxis
                  yAxisId="moneyAxis"
                  orientation="left"
                  domain={yDomainCohortValue}
                  tickFormatter={(val) => compactCurrency.format(val)}
                  tickLine={false}
                  axisLine={false}
                  width={76}
                  tick={{ fontSize: 11, fill: '#0071e3', fontWeight: 650 }}
                />
              )}

              {(chartMode === 'both' || chartMode === 'docs') && (
                <YAxis
                  yAxisId="docsAxis"
                  orientation={chartMode === 'both' ? 'right' : 'left'}
                  domain={yDomainCohortDocs}
                  tickFormatter={(val) => `${number.format(val)} rem.`}
                  tickLine={false}
                  axisLine={false}
                  width={72}
                  tick={{ fontSize: 11, fill: '#7928ca', fontWeight: 650 }}
                />
              )}

              <Tooltip content={<CombinedCohortTooltip />} />

              {(chartMode === 'both' || chartMode === 'money') && (
                <Bar
                  yAxisId="moneyAxis"
                  dataKey="stillOpenPending"
                  name="Saldo en Dinero ($)"
                  radius={[6, 6, 0, 0]}
                  maxBarSize={44}
                  cursor="pointer"
                >
                  <LabelList
                    dataKey="stillOpenPending"
                    position="top"
                    formatter={(val: any) => compactCurrency.format(Number(val))}
                    style={{ fontSize: '10.5px', fontWeight: 700, fill: '#0071e3' }}
                  />
                  {cohort.map((entry) => (
                    <Cell
                      key={`money-${entry.cutoff}`}
                      fill={entry.cutoff === currentCutoff ? '#0071e3' : '#8ac2ff'}
                      onClick={() => onSelectCutoff(entry.cutoff)}
                    />
                  ))}
                </Bar>
              )}

              {(chartMode === 'both' || chartMode === 'docs') && (
                <Bar
                  yAxisId="docsAxis"
                  dataKey="stillOpenCount"
                  name="Remisiones Restantes (# Docs)"
                  radius={[6, 6, 0, 0]}
                  maxBarSize={44}
                  cursor="pointer"
                >
                  <LabelList
                    dataKey="stillOpenCount"
                    position="top"
                    formatter={(val: any) => `${number.format(Number(val))} rem.`}
                    style={{ fontSize: '10.5px', fontWeight: 750, fill: '#7928ca' }}
                  />
                  {cohort.map((entry) => (
                    <Cell
                      key={`docs-${entry.cutoff}`}
                      fill={entry.cutoff === currentCutoff ? '#7928ca' : '#cbb2f5'}
                      onClick={() => onSelectCutoff(entry.cutoff)}
                    />
                  ))}
                </Bar>
              )}
            </BarChart>
          </ResponsiveContainer>
        </div>

        <div className="evolution-unified-footer">
          <div className="evolution-footer-legend">
            {(chartMode === 'both' || chartMode === 'money') && (
              <span className="legend-badge blue">
                <span className="legend-indicator bar-indicator blue" />
                <b>Saldo en Dinero ($)</b>: Barra azul (Eje Izquierdo)
              </span>
            )}
            {(chartMode === 'both' || chartMode === 'docs') && (
              <span className="legend-badge purple">
                <span className="legend-indicator bar-indicator purple" />
                <b>Remisiones Restantes (#)</b>: Barra morada (Eje Derecho)
              </span>
            )}
          </div>
          <div className="evolution-footer-hint">
            <span>💡 Haz clic en cualquier barra para enfocar ese corte en los 4 módulos inferiores</span>
          </div>
        </div>
      </article>

      {isMultipleDays && (
        <div className="management-daily-history-card" style={{ marginTop: '16px' }}>
          <div className="management-table-header">
            <div>
              <div className="evolution-tag purple">
                <CalendarRange size={13} />
                <span>Desmonte de la Base Inicial Día a Día</span>
              </div>
              <h3>Seguimiento Cronológico del Desmonte: {getPeriodDescription(desmontePeriodFilter, effectiveStructure, filteredCohort.length)}</h3>
              <small>Evolución corte a corte de las remisiones entregadas inicialmente: saldo restante y remisiones salientes.</small>
            </div>
            <div className="mgmt-header-actions-row">
              <div className="mgmt-legend-row">
                <span className="mgmt-legend-item favorable-legend">▼ Saldo bajó ese día (Facturado)</span>
                <span className="mgmt-legend-item blue-legend">Saldo restante</span>
              </div>
              {onDownloadExcel && (
                <button
                  type="button"
                  className="btn-download-excel"
                  onClick={onDownloadExcel}
                  disabled={isExportingExcel || (withdrawnCount ?? 0) === 0}
                  title="Descargar archivo Excel con detalle de fechas de emisión, fechas de salida y días transcurridos hasta el cierre"
                >
                  <Download size={14} />
                  <span>{isExportingExcel ? 'Generando Excel...' : `Descargar Excel de Salidas (${number.format(withdrawnCount || 0)})`}</span>
                </button>
              )}
            </div>
          </div>

          {/* Filtro agradable por Mes y Semana para Desmonte */}
          <PeriodFilterControl
            filter={desmontePeriodFilter}
            onChangeFilter={setDesmontePeriodFilter}
            structure={effectiveStructure}
            visibleDaysCount={filteredCohort.length}
            totalDaysCount={cohort.length}
            theme="purple"
            title="Filtrar Desmonte de la Base Inicial"
          />

          {filteredCohort.length > 0 && !filteredCohort.some((p) => p.cutoff === initialPoint.cutoff) && (
            <div className="desmonte-baseline-reminder">
              <span>📌 <b>Base Inicial Entregada:</b> {formatCutoff(initialPoint.cutoff)} · Saldo de arranque <b>{currency.format(initialPoint.initialPending)}</b> ({number.format(initialPoint.initialCount)} remisiones abiertas iniciales)</span>
            </div>
          )}

          {/* Tarjetas de Resumen del Desmonte: Cuántas han salido y total de dinero bajado */}
          <div className="timeline-summary-cards">
            <div className="timeline-summary-card tone-green">
              <div className="timeline-summary-top">
                <span className="timeline-summary-label">Total Dinero que ha Bajado</span>
                <span className="cohort-kpi-badge green">Facturado</span>
              </div>
              <strong className="timeline-summary-value text-green">
                ▼ -{currency.format(latestCohortPoint.withdrawnPending)}
              </strong>
              <span className="timeline-summary-sub">
                <strong>{percent.format(latestCohortPoint.recoveryPct)}</strong> recuperado de la base inicial
              </span>
            </div>

            <div className="timeline-summary-card tone-green">
              <div className="timeline-summary-top">
                <span className="timeline-summary-label">Total Remisiones Salidas</span>
                <span className="cohort-kpi-badge green">Cerradas</span>
              </div>
              <strong className="timeline-summary-value text-green">
                ▼ -{number.format(latestCohortPoint.withdrawnCount)} rem.
              </strong>
              <span className="timeline-summary-sub">
                <strong>{percent.format(initialPoint.initialCount > 0 ? latestCohortPoint.withdrawnCount / initialPoint.initialCount : 0)}</strong> de las remisiones iniciales
              </span>
            </div>

            <div className="timeline-summary-card tone-blue">
              <div className="timeline-summary-top">
                <span className="timeline-summary-label">Saldo Restante de la Base</span>
                <span className="cohort-kpi-badge purple">Pendiente</span>
              </div>
              <strong className="timeline-summary-value text-blue">
                {currency.format(latestCohortPoint.stillOpenPending)}
              </strong>
              <span className="timeline-summary-sub">
                <strong>{number.format(latestCohortPoint.stillOpenCount)} rem.</strong> aún abiertas de la base inicial
              </span>
            </div>
          </div>

          <div className="mgmt-day-cards-list">
            {filteredCohort.map((pt, idx, arr) => {
              const isSelected = pt.cutoff === currentCutoff;
              const isInitial = pt.cutoff === initialPoint.cutoff;
              const isLatest = idx === arr.length - 1 && arr.length > 1;
              const dailyWithdrawn = pt.dailyWithdrawnPending || 0;
              const dailyCount = pt.dailyWithdrawnCount || 0;
              const hasDailyWithdrawn = dailyWithdrawn > 0;
              return (
                <div
                  key={pt.cutoff}
                  className={`mgmt-day-card desmonte-card tone-${isInitial ? 'base' : hasDailyWithdrawn ? 'favorable' : 'neutral'} ${isSelected ? 'selected' : ''}`}
                  onClick={() => onSelectCutoff(pt.cutoff)}
                  role="button"
                  tabIndex={0}
                  title={`Ver desmonte al ${formatCutoff(pt.cutoff)}`}
                >
                  <div className="mgmt-day-card-date">
                    <strong>{formatCutoff(pt.cutoff)}</strong>
                    <div className="mgmt-day-chips">
                      {isSelected && <span className="evolution-chip active">Activo</span>}
                      {isInitial && <span className="evolution-chip initial">Base inicial</span>}
                      {isLatest && !isSelected && <span className="evolution-chip latest">Hoy</span>}
                    </div>
                  </div>
                  <div className="mgmt-day-card-saldo">
                    <small className="mgmt-day-card-sublabel">Saldo restante</small>
                    <strong className="mgmt-day-card-money">{currency.format(pt.stillOpenPending)}</strong>
                    <small className="text-muted">{number.format(pt.stillOpenCount)} rem. abiertas</small>
                  </div>
                  <div className="mgmt-day-card-flow out">
                    <small className="mgmt-day-card-sublabel">⬇ Salieron este día</small>
                    {isInitial ? (
                      <span className="text-muted" style={{ fontSize: '11px' }}>Base de partida</span>
                    ) : dailyCount > 0 ? (
                      <>
                        <strong className="mgmt-flow-out">-{number.format(dailyCount)} rem.</strong>
                        <small style={{ color: '#15803d', fontSize: '10px', fontWeight: 650 }}>
                          -{currency.format(dailyWithdrawn)}
                        </small>
                      </>
                    ) : (
                      <span className="text-muted" style={{ fontSize: '11px' }}>0 rem. salieron</span>
                    )}
                  </div>
                  <div className={`mgmt-day-card-balance tone-${isInitial ? 'base' : hasDailyWithdrawn ? 'favorable' : 'neutral'}`}>
                    {isInitial ? (
                      <div className="mgmt-balance-body">
                        <strong className="mgmt-balance-amount">$ 0</strong>
                        <small className="mgmt-balance-pct">Línea base</small>
                      </div>
                    ) : (
                      <>
                        <span className="mgmt-balance-icon down-icon">▼</span>
                        <div className="mgmt-balance-body">
                          <strong className="mgmt-balance-amount">
                            -{currency.format(dailyWithdrawn)}
                          </strong>
                          <small className="mgmt-balance-pct">
                            Bajó {percent.format(pt.dailyDeltaPct || 0)} ese día
                          </small>
                        </div>
                      </>
                    )}
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {!isMultipleDays && (
        <div className="evolution-single-notice" style={{ marginTop: '14px' }}>
          <CalendarClock size={22} />
          <div>
            <strong>Línea base entregada el {formatCutoff(initialPoint.cutoff)} registrada con éxito</strong>
            <p>
              La base arrancó con <strong>{currency.format(initialPoint.initialPending)}</strong> y <strong>{number.format(initialPoint.initialCount)} remisiones abiertas</strong>. Al mantener actualizada la hoja <strong>Base-SIS</strong> diariamente con fechas posteriores, estas gráficas y los 4 módulos inferiores medirán el desmonte exclusivo de esta entrega inicial.
            </p>
          </div>
        </div>
      )}
    </section>
  );
}

function ManagementDineroTooltip({
  active,
  payload,
}: {
  active?: boolean;
  payload?: Array<{ payload?: DailyPoint; value?: number }>;
}) {
  if (!active || !payload?.length) return null;
  const point = payload[0]?.payload;
  if (!point) return null;
  const delta = point.pendingDelta ?? 0;
  const pct = point.pendingDeltaPct ?? 0;
  const isDown = delta < 0;

  return (
    <div className="chart-tooltip">
      <strong>📅 Corte: {formatCutoff(point.cutoff)}</strong>
      <span>
        <i style={{ background: '#0071e3' }} />
        Saldo en Dinero: <b>{currency.format(point.pending)}</b>
      </span>
      {delta !== 0 ? (
        <span style={{ color: isDown ? '#15803d' : '#c2410c', fontSize: '11px', paddingLeft: '14px', fontWeight: 650 }}>
          {isDown ? '▼ Saldo bajó: -' : '▲ Saldo subió: +'}{currency.format(Math.abs(delta))} ({percent.format(Math.abs(pct))})
        </span>
      ) : (
        <span style={{ color: '#8e8e93', fontSize: '11px', paddingLeft: '14px' }}>
          Línea de partida de la serie
        </span>
      )}
      <small style={{ color: '#8e8e93', marginTop: '4px', display: 'block', fontSize: '10px' }}>
        Toca para enfocar este corte en el tablero
      </small>
    </div>
  );
}

function ManagementRemisionesTooltip({
  active,
  payload,
}: {
  active?: boolean;
  payload?: Array<{ payload?: DailyPoint; value?: number }>;
}) {
  if (!active || !payload?.length) return null;
  const point = payload[0]?.payload;
  if (!point) return null;

  return (
    <div className="chart-tooltip">
      <strong>📅 Corte: {formatCutoff(point.cutoff)}</strong>
      <span>
        <i style={{ background: '#7928ca' }} />
        Remisiones Abiertas: <b>{number.format(point.remissions)} rem.</b>
      </span>
      {point.newCount > 0 && (
        <span style={{ color: '#c2410c', fontSize: '11px', paddingLeft: '14px' }}>
          ⬆ Entraron hoy: +{number.format(point.newCount)} rem.
        </span>
      )}
      {point.withdrawnCount > 0 && (
        <span style={{ color: '#15803d', fontSize: '11px', paddingLeft: '14px' }}>
          ⬇ Facturadas hoy: -{number.format(point.withdrawnCount)} rem.
        </span>
      )}
      <small style={{ color: '#8e8e93', marginTop: '4px', display: 'block', fontSize: '10px' }}>
        Toca para enfocar este corte en el tablero
      </small>
    </div>
  );
}

function ManagementSalidasTooltip({
  active,
  payload,
}: {
  active?: boolean;
  payload?: Array<{ payload?: DailyPoint; value?: number }>;
}) {
  if (!active || !payload?.length) return null;
  const point = payload[0]?.payload;
  if (!point) return null;

  return (
    <div className="chart-tooltip">
      <strong>📅 Corte: {formatCutoff(point.cutoff)}</strong>
      <span>
        <i style={{ background: '#16a34a' }} />
        Dinero Facturado: <b>{currency.format(point.withdrawn)}</b>
      </span>
      <span style={{ color: '#15803d', fontSize: '11px', paddingLeft: '14px', fontWeight: 600 }}>
        ✓ Remisiones cerradas: {number.format(point.withdrawnCount)} docs
      </span>
      <small style={{ color: '#8e8e93', marginTop: '4px', display: 'block', fontSize: '10px' }}>
        Toca para enfocar este corte en el tablero
      </small>
    </div>
  );
}

function ManagementUnifiedTooltip({
  active,
  payload,
}: {
  active?: boolean;
  payload?: Array<{ payload?: DailyPoint; value?: number; name?: string; color?: string }>;
}) {
  if (!active || !payload?.length) return null;
  const point = payload[0]?.payload;
  if (!point) return null;
  const delta = point.pendingDelta ?? 0;
  const pct = point.pendingDeltaPct ?? 0;
  const isDown = delta < 0;

  return (
    <div className="chart-tooltip">
      <strong>📅 Corte: {formatCutoff(point.cutoff)}</strong>
      <span>
        <i style={{ background: '#0071e3' }} />
        Saldo en Dinero: <b>{currency.format(point.pending)}</b>
      </span>
      <span>
        <i style={{ background: '#16a34a' }} />
        Salidas Facturadas: <b>{currency.format(point.withdrawn)}</b> ({number.format(point.withdrawnCount)} rem.)
      </span>
      <span>
        <i style={{ background: '#7928ca' }} />
        Remisiones Abiertas: <b>{number.format(point.remissions)} rem.</b>
      </span>
      {delta !== 0 && (
        <span style={{ color: isDown ? '#15803d' : '#c2410c', fontSize: '11px', paddingLeft: '14px', fontWeight: 650 }}>
          {isDown ? '▼ Saldo bajó: -' : '▲ Saldo subió: +'}{currency.format(Math.abs(delta))} ({percent.format(Math.abs(pct))})
        </span>
      )}
      <small style={{ color: '#8e8e93', marginTop: '4px', display: 'block', fontSize: '10px' }}>
        Toca para enfocar este corte en el tablero
      </small>
    </div>
  );
}

function ManagementUnifiedChartCard({
  daily,
  currentCutoff,
  onSelectCutoff,
}: {
  daily: DailyPoint[];
  currentCutoff: string;
  onSelectCutoff: (cutoff: string) => void;
}) {
  const [viewLayout, setViewLayout] = useState<'unified' | 'three'>('unified');
  const [chartMode, setChartMode] = useState<'both' | 'all' | 'money' | 'docs' | 'withdrawn'>('both');
  const currentPoint = daily.find((d) => d.cutoff === currentCutoff) || daily.at(-1);

  const yDomainManagementValue = useMemo(() => {
    const vals = daily.map((d) => d.pending).filter((v) => Number.isFinite(v) && v > 0);
    if (vals.length === 0) return [0, 1000];
    const min = Math.min(...vals);
    const max = Math.max(...vals);
    if (min === max) {
      return [Math.max(0, Math.floor(min * 0.85)), Math.ceil(max * 1.15)];
    }
    const diff = max - min;
    const padding = Math.max(diff * 0.35, max * 0.04);
    return [Math.max(0, Math.floor(min - padding)), Math.ceil(max + padding)];
  }, [daily]);

  const yDomainManagementDocs = useMemo(() => {
    const vals = daily.map((d) => d.remissions).filter((v) => Number.isFinite(v) && v > 0);
    if (vals.length === 0) return [0, 100];
    const min = Math.min(...vals);
    const max = Math.max(...vals);
    if (min === max) {
      return [Math.max(0, Math.floor(min * 0.85)), Math.ceil(max * 1.15)];
    }
    const diff = max - min;
    const padding = Math.max(Math.ceil(diff * 0.35), 6);
    return [Math.max(0, Math.floor(min - padding)), Math.ceil(max + padding)];
  }, [daily]);

  const yDomainManagementWithdrawn = useMemo(() => {
    const vals = daily.map((d) => d.withdrawn).filter((v) => Number.isFinite(v) && v > 0);
    if (vals.length === 0) return [0, 1000];
    const max = Math.max(...vals);
    return [0, Math.ceil(max * 1.2)];
  }, [daily]);

  const yDomainUnifiedMoney = useMemo(() => {
    const vals = daily.map((d) => d.pending).filter((v) => Number.isFinite(v) && v > 0);
    if (vals.length === 0) return [0, 1000];
    const min = Math.min(...vals);
    const max = Math.max(...vals);
    if (min === max) {
      return [Math.max(0, Math.floor(min * 0.85)), Math.ceil(max * 1.15)];
    }
    const diff = max - min;
    const padding = Math.max(diff * 0.35, max * 0.04);
    return [Math.max(0, Math.floor(min - padding)), Math.ceil(max + padding)];
  }, [daily]);

  if (!daily.length) return null;

  const delta = currentPoint?.pendingDelta ?? 0;
  const pct = currentPoint?.pendingDeltaPct ?? 0;
  const isDown = delta < 0;

  return (
    <article className="chart-card evolution-unified-chart-card" style={{ marginTop: '16px' }}>
      <header className="evolution-header">
        <div>
          <div className="evolution-tag-row">
            <div className="evolution-tag blue">
              <TrendingUp size={13} />
              <span>Evolución Operativa · Gestión Diaria</span>
            </div>
            <div className="evolution-chart-type-pill">
              <button
                type="button"
                className={viewLayout === 'unified' ? 'active' : ''}
                onClick={() => setViewLayout('unified')}
                title="Ver 1 sola visual unificada con las dimensiones principales"
              >
                1 Sola Visual (Unificada)
              </button>
              <button
                type="button"
                className={viewLayout === 'three' ? 'active' : ''}
                onClick={() => setViewLayout('three')}
                title="Ver 3 visuales separadas: Dinero, Remisiones y Salidas"
              >
                3 Visuales (Dinero · Remisiones · Salidas)
              </button>
            </div>
          </div>
          <h2>
            {viewLayout === 'three'
              ? 'Gestión del Portafolio: Dinero, Remisiones y Salidas'
              : 'Visual Unificada: Dinero ($), Salidas ($) y Remisiones (#)'}
          </h2>
          <p>
            {viewLayout === 'three'
              ? 'Seguimiento visual independiente de los 3 pilares de la gestión: saldo en dinero pendiente, total de remisiones vivas y salidas facturadas.'
              : 'Gráfica integral con barras agrupadas de saldo en dinero pendiente, salidas facturadas y volumen de remisiones abiertas.'}
          </p>
        </div>

        {viewLayout === 'unified' ? (
          <div className="evolution-unified-metrics">
            <div className="evolution-unified-metric-item">
              <span className="evolution-kpi-label">Saldo Dinero ({currentPoint?.cutoff === currentCutoff ? 'Seleccionado' : 'Actual'})</span>
              <strong className="evolution-kpi-val text-blue">
                {compactCurrency.format(currentPoint?.pending || 0)}
              </strong>
              {delta !== 0 ? (
                <span className={`evolution-metric-badge-sub ${isDown ? 'green' : 'orange'}`}>
                  {isDown ? '▼ -' : '▲ +'}{compactCurrency.format(Math.abs(delta))} ({percent.format(Math.abs(pct))})
                </span>
              ) : (
                <span className="evolution-metric-badge-sub muted">Punto inicial</span>
              )}
            </div>
            <div className="evolution-unified-metric-sep" />
            <div className="evolution-unified-metric-item">
              <span className="evolution-kpi-label">Salidas Facturadas Hoy</span>
              <strong className="evolution-kpi-val text-green" style={{ color: '#15803d' }}>
                {compactCurrency.format(currentPoint?.withdrawn || 0)}
              </strong>
              <span className="evolution-metric-badge-sub green">
                {number.format(currentPoint?.withdrawnCount || 0)} rem. cerradas
              </span>
            </div>
            <div className="evolution-unified-metric-sep" />
            <div className="evolution-unified-metric-item">
              <span className="evolution-kpi-label">Remisiones Abiertas</span>
              <strong className="evolution-kpi-val text-purple">
                {number.format(currentPoint?.remissions || 0)} rem.
              </strong>
              <span className="evolution-metric-badge-sub muted">
                +{number.format(currentPoint?.newCount || 0)} / -{number.format(currentPoint?.withdrawnCount || 0)} hoy
              </span>
            </div>
          </div>
        ) : (
          <div className="evolution-table-hint" style={{ alignSelf: 'center' }}>
            <span>💡 3 visuales dedicadas · Haz clic en cualquier barra para enfocar ese corte</span>
          </div>
        )}
      </header>

      {viewLayout === 'three' ? (
        /* ══ MODO 3 VISUALES SEPARADAS ══════════════════════════════════════ */
        <div className="management-three-visuals-grid">
          {/* Visual 1: Dinero ($ Pendiente) */}
          <div className="management-sub-visual-card">
            <div className="management-sub-visual-top">
              <div className="management-sub-visual-title-row">
                <div className="management-sub-visual-icon blue">
                  <CircleDollarSign size={17} />
                </div>
                <div className="management-sub-visual-titles">
                  <h4>1. Dinero ($ Pendiente)</h4>
                  <span>Saldo activo por facturar</span>
                </div>
              </div>
              <div className="management-sub-visual-metric">
                <strong className="blue">{currency.format(currentPoint?.pending || 0)}</strong>
                {delta !== 0 ? (
                  <span className={isDown ? 'green' : 'orange'}>
                    {isDown ? '▼ -' : '▲ +'}{compactCurrency.format(Math.abs(delta))}
                  </span>
                ) : (
                  <span className="muted">Punto inicial</span>
                )}
              </div>
            </div>
            <div className="evolution-chart-wrap">
              <ResponsiveContainer width="100%" height={210}>
                <BarChart data={daily} margin={{ top: 22, right: 10, left: -10, bottom: 4 }}>
                  <CartesianGrid stroke="#ededf0" vertical={false} strokeDasharray="3 3" />
                  <XAxis
                    dataKey="cutoff"
                    tickFormatter={(val) => formatCutoff(val, { day: '2-digit', month: '2-digit', year: undefined })}
                    tickLine={false}
                    axisLine={{ stroke: '#e5e5ea' }}
                    tick={{ fontSize: 10.5, fill: '#636366' }}
                  />
                  <YAxis
                    domain={yDomainManagementValue}
                    tickFormatter={(val) => compactCurrency.format(val)}
                    tickLine={false}
                    axisLine={false}
                    width={60}
                    tick={{ fontSize: 10.5, fill: '#0071e3', fontWeight: 650 }}
                  />
                  <Tooltip content={<ManagementDineroTooltip />} />
                  <Bar dataKey="pending" name="Saldo en Dinero ($)" radius={[5, 5, 0, 0]} maxBarSize={38} cursor="pointer">
                    <LabelList
                      dataKey="pending"
                      position="top"
                      formatter={(val: any) => compactCurrency.format(Number(val))}
                      style={{ fontSize: '10px', fontWeight: 700, fill: '#0071e3' }}
                    />
                    {daily.map((entry) => (
                      <Cell
                        key={`mgmt-grid-money-${entry.cutoff}`}
                        fill={entry.cutoff === currentCutoff ? '#0071e3' : '#93c5fd'}
                        onClick={() => onSelectCutoff(entry.cutoff)}
                      />
                    ))}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
            <div className="management-sub-visual-footer">
              <span className="legend-badge blue">
                <span className="legend-indicator bar-indicator blue" />
                <b>Saldo en Dinero ($)</b>
              </span>
              <small style={{ color: '#8e8e93' }}>Toca para enfocar</small>
            </div>
          </div>

          {/* Visual 2: Total de Remisiones (# Abiertas) */}
          <div className="management-sub-visual-card">
            <div className="management-sub-visual-top">
              <div className="management-sub-visual-title-row">
                <div className="management-sub-visual-icon purple">
                  <FileText size={17} />
                </div>
                <div className="management-sub-visual-titles">
                  <h4>2. Total de Remisiones (#)</h4>
                  <span>Documentos abiertos</span>
                </div>
              </div>
              <div className="management-sub-visual-metric">
                <strong className="purple">{number.format(currentPoint?.remissions || 0)} rem.</strong>
                <span className="muted">
                  +{number.format(currentPoint?.newCount || 0)} / -{number.format(currentPoint?.withdrawnCount || 0)} hoy
                </span>
              </div>
            </div>
            <div className="evolution-chart-wrap">
              <ResponsiveContainer width="100%" height={210}>
                <BarChart data={daily} margin={{ top: 22, right: 10, left: -10, bottom: 4 }}>
                  <CartesianGrid stroke="#ededf0" vertical={false} strokeDasharray="3 3" />
                  <XAxis
                    dataKey="cutoff"
                    tickFormatter={(val) => formatCutoff(val, { day: '2-digit', month: '2-digit', year: undefined })}
                    tickLine={false}
                    axisLine={{ stroke: '#e5e5ea' }}
                    tick={{ fontSize: 10.5, fill: '#636366' }}
                  />
                  <YAxis
                    domain={yDomainManagementDocs}
                    tickFormatter={(val) => `${number.format(val)}`}
                    tickLine={false}
                    axisLine={false}
                    width={48}
                    tick={{ fontSize: 10.5, fill: '#7928ca', fontWeight: 650 }}
                  />
                  <Tooltip content={<ManagementRemisionesTooltip />} />
                  <Bar dataKey="remissions" name="Remisiones Abiertas (#)" radius={[5, 5, 0, 0]} maxBarSize={38} cursor="pointer">
                    <LabelList
                      dataKey="remissions"
                      position="top"
                      formatter={(val: any) => `${number.format(Number(val))} rem.`}
                      style={{ fontSize: '10px', fontWeight: 700, fill: '#7928ca' }}
                    />
                    {daily.map((entry) => (
                      <Cell
                        key={`mgmt-grid-docs-${entry.cutoff}`}
                        fill={entry.cutoff === currentCutoff ? '#7928ca' : '#d8b4fe'}
                        onClick={() => onSelectCutoff(entry.cutoff)}
                      />
                    ))}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
            <div className="management-sub-visual-footer">
              <span className="legend-badge purple">
                <span className="legend-indicator bar-indicator purple" />
                <b>Remisiones Abiertas (#)</b>
              </span>
              <small style={{ color: '#8e8e93' }}>Toca para enfocar</small>
            </div>
          </div>

          {/* Visual 3: Salidas Facturadas */}
          <div className="management-sub-visual-card">
            <div className="management-sub-visual-top">
              <div className="management-sub-visual-title-row">
                <div className="management-sub-visual-icon green">
                  <CheckCircle2 size={17} />
                </div>
                <div className="management-sub-visual-titles">
                  <h4>3. Salidas Facturadas</h4>
                  <span>Desmonte y cobro del día</span>
                </div>
              </div>
              <div className="management-sub-visual-metric">
                <strong className="green">{currency.format(currentPoint?.withdrawn || 0)}</strong>
                <span className="green">
                  {number.format(currentPoint?.withdrawnCount || 0)} rem. facturadas
                </span>
              </div>
            </div>
            <div className="evolution-chart-wrap">
              <ResponsiveContainer width="100%" height={210}>
                <BarChart data={daily} margin={{ top: 22, right: 10, left: -10, bottom: 4 }}>
                  <CartesianGrid stroke="#ededf0" vertical={false} strokeDasharray="3 3" />
                  <XAxis
                    dataKey="cutoff"
                    tickFormatter={(val) => formatCutoff(val, { day: '2-digit', month: '2-digit', year: undefined })}
                    tickLine={false}
                    axisLine={{ stroke: '#e5e5ea' }}
                    tick={{ fontSize: 10.5, fill: '#636366' }}
                  />
                  <YAxis
                    domain={yDomainManagementWithdrawn}
                    tickFormatter={(val) => compactCurrency.format(val)}
                    tickLine={false}
                    axisLine={false}
                    width={60}
                    tick={{ fontSize: 10.5, fill: '#16a34a', fontWeight: 650 }}
                  />
                  <Tooltip content={<ManagementSalidasTooltip />} />
                  <Bar dataKey="withdrawn" name="Salidas Facturadas ($)" radius={[5, 5, 0, 0]} maxBarSize={38} cursor="pointer">
                    <LabelList
                      dataKey="withdrawn"
                      position="top"
                      formatter={(val: any) => Number(val) > 0 ? compactCurrency.format(Number(val)) : '$0'}
                      style={{ fontSize: '10px', fontWeight: 700, fill: '#16a34a' }}
                    />
                    {daily.map((entry) => (
                      <Cell
                        key={`mgmt-grid-withdrawn-${entry.cutoff}`}
                        fill={entry.cutoff === currentCutoff ? '#16a34a' : '#86efac'}
                        onClick={() => onSelectCutoff(entry.cutoff)}
                      />
                    ))}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            </div>
            <div className="management-sub-visual-footer">
              <span className="legend-badge green">
                <span className="legend-indicator bar-indicator green" />
                <b>Salidas Facturadas ($)</b>
              </span>
              <small style={{ color: '#8e8e93' }}>Toca para enfocar</small>
            </div>
          </div>
        </div>
      ) : (
        /* ══ MODO 1 SOLA VISUAL UNIFICADA (3 en 1) ══════════════════════════ */
        <>
          <div style={{ display: 'flex', justifyContent: 'flex-end', marginTop: '6px', marginBottom: '-6px' }}>
            <div className="evolution-chart-type-pill">
              <button
                type="button"
                className={chartMode === 'both' ? 'active' : ''}
                onClick={() => setChartMode('both')}
                title="Ver 2 barras agrupadas: Dinero ($) y Remisiones (#)"
              >
                Ambas Barras ($ y #)
              </button>
              <button
                type="button"
                className={chartMode === 'all' ? 'active' : ''}
                onClick={() => setChartMode('all')}
                title="Ver las 3 métricas agrupadas: Dinero ($), Salidas ($) y Remisiones (#)"
              >
                Todas (3 en 1)
              </button>
              <button
                type="button"
                className={chartMode === 'money' ? 'active' : ''}
                onClick={() => setChartMode('money')}
                title="Ver solo barra de Saldo en Dinero ($)"
              >
                Solo Dinero ($)
              </button>
              <button
                type="button"
                className={chartMode === 'withdrawn' ? 'active' : ''}
                onClick={() => setChartMode('withdrawn')}
                title="Ver solo barra de Salidas Facturadas ($)"
              >
                Solo Salidas ($)
              </button>
              <button
                type="button"
                className={chartMode === 'docs' ? 'active' : ''}
                onClick={() => setChartMode('docs')}
                title="Ver solo barra de Remisiones (#)"
              >
                Solo Remisiones (#)
              </button>
            </div>
          </div>

          <div className="evolution-chart-wrap">
            <ResponsiveContainer width="100%" height={290}>
              <BarChart
                data={daily}
                margin={{ top: 28, right: 32, left: 10, bottom: 4 }}
                barGap={6}
                barCategoryGap="22%"
              >
                <CartesianGrid stroke="#ededf0" vertical={false} strokeDasharray="3 3" />
                <XAxis
                  dataKey="cutoff"
                  tickFormatter={(val) => formatCutoff(val, { day: '2-digit', month: '2-digit', year: undefined })}
                  tickLine={false}
                  axisLine={{ stroke: '#e5e5ea' }}
                  tick={{ fontSize: 11, fill: '#636366' }}
                />

                {(chartMode === 'both' || chartMode === 'all' || chartMode === 'money' || chartMode === 'withdrawn') && (
                  <YAxis
                    yAxisId="moneyAxis"
                    orientation="left"
                    domain={chartMode === 'money' || chartMode === 'both' ? yDomainManagementValue : chartMode === 'withdrawn' ? yDomainManagementWithdrawn : yDomainUnifiedMoney}
                    tickFormatter={(val) => compactCurrency.format(val)}
                    tickLine={false}
                    axisLine={false}
                    width={76}
                    tick={{ fontSize: 11, fill: '#0071e3', fontWeight: 650 }}
                  />
                )}

                {(chartMode === 'both' || chartMode === 'all' || chartMode === 'docs') && (
                  <YAxis
                    yAxisId="docsAxis"
                    orientation={chartMode === 'both' || chartMode === 'all' ? 'right' : 'left'}
                    domain={yDomainManagementDocs}
                    tickFormatter={(val) => `${number.format(val)} rem.`}
                    tickLine={false}
                    axisLine={false}
                    width={72}
                    tick={{ fontSize: 11, fill: '#7928ca', fontWeight: 650 }}
                  />
                )}

                <Tooltip content={<ManagementUnifiedTooltip />} />

                {(chartMode === 'both' || chartMode === 'all' || chartMode === 'money') && (
                  <Bar
                    yAxisId="moneyAxis"
                    dataKey="pending"
                    name="Saldo en Dinero ($)"
                    radius={[6, 6, 0, 0]}
                    maxBarSize={38}
                    cursor="pointer"
                  >
                    <LabelList
                      dataKey="pending"
                      position="top"
                      formatter={(val: any) => compactCurrency.format(Number(val))}
                      style={{ fontSize: '10px', fontWeight: 700, fill: '#0071e3' }}
                    />
                    {daily.map((entry) => (
                      <Cell
                        key={`mgmt-uni-money-${entry.cutoff}`}
                        fill={entry.cutoff === currentCutoff ? '#0071e3' : '#8ac2ff'}
                        onClick={() => onSelectCutoff(entry.cutoff)}
                      />
                    ))}
                  </Bar>
                )}

                {(chartMode === 'all' || chartMode === 'withdrawn') && (
                  <Bar
                    yAxisId="moneyAxis"
                    dataKey="withdrawn"
                    name="Salidas Facturadas ($)"
                    radius={[6, 6, 0, 0]}
                    maxBarSize={38}
                    cursor="pointer"
                  >
                    <LabelList
                      dataKey="withdrawn"
                      position="top"
                      formatter={(val: any) => Number(val) > 0 ? compactCurrency.format(Number(val)) : ''}
                      style={{ fontSize: '10px', fontWeight: 700, fill: '#16a34a' }}
                    />
                    {daily.map((entry) => (
                      <Cell
                        key={`mgmt-uni-withdrawn-${entry.cutoff}`}
                        fill={entry.cutoff === currentCutoff ? '#16a34a' : '#86efac'}
                        onClick={() => onSelectCutoff(entry.cutoff)}
                      />
                    ))}
                  </Bar>
                )}

                {(chartMode === 'both' || chartMode === 'all' || chartMode === 'docs') && (
                  <Bar
                    yAxisId="docsAxis"
                    dataKey="remissions"
                    name="Remisiones Abiertas (#)"
                    radius={[6, 6, 0, 0]}
                    maxBarSize={38}
                    cursor="pointer"
                  >
                    <LabelList
                      dataKey="remissions"
                      position="top"
                      formatter={(val: any) => `${number.format(Number(val))} rem.`}
                      style={{ fontSize: '10px', fontWeight: 750, fill: '#7928ca' }}
                    />
                    {daily.map((entry) => (
                      <Cell
                        key={`mgmt-uni-docs-${entry.cutoff}`}
                        fill={entry.cutoff === currentCutoff ? '#7928ca' : '#cbb2f5'}
                        onClick={() => onSelectCutoff(entry.cutoff)}
                      />
                    ))}
                  </Bar>
                )}
              </BarChart>
            </ResponsiveContainer>
          </div>

          <div className="evolution-unified-footer">
            <div className="evolution-footer-legend">
              {(chartMode === 'both' || chartMode === 'all' || chartMode === 'money') && (
                <span className="legend-badge blue">
                  <span className="legend-indicator bar-indicator blue" />
                  <b>Saldo en Dinero ($)</b>: Barra azul (Eje Izquierdo)
                </span>
              )}
              {(chartMode === 'all' || chartMode === 'withdrawn') && (
                <span className="legend-badge green">
                  <span className="legend-indicator bar-indicator green" />
                  <b>Salidas Facturadas ($)</b>: Barra verde (Eje Izquierdo)
                </span>
              )}
              {(chartMode === 'both' || chartMode === 'all' || chartMode === 'docs') && (
                <span className="legend-badge purple">
                  <span className="legend-indicator bar-indicator purple" />
                  <b>Remisiones Abiertas (#)</b>: Barra morada (Eje Derecho)
                </span>
              )}
            </div>
            <div className="evolution-footer-hint">
              <span>💡 Haz clic en cualquier barra para enfocar ese día en el tablero de gestión</span>
            </div>
          </div>
        </>
      )}
    </article>
  );
}

function ChartCard({
  title,
  subtitle,
  children,
  className = '',
  action,
}: {
  title: string;
  subtitle: string;
  children: React.ReactNode;
  className?: string;
  action?: React.ReactNode;
}) {
  return (
    <article className={`chart-card ${className}`}>
      <header>
        <div>
          <h2>{title}</h2>
          <p>{subtitle}</p>
        </div>
        {action}
      </header>
      {children}
    </article>
  );
}

function DailyStat({
  label,
  value,
  sub,
  tone = '',
  onClick,
  clickable = false,
}: {
  label: string;
  value: string;
  sub?: string;
  tone?: string;
  onClick?: () => void;
  clickable?: boolean;
}) {
  return (
    <div
      className={`daily-stat ${tone} ${clickable ? 'clickable' : ''}`}
      onClick={onClick}
      role={clickable ? 'button' : undefined}
      tabIndex={clickable ? 0 : undefined}
    >
      <span>{label}</span>
      <strong>{value}</strong>
      {sub && <small style={{ fontSize: '9.5px', color: 'var(--muted)', marginTop: '2px', display: 'block' }}>{sub}</small>}
    </div>
  );
}

function DetailRow({
  record,
  isWithdrawn = false,
  isNew = false,
  onSelectDirector,
  onSelectEmployee,
  onSelectAge,
  onSelectAmount,
  onSelectStatus,
  onSelectCompany,
}: {
  record: Remision;
  isWithdrawn?: boolean;
  isNew?: boolean;
  onSelectDirector?: (director: string) => void;
  onSelectEmployee?: (employee: string) => void;
  onSelectAge?: (age: string) => void;
  onSelectAmount?: (amount: string) => void;
  onSelectStatus?: (status: string) => void;
  onSelectCompany?: (company: string) => void;
}) {
  const isOverdue = record.age > 30;
  const isPriority = record.age > 15 && record.age <= 30;
  return (
    <tr className={isWithdrawn ? 'row-withdrawn' : ''}>
      <td>
        <button
          type="button"
          className="cell-touch-btn text-left"
          onClick={() => onSelectCompany?.(record.company)}
          title={`Toca para buscar cliente "${record.company}"`}
        >
          <strong className="cell-company">{record.company || 'Sin empresa'}</strong>
          <small className="cell-nit">NIT {record.nit || '—'}</small>
        </button>
      </td>
      <td>
        <button
          type="button"
          className="cell-touch-btn text-left"
          onClick={() => onSelectDirector?.(record.director)}
          title={`Toca para filtrar por director "${record.director}"`}
        >
          <span className="cell-director">{record.director || 'Sin asignar'}</span>
        </button>
      </td>
      <td>
        <button
          type="button"
          className="cell-touch-btn text-left"
          onClick={() => onSelectEmployee?.(record.employee)}
          title={`Toca para filtrar por comercial "${record.employee}"`}
        >
          <span className="cell-employee">{record.employee}</span>
        </button>
      </td>
      <td>
        <strong className="cell-doc">
          {record.document || '—'}
          {isNew && <span className="new-badge">Nueva</span>}
        </strong>
      </td>
      <td>
        <span className="cell-order">{record.order || '—'}</span>
      </td>
      <td>{formatCutoff(record.issuedAt)}</td>
      <td className="numeric">
        <button
          type="button"
          className="cell-touch-btn text-right"
          onClick={() => onSelectAge?.(record.daysStatus)}
          title={`Toca para filtrar por rango "${record.daysStatus}"`}
        >
          <span className={`days-chip ${isOverdue ? 'danger' : isPriority ? 'warning' : 'ok'}`}>
            {record.age} d
          </span>
          <small className="days-range-sub">{record.daysStatus}</small>
        </button>
      </td>
      <td className="numeric">
        <button
          type="button"
          className="cell-touch-btn text-right"
          onClick={() => onSelectAmount?.(record.amountStatus)}
          title={`Toca para filtrar por monto "${record.amountStatus}"`}
        >
          <strong className="cell-total">{currency.format(record.total)}</strong>
          <span className={`amount-chip ${record.total >= 5_000_000 ? 'high' : record.total >= 1_000_000 ? 'medium' : 'low'}`}>
            {record.amountStatus}
          </span>
        </button>
      </td>
      <td>
        {isWithdrawn ? (
          <span className="status-pill normal">Facturada / Retirada</span>
        ) : (
          <button
            type="button"
            className="cell-touch-btn"
            onClick={() => onSelectStatus?.(record.alert)}
            title={`Toca para filtrar por estado "${record.alert}"`}
          >
            <span className={`status-pill ${statusClass(record.alert)}`}>{record.alert}</span>
          </button>
        )}
      </td>
    </tr>
  );
}



function CurrencyTooltip({ active, payload, label }: { active?: boolean; payload?: Array<{ value?: number; name?: string; color?: string }>; label?: string }) {
  if (!active || !payload?.length) return null;
  const isDate = Boolean(label && String(label).match(/^\d{4}-/));
  return (
    <div className="chart-tooltip">
      <strong>{label ? (isDate ? formatCutoff(label) : label) : ''}</strong>
      {payload.map((item) => (
        <span key={item.name}>
          <i style={{ background: item.color }} />
          {item.name}: <b>{currency.format(Number(item.value || 0))}</b>
        </span>
      ))}
      {!isDate && label && (
        <small style={{ display: 'block', fontSize: '10px', color: '#7928ca', marginTop: '4px', borderTop: '1px solid rgba(121,40,202,0.12)', paddingTop: '3px', fontWeight: 600 }}>
          Toca para filtrar por este comercial
        </small>
      )}
    </div>
  );
}

function initials(name: string): string {
  return name.split(/\s+/).filter(Boolean).slice(0, 2).map((part) => part[0]).join('').toUpperCase();
}

function statusClass(alert: Remision['alert']): string {
  if (alert === 'Crítico · Alto valor' || (alert as string) === 'Vencida · Alto valor') return 'critical-high';
  if (alert === 'Crítico' || (alert as string) === 'Vencida') return 'critical';
  if (alert === 'Gestión comercial · Alto valor' || (alert as string) === 'Por vencer · Alto valor') return 'commercial-high';
  if (alert === 'Gestión comercial' || (alert as string) === 'Por vencer') return 'commercial';
  if (alert === 'Al día · Alto valor') return 'normal-high';
  return 'normal';
}

export default App;
