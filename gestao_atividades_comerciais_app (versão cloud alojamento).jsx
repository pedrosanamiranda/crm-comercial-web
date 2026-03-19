import React, { useEffect, useMemo, useState } from "react";
import { initializeApp } from "firebase/app";
import {
  getAuth,
  onAuthStateChanged,
  signInWithEmailAndPassword,
  signOut,
} from "firebase/auth";
import {
  addDoc,
  collection,
  getFirestore,
  onSnapshot,
  orderBy,
  query,
  serverTimestamp,
  deleteDoc,
  doc,
} from "firebase/firestore";
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs";
import { motion } from "framer-motion";
import {
  Download,
  FileSpreadsheet,
  Filter,
  LineChart,
  Loader2,
  LogOut,
  Save,
  Search,
  Shield,
  Trash2,
  UserCircle2,
} from "lucide-react";
import * as XLSX from "xlsx";
import {
  Bar,
  BarChart,
  CartesianGrid,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from "recharts";

/**
 * FIREBASE SETUP
 * Substitua pelos dados do seu projeto Firebase.
 * A inicialização com initializeApp, getAuth e getFirestore segue a abordagem modular oficial da Firebase. ([firebase.google.com](https://firebase.google.com/docs/firestore/manage-data/add-data?utm_source=chatgpt.com))
 */
const firebaseConfig = {
  apiKey: "AIzaSyAlXpQnDkyAXUao0eXIpj86zezmLjT9ye4",
  authDomain: "crmkk-c0b2c.firebaseapp.com",
  projectId: "crmkk-c0b2c",
  storageBucket: "crmkk-c0b2c.firebasestorage.app",
  messagingSenderId: "438137688541",
  appId: "1:438137688541:web:d5d865e308d404d553e634",
};

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);
const registosRef = collection(db, "registos");

const MANAGERS = {
  "Pedro Pereira": [
    "FERNANDO BARROS",
    "CARLOS BASTOS",
    "NUNO OLIVEIRA",
    "BRUNO FIGUEIREDO",
    "RENATO SOUSA",
    "JOÃO PEDRO",
    "RICARDO BARROSO",
    "MÁRCIO RAPOSO",
    "VÍTOR SANTOS",
  ],
  "Pedro Miranda": [
    "FRANCISCO CARDEAL",
    "JOÃO CHICÓRIA",
    "BRUNO MACIEL",
    "HÉLDER OLIVEIRA",
    "CELESTINO GOMES",
    "JOÃO AMORIM",
    "RICARDO BARROS",
  ],
  "Bruno Canhoto": [
    "ANTÓNIO GONÇALVES",
    "JORGE SEQUEIRA",
    "NUNO MALHO",
    "BRUNO NASCIMENTO",
    "RODRIGO DOMINGOS",
    "MIGUEL BORLIDO",
    "FREDERICO ROCHA",
  ],
};

const ACTIVITY_TYPES = [
  "Meeting",
  "Mini-meeting",
  "Visita a obra",
  "Acompanhamento a obra",
  "Demonstração em obra",
  "Formação a cliente",
  "Seminário técnico",
  "Proposta enviada",
  "Follow-up",
  "Outros",
];

const STATUS_OPTIONS = [
  "Planeado",
  "Realizado",
  "Adiado",
  "Cancelado",
  "Sem resposta",
  "Ganho",
  "Perdido",
  "Em negociação",
];

const PIPELINE_STATUSES = ["Ganho", "Perdido", "Em negociação"];

const USER_ROLES = {
  "admin@empresa.pt": { nome: "Administrador Comercial", role: "admin", areaManager: "", consultor: "" },
  "pedro.pereira@empresa.pt": { nome: "Pedro Pereira", role: "manager", areaManager: "Pedro Pereira", consultor: "" },
  "pedro.miranda@empresa.pt": { nome: "Pedro Miranda", role: "manager", areaManager: "Pedro Miranda", consultor: "" },
  "bruno.canhoto@empresa.pt": { nome: "Bruno Canhoto", role: "manager", areaManager: "Bruno Canhoto", consultor: "" },
  "fernando.barros@empresa.pt": { nome: "FERNANDO BARROS", role: "consultor", areaManager: "Pedro Pereira", consultor: "FERNANDO BARROS" },
  "carlos.bastos@empresa.pt": { nome: "CARLOS BASTOS", role: "consultor", areaManager: "Pedro Pereira", consultor: "CARLOS BASTOS" },
  "nuno.oliveira@empresa.pt": { nome: "NUNO OLIVEIRA", role: "consultor", areaManager: "Pedro Pereira", consultor: "NUNO OLIVEIRA" },
  "bruno.figueiredo@empresa.pt": { nome: "BRUNO FIGUEIREDO", role: "consultor", areaManager: "Pedro Pereira", consultor: "BRUNO FIGUEIREDO" },
  "renato.sousa@empresa.pt": { nome: "RENATO SOUSA", role: "consultor", areaManager: "Pedro Pereira", consultor: "RENATO SOUSA" },
  "joao.pedro@empresa.pt": { nome: "JOÃO PEDRO", role: "consultor", areaManager: "Pedro Pereira", consultor: "JOÃO PEDRO" },
  "ricardo.barroso@empresa.pt": { nome: "RICARDO BARROSO", role: "consultor", areaManager: "Pedro Pereira", consultor: "RICARDO BARROSO" },
  "marcio.raposo@empresa.pt": { nome: "MÁRCIO RAPOSO", role: "consultor", areaManager: "Pedro Pereira", consultor: "MÁRCIO RAPOSO" },
  "vitor.santos@empresa.pt": { nome: "VÍTOR SANTOS", role: "consultor", areaManager: "Pedro Pereira", consultor: "VÍTOR SANTOS" },
  "francisco.cardeal@empresa.pt": { nome: "FRANCISCO CARDEAL", role: "consultor", areaManager: "Pedro Miranda", consultor: "FRANCISCO CARDEAL" },
  "joao.chicoria@empresa.pt": { nome: "JOÃO CHICÓRIA", role: "consultor", areaManager: "Pedro Miranda", consultor: "JOÃO CHICÓRIA" },
  "bruno.maciel@empresa.pt": { nome: "BRUNO MACIEL", role: "consultor", areaManager: "Pedro Miranda", consultor: "BRUNO MACIEL" },
  "helder.oliveira@empresa.pt": { nome: "HÉLDER OLIVEIRA", role: "consultor", areaManager: "Pedro Miranda", consultor: "HÉLDER OLIVEIRA" },
  "celestino.gomes@empresa.pt": { nome: "CELESTINO GOMES", role: "consultor", areaManager: "Pedro Miranda", consultor: "CELESTINO GOMES" },
  "joao.amorim@empresa.pt": { nome: "JOÃO AMORIM", role: "consultor", areaManager: "Pedro Miranda", consultor: "JOÃO AMORIM" },
  "ricardo.barros@empresa.pt": { nome: "RICARDO BARROS", role: "consultor", areaManager: "Pedro Miranda", consultor: "RICARDO BARROS" },
  "antonio.goncalves@empresa.pt": { nome: "ANTÓNIO GONÇALVES", role: "consultor", areaManager: "Bruno Canhoto", consultor: "ANTÓNIO GONÇALVES" },
  "jorge.sequeira@empresa.pt": { nome: "JORGE SEQUEIRA", role: "consultor", areaManager: "Bruno Canhoto", consultor: "JORGE SEQUEIRA" },
  "nuno.malho@empresa.pt": { nome: "NUNO MALHO", role: "consultor", areaManager: "Bruno Canhoto", consultor: "NUNO MALHO" },
  "bruno.nascimento@empresa.pt": { nome: "BRUNO NASCIMENTO", role: "consultor", areaManager: "Bruno Canhoto", consultor: "BRUNO NASCIMENTO" },
  "rodrigo.domingos@empresa.pt": { nome: "RODRIGO DOMINGOS", role: "consultor", areaManager: "Bruno Canhoto", consultor: "RODRIGO DOMINGOS" },
  "miguel.borlido@empresa.pt": { nome: "MIGUEL BORLIDO", role: "consultor", areaManager: "Bruno Canhoto", consultor: "MIGUEL BORLIDO" },
  "frederico.rocha@empresa.pt": { nome: "FREDERICO ROCHA", role: "consultor", areaManager: "Bruno Canhoto", consultor: "FREDERICO ROCHA" },
};

const initialForm = {
  areaManager: "",
  consultor: "",
  clienteConta: "",
  projetoObra: "",
  dataAtividade: new Date().toISOString().slice(0, 10),
  tipoAtividade: "",
  subtipoTema: "",
  numeroParticipantes: 0,
  estadoResultado: "",
  valorPotencial: 0,
  observacoes: "",
};

function currency(value) {
  return new Intl.NumberFormat("pt-PT", {
    style: "currency",
    currency: "EUR",
    maximumFractionDigits: 0,
  }).format(Number(value || 0));
}

function formatDateTime(value) {
  if (!value) return "-";
  const date = value?.toDate ? value.toDate() : new Date(value);
  return new Intl.DateTimeFormat("pt-PT", { dateStyle: "short", timeStyle: "short" }).format(date);
}

function formatDateOnly(value) {
  if (!value) return "-";
  return new Intl.DateTimeFormat("pt-PT", { dateStyle: "short" }).format(new Date(value));
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

function enrichUser(firebaseUser) {
  if (!firebaseUser?.email) return null;
  const mapped = USER_ROLES[firebaseUser.email.toLowerCase()];
  if (!mapped) {
    return {
      uid: firebaseUser.uid,
      email: firebaseUser.email,
      nome: firebaseUser.displayName || firebaseUser.email,
      role: "consultor",
      areaManager: "",
      consultor: firebaseUser.displayName || firebaseUser.email,
    };
  }
  return {
    uid: firebaseUser.uid,
    email: firebaseUser.email,
    ...mapped,
  };
}

function canViewRecord(user, record) {
  if (!user) return false;
  if (user.role === "admin" || user.role === "manager") return true;
  return record.consultor === user.consultor || record.ownerUid === user.uid;
}

function LoginScreen() {
  const [email, setEmail] = useState("admin@empresa.pt");
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [loading, setLoading] = useState(false);

  const handleLogin = async () => {
    try {
      setLoading(true);
      setError("");
      await signInWithEmailAndPassword(auth, email, password);
    } catch (err) {
      setError("Falha no login. Verifique email, password e configuração do Firebase Auth.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-950 px-4 py-10 text-slate-50">
      <div className="mx-auto grid max-w-6xl gap-8 lg:grid-cols-2">
        <motion.div initial={{ opacity: 0, x: -20 }} animate={{ opacity: 1, x: 0 }} className="flex items-center">
          <div>
            <div className="mb-4 inline-flex rounded-full border border-white/10 bg-white/5 px-4 py-2 text-sm text-slate-300">
              Firebase Auth + Firestore em tempo quase real
            </div>
            <h1 className="text-4xl font-bold leading-tight md:text-5xl">
              CRM comercial com cloud real, sessões persistentes e pipeline visual.
            </h1>
            <p className="mt-4 max-w-xl text-slate-300">
              O login usa Firebase Authentication e os registos vivem na coleção <span className="font-semibold">registos</span> do Cloud Firestore.
            </p>
          </div>
        </motion.div>

        <motion.div initial={{ opacity: 0, x: 20 }} animate={{ opacity: 1, x: 0 }}>
          <Card className="rounded-[2rem] border-0 bg-white text-slate-900 shadow-2xl">
            <CardHeader>
              <CardTitle className="text-2xl">Entrar</CardTitle>
              <p className="text-sm text-slate-500">A sessão persiste com o estado do Firebase Auth.</p>
            </CardHeader>
            <CardContent className="space-y-4">
              <div className="space-y-2">
                <Label>Email</Label>
                <Input className="rounded-2xl" value={email} onChange={(e) => setEmail(e.target.value)} />
              </div>
              <div className="space-y-2">
                <Label>Password</Label>
                <Input className="rounded-2xl" type="password" value={password} onChange={(e) => setPassword(e.target.value)} />
              </div>
              {error ? <p className="text-sm text-red-500">{error}</p> : null}
              <Button className="w-full rounded-2xl" onClick={handleLogin} disabled={loading}>
                {loading ? <Loader2 className="mr-2 h-4 w-4 animate-spin" /> : null}
                Login
              </Button>
              <div className="rounded-2xl bg-slate-50 p-4 text-sm text-slate-600">
                <p className="font-semibold text-slate-800">Antes de testar</p>
                <p className="mt-2">Crie estes utilizadores no Firebase Authentication.</p>
                <p>Ex.: admin@empresa.pt, pedro.pereira@empresa.pt, fernando.barros@empresa.pt</p>
              </div>
            </CardContent>
          </Card>
        </motion.div>
      </div>
    </div>
  );
}

export default function GestaoAtividadesComerciaisApp() {
  const [currentUser, setCurrentUser] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [records, setRecords] = useState([]);
  const [dataLoading, setDataLoading] = useState(false);
  const [form, setForm] = useState(initialForm);
  const [errors, setErrors] = useState({});
  const [search, setSearch] = useState("");
  const [saving, setSaving] = useState(false);
  const [filters, setFilters] = useState({ areaManager: "all", consultor: "all", estadoResultado: "all" });

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (firebaseUser) => {
      setCurrentUser(enrichUser(firebaseUser));
      setAuthLoading(false);
    });
    return () => unsubscribe();
  }, []);

  useEffect(() => {
    if (!currentUser) {
      setRecords([]);
      return;
    }

    setDataLoading(true);
    const q = query(registosRef, orderBy("createdAt", "desc"));

    /**
     * onSnapshot fornece atualização em tempo real para mudanças na coleção. ([firebase.google.com](https://firebase.google.com/docs/firestore/query-data/get-data?utm_source=chatgpt.com))
     */
    const unsubscribe = onSnapshot(
      q,
      (snapshot) => {
        const items = snapshot.docs.map((item) => ({ id: item.id, ...item.data() }));
        setRecords(items);
        setDataLoading(false);
      },
      () => setDataLoading(false)
    );

    return () => unsubscribe();
  }, [currentUser]);

  useEffect(() => {
    if (!currentUser) return;
    if (currentUser.role === "consultor") {
      setForm((prev) => ({
        ...prev,
        areaManager: currentUser.areaManager,
        consultor: currentUser.consultor,
      }));
      setFilters({
        areaManager: currentUser.areaManager || "all",
        consultor: currentUser.consultor || "all",
        estadoResultado: "all",
      });
    }
  }, [currentUser]);

  const visibleRecords = useMemo(() => records.filter((record) => canViewRecord(currentUser, record)), [records, currentUser]);

  const consultoresDisponiveis = useMemo(() => {
    if (currentUser?.role === "consultor") return [currentUser.consultor];
    return form.areaManager ? MANAGERS[form.areaManager] ?? [] : [];
  }, [form.areaManager, currentUser]);

  const consultoresFiltro = useMemo(() => {
    const base = filters.areaManager !== "all"
      ? visibleRecords.filter((record) => record.areaManager === filters.areaManager)
      : visibleRecords;
    return Array.from(new Set(base.map((record) => record.consultor))).sort((a, b) => a.localeCompare(b, "pt"));
  }, [visibleRecords, filters.areaManager]);

  const filteredRecords = useMemo(() => {
    const queryText = search.trim().toLowerCase();

    return [...visibleRecords]
      .filter((record) => (filters.areaManager === "all" ? true : record.areaManager === filters.areaManager))
      .filter((record) => (filters.consultor === "all" ? true : record.consultor === filters.consultor))
      .filter((record) => (filters.estadoResultado === "all" ? true : record.estadoResultado === filters.estadoResultado))
      .filter((record) => {
        if (!queryText) return true;
        const haystack = [
          record.areaManager,
          record.consultor,
          record.clienteConta,
          record.projetoObra,
          record.tipoAtividade,
          record.subtipoTema,
          record.estadoResultado,
          record.observacoes,
          record.dataAtividade,
          record.ownerEmail,
        ].join(" ").toLowerCase();
        return haystack.includes(queryText);
      });
  }, [visibleRecords, filters, search]);

  const kpis = useMemo(() => {
    return filteredRecords.reduce((acc, record) => {
      acc.totalRegistos += 1;
      acc.valorTotal += Number(record.valorPotencial || 0);
      return acc;
    }, { totalRegistos: 0, valorTotal: 0 });
  }, [filteredRecords]);

  const pipelineData = useMemo(() => {
    return PIPELINE_STATUSES.map((status) => {
      const rows = filteredRecords.filter((record) => record.estadoResultado === status);
      return {
        estado: status,
        valor: rows.reduce((sum, record) => sum + Number(record.valorPotencial || 0), 0),
        registos: rows.length,
      };
    });
  }, [filteredRecords]);

  const handleChange = (field, value) => {
    setForm((prev) => ({ ...prev, [field]: value }));
    setErrors((prev) => ({ ...prev, [field]: undefined }));
  };

  const handleManagerChange = (value) => {
    setForm((prev) => ({
      ...prev,
      areaManager: value,
      consultor: currentUser?.role === "consultor" ? currentUser.consultor : "",
    }));
    setErrors((prev) => ({ ...prev, areaManager: undefined, consultor: undefined }));
  };

  const validate = () => {
    const nextErrors = {};
    if (!form.areaManager) nextErrors.areaManager = "Selecione um Área Manager.";
    if (!form.consultor) nextErrors.consultor = "Selecione um Consultor.";
    if (!form.clienteConta.trim()) nextErrors.clienteConta = "Cliente / Conta é obrigatório.";
    if (!form.dataAtividade) nextErrors.dataAtividade = "A data da atividade é obrigatória.";
    if (!form.tipoAtividade) nextErrors.tipoAtividade = "Selecione o tipo de atividade.";
    if (!form.subtipoTema.trim()) nextErrors.subtipoTema = "Subtipo / Tema é obrigatório.";
    if (!Number.isInteger(Number(form.numeroParticipantes)) || Number(form.numeroParticipantes) < 0) nextErrors.numeroParticipantes = "Indique um inteiro ≥ 0.";
    if (!form.estadoResultado) nextErrors.estadoResultado = "Selecione o estado / resultado.";
    if (!Number.isInteger(Number(form.valorPotencial)) || Number(form.valorPotencial) < 0) nextErrors.valorPotencial = "Indique um inteiro ≥ 0.";
    setErrors(nextErrors);
    return Object.keys(nextErrors).length === 0;
  };

  const saveRecord = async () => {
    if (!validate() || !currentUser) return;

    try {
      setSaving(true);
      await addDoc(registosRef, {
        collection: "registos",
        areaManager: form.areaManager,
        consultor: form.consultor,
        clienteConta: form.clienteConta.trim(),
        projetoObra: form.projetoObra.trim(),
        dataAtividade: form.dataAtividade,
        tipoAtividade: form.tipoAtividade,
        subtipoTema: form.subtipoTema.trim(),
        numeroParticipantes: parseInt(form.numeroParticipantes, 10) || 0,
        estadoResultado: form.estadoResultado,
        valorPotencial: parseInt(form.valorPotencial, 10) || 0,
        observacoes: form.observacoes.trim(),
        ownerUid: currentUser.uid,
        ownerEmail: currentUser.email,
        createdAt: serverTimestamp(),
      });

      setForm({
        ...initialForm,
        dataAtividade: new Date().toISOString().slice(0, 10),
        areaManager: currentUser.role === "consultor" ? currentUser.areaManager : "",
        consultor: currentUser.role === "consultor" ? currentUser.consultor : "",
      });
      setErrors({});
    } finally {
      setSaving(false);
    }
  };

  const removeRecord = async (record) => {
    if (!record || !canViewRecord(currentUser, record)) return;
    await deleteDoc(doc(db, "registos", record.id));
  };

  const exportRows = filteredRecords.map((r) => ({
    Coleção: r.collection,
    "Data de Criação": formatDateTime(r.createdAt),
    "Data da Atividade": formatDateOnly(r.dataAtividade),
    "Área Manager": r.areaManager,
    Consultor: r.consultor,
    "Cliente / Conta": r.clienteConta,
    "Projeto / Obra": r.projetoObra,
    "Tipo de atividade": r.tipoAtividade,
    "Subtipo / Tema": r.subtipoTema,
    "Número de participantes": r.numeroParticipantes,
    "Estado / Resultado": r.estadoResultado,
    "Valor potencial (€)": r.valorPotencial,
    Observações: r.observacoes,
    "Owner email": r.ownerEmail,
  }));

  const exportToCSV = () => {
    const worksheet = XLSX.utils.json_to_sheet(exportRows);
    const csv = XLSX.utils.sheet_to_csv(worksheet);
    downloadBlob(new Blob([csv], { type: "text/csv;charset=utf-8;" }), "atividades-comerciais.csv");
  };

  const exportToXLSX = () => {
    const worksheet = XLSX.utils.json_to_sheet(exportRows);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Registos");
    XLSX.writeFile(workbook, "atividades-comerciais.xlsx");
  };

  if (authLoading) {
    return <div className="flex min-h-screen items-center justify-center gap-3 text-slate-600"><Loader2 className="h-5 w-5 animate-spin" /> A validar sessão...</div>;
  }

  if (!currentUser) return <LoginScreen />;

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900">
      <div className="mx-auto max-w-7xl p-4 md:p-8">
        <motion.div initial={{ opacity: 0, y: 12 }} animate={{ opacity: 1, y: 0 }} className="mb-8 grid gap-4 lg:grid-cols-[1.1fr_0.9fr]">
          <Card className="rounded-3xl border-0 shadow-lg">
            <CardHeader>
              <div className="flex flex-col gap-4 md:flex-row md:items-center md:justify-between">
                <div>
                  <CardTitle className="text-2xl font-bold">Gestão de Atividades Comerciais</CardTitle>
                  <p className="text-sm text-slate-500">Cloud Firestore, pesquisa global, filtros combináveis e dashboard.</p>
                </div>
                <div className="flex items-center gap-3 rounded-2xl bg-slate-100 px-4 py-3 text-sm">
                  <UserCircle2 className="h-5 w-5" />
                  <div>
                    <p className="font-semibold">{currentUser.nome}</p>
                    <p className="text-slate-500">{currentUser.role.toUpperCase()} · {currentUser.email}</p>
                  </div>
                </div>
              </div>
            </CardHeader>
          </Card>

          <Card className="rounded-3xl border-0 shadow-lg">
            <CardContent className="flex h-full items-center justify-between gap-4 p-6">
              <div>
                <p className="text-sm text-slate-500">Base de dados online</p>
                <p className="text-lg font-semibold">Coleção registos</p>
                <p className="text-sm text-slate-500">Sincronização quase instantânea</p>
              </div>
              <Button variant="outline" className="rounded-2xl" onClick={() => signOut(auth)}>
                <LogOut className="mr-2 h-4 w-4" /> Logout
              </Button>
            </CardContent>
          </Card>
        </motion.div>

        <div className="mb-6 grid gap-4 md:grid-cols-2 xl:grid-cols-4">
          <Card className="rounded-3xl border-0 shadow-lg"><CardContent className="p-6"><p className="text-sm text-slate-500">Total de registos</p><p className="mt-2 text-3xl font-semibold">{kpis.totalRegistos}</p></CardContent></Card>
          <Card className="rounded-3xl border-0 shadow-lg"><CardContent className="p-6"><p className="text-sm text-slate-500">Valor total</p><p className="mt-2 text-3xl font-semibold">{currency(kpis.valorTotal)}</p></CardContent></Card>
          <Card className="rounded-3xl border-0 shadow-lg"><CardContent className="p-6"><p className="text-sm text-slate-500">Coleção</p><p className="mt-2 text-3xl font-semibold">registos</p></CardContent></Card>
          <Card className="rounded-3xl border-0 shadow-lg"><CardContent className="p-6"><p className="text-sm text-slate-500">Estado da cloud</p><p className="mt-2 text-lg font-semibold">{dataLoading ? "A sincronizar..." : "Ligada"}</p></CardContent></Card>
        </div>

        <Tabs defaultValue="registos" className="space-y-6">
          <TabsList className="rounded-2xl bg-white p-1 shadow-sm">
            <TabsTrigger value="registos" className="rounded-2xl">Registos</TabsTrigger>
            <TabsTrigger value="dashboard" className="rounded-2xl">Dashboard</TabsTrigger>
          </TabsList>

          <TabsContent value="registos">
            <div className="grid gap-6 xl:grid-cols-[420px_1fr]">
              <Card className="rounded-3xl border-0 shadow-lg">
                <CardHeader><CardTitle className="flex items-center gap-2 text-xl"><Save className="h-5 w-5" /> Novo registo</CardTitle></CardHeader>
                <CardContent className="space-y-4">
                  <div className="space-y-2">
                    <Label>Área Manager *</Label>
                    <Select value={form.areaManager} onValueChange={handleManagerChange} disabled={currentUser.role === "consultor"}>
                      <SelectTrigger className="rounded-2xl"><SelectValue placeholder="Selecione" /></SelectTrigger>
                      <SelectContent>{Object.keys(MANAGERS).map((manager) => <SelectItem key={manager} value={manager}>{manager}</SelectItem>)}</SelectContent>
                    </Select>
                    {errors.areaManager && <p className="text-sm text-red-500">{errors.areaManager}</p>}
                  </div>
                  <div className="space-y-2">
                    <Label>Consultor *</Label>
                    <Select value={form.consultor} onValueChange={(value) => handleChange("consultor", value)} disabled={!form.areaManager || currentUser.role === "consultor"}>
                      <SelectTrigger className="rounded-2xl"><SelectValue placeholder={form.areaManager ? "Selecione" : "Escolha primeiro o Área Manager"} /></SelectTrigger>
                      <SelectContent>{consultoresDisponiveis.map((consultor) => <SelectItem key={consultor} value={consultor}>{consultor}</SelectItem>)}</SelectContent>
                    </Select>
                    {errors.consultor && <p className="text-sm text-red-500">{errors.consultor}</p>}
                  </div>
                  <div className="space-y-2"><Label>Cliente / Conta *</Label><Input className="rounded-2xl" value={form.clienteConta} onChange={(e) => handleChange("clienteConta", e.target.value)} />{errors.clienteConta && <p className="text-sm text-red-500">{errors.clienteConta}</p>}</div>
                  <div className="space-y-2"><Label>Projeto / Obra</Label><Input className="rounded-2xl" value={form.projetoObra} onChange={(e) => handleChange("projetoObra", e.target.value)} /></div>
                  <div className="space-y-2"><Label>Data da atividade *</Label><Input className="rounded-2xl" type="date" value={form.dataAtividade} onChange={(e) => handleChange("dataAtividade", e.target.value)} />{errors.dataAtividade && <p className="text-sm text-red-500">{errors.dataAtividade}</p>}</div>
                  <div className="space-y-2">
                    <Label>Tipo de atividade *</Label>
                    <Select value={form.tipoAtividade} onValueChange={(value) => handleChange("tipoAtividade", value)}>
                      <SelectTrigger className="rounded-2xl"><SelectValue placeholder="Selecione" /></SelectTrigger>
                      <SelectContent>{ACTIVITY_TYPES.map((type) => <SelectItem key={type} value={type}>{type}</SelectItem>)}</SelectContent>
                    </Select>
                    {errors.tipoAtividade && <p className="text-sm text-red-500">{errors.tipoAtividade}</p>}
                  </div>
                  <div className="space-y-2"><Label>Subtipo / Tema *</Label><Input className="rounded-2xl" value={form.subtipoTema} onChange={(e) => handleChange("subtipoTema", e.target.value)} />{errors.subtipoTema && <p className="text-sm text-red-500">{errors.subtipoTema}</p>}</div>
                  <div className="grid grid-cols-2 gap-4">
                    <div className="space-y-2"><Label>Número de participantes *</Label><Input className="rounded-2xl" type="number" min="0" step="1" value={form.numeroParticipantes} onChange={(e) => handleChange("numeroParticipantes", e.target.value)} />{errors.numeroParticipantes && <p className="text-sm text-red-500">{errors.numeroParticipantes}</p>}</div>
                    <div className="space-y-2"><Label>Valor potencial (€) *</Label><Input className="rounded-2xl" type="number" min="0" step="1" value={form.valorPotencial} onChange={(e) => handleChange("valorPotencial", e.target.value)} />{errors.valorPotencial && <p className="text-sm text-red-500">{errors.valorPotencial}</p>}</div>
                  </div>
                  <div className="space-y-2">
                    <Label>Estado / Resultado *</Label>
                    <Select value={form.estadoResultado} onValueChange={(value) => handleChange("estadoResultado", value)}>
                      <SelectTrigger className="rounded-2xl"><SelectValue placeholder="Selecione" /></SelectTrigger>
                      <SelectContent>{STATUS_OPTIONS.map((status) => <SelectItem key={status} value={status}>{status}</SelectItem>)}</SelectContent>
                    </Select>
                    {errors.estadoResultado && <p className="text-sm text-red-500">{errors.estadoResultado}</p>}
                  </div>
                  <div className="space-y-2"><Label>Observações</Label><Textarea className="min-h-[100px] rounded-2xl" value={form.observacoes} onChange={(e) => handleChange("observacoes", e.target.value)} /></div>
                  <Button className="w-full rounded-2xl" onClick={saveRecord} disabled={saving}>{saving ? <Loader2 className="mr-2 h-4 w-4 animate-spin" /> : <Save className="mr-2 h-4 w-4" />} Guardar Registo</Button>
                </CardContent>
              </Card>

              <div className="space-y-6">
                <Card className="rounded-3xl border-0 shadow-lg">
                  <CardHeader><CardTitle className="flex items-center gap-2 text-xl"><Filter className="h-5 w-5" /> Pesquisa, filtros e exportação</CardTitle></CardHeader>
                  <CardContent className="grid gap-4 lg:grid-cols-6">
                    <div className="space-y-2 lg:col-span-2">
                      <Label>Pesquisa global</Label>
                      <div className="relative"><Search className="absolute left-3 top-1/2 h-4 w-4 -translate-y-1/2 text-slate-400" /><Input className="rounded-2xl pl-9" placeholder="Pesquisar cliente, projeto, tema, observações..." value={search} onChange={(e) => setSearch(e.target.value)} /></div>
                    </div>
                    <div className="space-y-2">
                      <Label>Manager</Label>
                      <Select value={filters.areaManager} onValueChange={(value) => setFilters((prev) => ({ ...prev, areaManager: value, consultor: "all" }))} disabled={currentUser.role === "consultor"}>
                        <SelectTrigger className="rounded-2xl"><SelectValue /></SelectTrigger>
                        <SelectContent><SelectItem value="all">Todos</SelectItem>{Object.keys(MANAGERS).map((manager) => <SelectItem key={manager} value={manager}>{manager}</SelectItem>)}</SelectContent>
                      </Select>
                    </div>
                    <div className="space-y-2">
                      <Label>Consultor</Label>
                      <Select value={filters.consultor} onValueChange={(value) => setFilters((prev) => ({ ...prev, consultor: value }))} disabled={currentUser.role === "consultor"}>
                        <SelectTrigger className="rounded-2xl"><SelectValue /></SelectTrigger>
                        <SelectContent><SelectItem value="all">Todos</SelectItem>{consultoresFiltro.map((consultor) => <SelectItem key={consultor} value={consultor}>{consultor}</SelectItem>)}</SelectContent>
                      </Select>
                    </div>
                    <div className="space-y-2">
                      <Label>Estado</Label>
                      <Select value={filters.estadoResultado} onValueChange={(value) => setFilters((prev) => ({ ...prev, estadoResultado: value }))}>
                        <SelectTrigger className="rounded-2xl"><SelectValue /></SelectTrigger>
                        <SelectContent><SelectItem value="all">Todos</SelectItem>{STATUS_OPTIONS.map((status) => <SelectItem key={status} value={status}>{status}</SelectItem>)}</SelectContent>
                      </Select>
                    </div>
                    <div className="flex items-end gap-3 lg:col-span-2">
                      <Button variant="outline" className="w-full rounded-2xl" onClick={exportToCSV} disabled={!filteredRecords.length}><Download className="mr-2 h-4 w-4" />CSV</Button>
                      <Button className="w-full rounded-2xl" onClick={exportToXLSX} disabled={!filteredRecords.length}><FileSpreadsheet className="mr-2 h-4 w-4" />Excel</Button>
                    </div>
                  </CardContent>
                </Card>

                <Card className="rounded-3xl border-0 shadow-lg">
                  <CardHeader><CardTitle className="text-xl">Registos</CardTitle><p className="text-sm text-slate-500">Coleção online, multi-utilizador e ordenação por data de criação.</p></CardHeader>
                  <CardContent>
                    <div className="overflow-x-auto rounded-2xl border border-slate-200">
                      <table className="min-w-full text-left text-sm">
                        <thead className="bg-slate-100 text-slate-600">
                          <tr>
                            <th className="px-4 py-3 font-medium">Criado em</th><th className="px-4 py-3 font-medium">Data</th><th className="px-4 py-3 font-medium">Manager</th><th className="px-4 py-3 font-medium">Consultor</th><th className="px-4 py-3 font-medium">Cliente / Conta</th><th className="px-4 py-3 font-medium">Projeto / Obra</th><th className="px-4 py-3 font-medium">Tipo</th><th className="px-4 py-3 font-medium">Tema</th><th className="px-4 py-3 font-medium">Participantes</th><th className="px-4 py-3 font-medium">Estado</th><th className="px-4 py-3 font-medium">Valor</th><th className="px-4 py-3 font-medium">Ações</th>
                          </tr>
                        </thead>
                        <tbody>
                          {filteredRecords.length ? filteredRecords.map((record) => (
                            <tr key={record.id} className="border-t border-slate-200 bg-white align-top">
                              <td className="px-4 py-3 whitespace-nowrap">{formatDateTime(record.createdAt)}</td>
                              <td className="px-4 py-3 whitespace-nowrap">{formatDateOnly(record.dataAtividade)}</td>
                              <td className="px-4 py-3">{record.areaManager}</td>
                              <td className="px-4 py-3">{record.consultor}</td>
                              <td className="px-4 py-3">{record.clienteConta}</td>
                              <td className="px-4 py-3">{record.projetoObra || "-"}</td>
                              <td className="px-4 py-3">{record.tipoAtividade}</td>
                              <td className="px-4 py-3">{record.subtipoTema}</td>
                              <td className="px-4 py-3 text-center">{record.numeroParticipantes}</td>
                              <td className="px-4 py-3">{record.estadoResultado}</td>
                              <td className="px-4 py-3 whitespace-nowrap">{currency(record.valorPotencial)}</td>
                              <td className="px-4 py-3"><Button variant="ghost" size="icon" className="rounded-xl" onClick={() => removeRecord(record)}><Trash2 className="h-4 w-4" /></Button></td>
                            </tr>
                          )) : (
                            <tr><td colSpan={12} className="px-4 py-10 text-center text-slate-500">Sem resultados. A nuvem está pronta, falta só a próxima entrada. ☁️</td></tr>
                          )}
                        </tbody>
                      </table>
                    </div>
                  </CardContent>
                </Card>
              </div>
            </div>
          </TabsContent>

          <TabsContent value="dashboard">
            <Card className="rounded-3xl border-0 shadow-lg">
              <CardHeader><CardTitle className="text-xl">Pipeline visual</CardTitle><p className="text-sm text-slate-500">Ganho 💰, Perdido ❌ e Em negociação 🤝 com valor agregado.</p></CardHeader>
              <CardContent>
                <div className="h-[380px] w-full">
                  <ResponsiveContainer width="100%" height="100%">
                    <BarChart data={pipelineData}>
                      <CartesianGrid strokeDasharray="3 3" />
                      <XAxis dataKey="estado" />
                      <YAxis />
                      <Tooltip formatter={(value) => currency(value)} />
                      <Bar dataKey="valor" radius={[12, 12, 0, 0]} />
                    </BarChart>
                  </ResponsiveContainer>
                </div>
                <div className="mt-6 grid gap-4 md:grid-cols-3">
                  {pipelineData.map((item) => (
                    <Card key={item.estado} className="rounded-3xl bg-slate-50 shadow-none">
                      <CardContent className="p-5"><p className="text-sm text-slate-500">{item.estado}</p><p className="mt-2 text-2xl font-semibold">{currency(item.valor)}</p><p className="mt-1 text-sm text-slate-500">{item.registos} registos</p></CardContent>
                    </Card>
                  ))}
                </div>
              </CardContent>
            </Card>
          </TabsContent>
        </Tabs>
      </div>
    </div>
  );
}
