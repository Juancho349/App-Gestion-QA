import { CommonModule } from '@angular/common';
import { ChangeDetectorRef, Component } from '@angular/core';
import { FormsModule } from '@angular/forms';

type Screen = 'dashboard' | 'transaction' | 'cases' | 'execution' | 'closure';
type BugState = 'Active' | 'Resolved' | 'Closed' | string;

interface AdoStory { id: number; title: string; state: string; testCases?: AdoTestCase[] }
interface AdoBug { id: number; title: string; state: BugState; huIds: number[] }
interface AdoFeatureResult {
  feature: { id: number; title: string; state: string; url: string };
  stories: AdoStory[];
  bugs: AdoBug[];
}

interface AdoTestCase {
  adoId: number;
  title: string;
  state: string;
  preconditions: string;
  steps: TestStep[];
  huIds: number[];
  taskIds: number[];
}

interface Transaction {
  id: number;
  name: string;
  feature: number;
  state: string;
  progress: number;
  owner: string;
  color: string;
  stories: number;
  bugs: AdoBug[];
  userStories?: AdoStory[];
}

interface TestCase {
  id: string;
  hu: number;
  title: string;
  preconditions: string;
  steps: TestStep[];
  sourceAdoId?: number;
  sourceExcelId?: string;
}

interface ImportedWorkbook {
  sheets: { name: string; huId: number | null; cases: { sourceId: string; title: string; preconditions: string; steps: TestStep[]; huId: number | null }[] }[];
  skippedSheets: string[];
}

interface TestStep {
  action: string;
  expected: string;
}

interface UserStoryStub { id: number; title: string; state?: string; testCases?: AdoTestCase[] }

@Component({
  selector: 'app-root',
  standalone: true,
  imports: [CommonModule, FormsModule],
  templateUrl: './app.component.html',
  styleUrl: './app.component.css'
})
export class AppComponent {
  private readonly storageKey = 'qa-flow.local.v1';
  private readonly emptyTransaction: Transaction = {
    id: 0, name: 'Sin transacciones', feature: 0, state: 'Sin iniciar', progress: 0,
    owner: '', color: 'blue', stories: 0, bugs: [], userStories: []
  };
  screen: Screen = 'dashboard';
  modalOpen = false;
  caseModalOpen = false;
  editingCaseId: string | null = null;
  adoFeatureId = '';
  lookupDone = false;
  lookupTitle = '';
  lookupStoryCount = 0;
  lookupBugCount = 0;
  lookupTestCaseCount = 0;
  lookupStories: AdoStory[] = [];
  lookupResult: AdoFeatureResult | null = null;
  lookupError = '';
  lookupLoading = false;
  refreshLoading = false;
  query = '';
  toast = '';
  activeTab = 'Resumen';
  progressValue = 68;
  selectedHu = 31245;
  caseTitle = '';
  casePreconditions = '';
  caseSteps: TestStep[] = [{ action: '', expected: '' }];
  exportLoading = false;
  importLoading = false;

  transactions: Transaction[] = [
    {
      id: 31077, name: 'Claro Prepago', feature: 31077, state: 'Ejecución QA', progress: 68,
      owner: 'María López', color: 'blue', stories: 4,
      bugs: [
        { id: 41682, title: 'Mensaje de ayuda del teléfono', state: 'Closed', huIds: [31245] },
        { id: 39643, title: 'Tamaño del mensaje de ayuda', state: 'Resolved', huIds: [31382] },
        { id: 39535, title: 'Error al completar la transacción', state: 'Active', huIds: [31454] }
      ]
    },
    {
      id: 36950, name: 'Cambio de rol', feature: 36950, state: 'Creación de casos', progress: 35,
      owner: 'Carlos Méndez', color: 'purple', stories: 4,
      bugs: [{ id: 52236, title: 'Validación de rol seleccionado', state: 'Active', huIds: [37320] }]
    },
    {
      id: 36956, name: 'Kingo', feature: 36956, state: 'Fin de pruebas', progress: 91,
      owner: 'Ana Pérez', color: 'orange', stories: 4,
      bugs: [
        { id: 46928, title: 'Validación del monto', state: 'Closed', huIds: [37350] },
        { id: 46584, title: 'Mensaje de confirmación', state: 'Closed', huIds: [37351] }
      ]
    }
  ];

  casesByHu: Record<number, TestCase[]> = {
    31245: [
      { id: '31245-001', hu: 31245, title: 'Validar ingreso del teléfono', preconditions: 'Agente autenticado en Claro Prepago', steps: [] },
      { id: '31245-002', hu: 31245, title: 'Validar formato numérico', preconditions: 'Datos de prueba disponibles', steps: [] },
      { id: '31245-003', hu: 31245, title: 'Requerir el monto de recarga', preconditions: 'Servicio disponible para selección', steps: [] },
      { id: '31245-004', hu: 31245, title: 'Continuar con datos válidos', preconditions: 'Teléfono y monto válidos', steps: [] }
    ],
    31382: [
      { id: '31382-001', hu: 31382, title: 'Revisar datos en confirmación', preconditions: 'Ingreso de datos completo', steps: [] },
      { id: '31382-002', hu: 31382, title: 'Cancelar la confirmación', preconditions: 'Pantalla de confirmación abierta', steps: [] }
    ],
    31383: [
      { id: '31383-001', hu: 31383, title: 'Generar vista previa de boleta', preconditions: 'Transacción de prueba procesada', steps: [] }
    ],
    31454: [
      { id: '31454-001', hu: 31454, title: 'Aplicar límites de monto configurados', preconditions: 'Montos de prueba definidos', steps: [] }
    ]
  };

  constructor(private readonly changeDetector: ChangeDetectorRef) {
    try {
      const saved = localStorage.getItem(this.storageKey);
      if (saved) {
        const data = JSON.parse(saved) as { transactions?: Transaction[]; casesByHu?: Record<number, TestCase[]> };
        if (Array.isArray(data.transactions)) {
          this.transactions = data.transactions.map((transaction) => ({
            ...transaction,
            bugs: transaction.bugs.map((bug) => ({
              ...bug,
              huIds: bug.huIds ?? [(bug as AdoBug & { hu?: number }).hu].filter((id): id is number => typeof id === 'number')
            }))
          }));
        }
        if (data.casesByHu) {
          this.casesByHu = Object.fromEntries(Object.entries(data.casesByHu).map(([hu, cases]) => [
            hu,
            cases.map((testCase) => ({ ...testCase, steps: Array.isArray(testCase.steps) ? testCase.steps : [] }))
          ]));
        }
      }
    } catch {
      this.toast = 'No se pudieron recuperar los datos locales guardados.';
    }
    this.selectedHu = this.userStories[0]?.id ?? 0;
    this.progressValue = this.selected.progress;
  }

  get selected(): Transaction { return this.transactions[0] ?? this.emptyTransaction; }
  get userStories(): UserStoryStub[] {
    if (this.selected.userStories) return this.selected.userStories;
    const byFeature: Record<number, UserStoryStub[]> = {
      31077: [
        { id: 31245, title: 'Ingreso de datos' },
        { id: 31382, title: 'Confirmación de información' },
        { id: 31383, title: 'Impresión de boleta' },
        { id: 31454, title: 'Reglas de montos' }
      ],
      36950: [
        { id: 37263, title: 'Menú' },
        { id: 37264, title: 'Usuarios' },
        { id: 37320, title: 'Rol' },
        { id: 37321, title: 'Confirmación' }
      ],
      36956: [
        { id: 37349, title: 'Kingo' },
        { id: 37350, title: 'Búsqueda' },
        { id: 37351, title: 'Confirmación' },
        { id: 37352, title: 'Boleta' }
      ]
    };
    return byFeature[this.selected.feature] ?? [];
  }
  get filteredTransactions(): Transaction[] {
    const term = this.query.trim().toLowerCase();
    return this.transactions.filter(t => !term || `${t.name} ${t.feature} ${t.owner}`.toLowerCase().includes(term));
  }
  get activeBugs(): number { return this.selected.bugs.filter(b => b.state === 'Active').length; }
  get resolvedBugs(): number { return this.selected.bugs.filter(b => b.state === 'Resolved').length; }
  get closedBugs(): number { return this.selected.bugs.filter(b => b.state === 'Closed').length; }
  get pendingValidationBugs(): number {
    return this.transactions.reduce((total, transaction) => total + transaction.bugs.filter(bug => bug.state === 'Resolved').length, 0);
  }
  get testCaseCountForFeature(): number {
    const stories = this.userStories;
    const localCases = stories.flatMap(story => this.casesByHu[story.id] ?? []);
    const localAdoIds = new Set(localCases.map(testCase => testCase.sourceAdoId).filter((id): id is number => typeof id === 'number'));
    const adoIds = new Set(stories.flatMap(story => story.testCases ?? []).map(testCase => testCase.adoId));
    const adoCasesNotImported = [...adoIds].filter(id => !localAdoIds.has(id)).length;
    return localCases.length + adoCasesNotImported;
  }
  get openCases(): number { return this.testCaseCountForFeature; }
  get currentCases(): TestCase[] { return this.casesByHu[this.selectedHu] ?? []; }
  get workflowSteps(): { title: string; status: 'done' | 'current' | 'pending'; label: string }[] {
    const titles = ['Revisión de HU', 'Test cases', 'Ejecución QA', 'Fin de pruebas', 'Certificación', 'Cierre'];
    const currentIndex = this.workflowStageIndex;
    return titles.map((title, index) => ({
      title,
      status: index < currentIndex ? 'done' : index === currentIndex ? 'current' : 'pending',
      label: index < currentIndex ? 'Completada' : index === currentIndex ? 'En curso' : 'Pendiente'
    }));
  }
  private get workflowStageIndex(): number {
    const state = this.selected.state.trim().toLowerCase();
    if (['cerrado', 'cerrada', 'finalizado', 'finalizada', 'completado', 'completada'].includes(state)) return 6;
    if (state.includes('cierre')) return 5;
    if (state.includes('certific')) return 4;
    if (state.includes('fin de pruebas') || state.includes('finalización de pruebas')) return 3;
    if (state.includes('ejecución qa') || state.includes('en pruebas') || state.includes('pruebas')) return 2;
    if (state.includes('creación de casos') || state.includes('test cases')) return 1;
    return 0;
  }
  get adoTestCases(): { story: UserStoryStub; testCase: AdoTestCase; imported: boolean }[] {
    return this.userStories.flatMap(story => (story.testCases ?? []).map(testCase => ({
      story,
      testCase,
      imported: (this.casesByHu[story.id] ?? []).some(localCase => localCase.sourceAdoId === testCase.adoId)
    })));
  }

  navigate(screen: Screen): void {
    this.screen = screen;
    this.toast = '';
  }

  openTransaction(transaction: Transaction): void {
    const index = this.transactions.indexOf(transaction);
    if (index > 0) this.transactions.unshift(...this.transactions.splice(index, 1));
    this.progressValue = this.selected.progress;
    this.selectedHu = this.userStories[0]?.id ?? 0;
    this.persistLocal();
    this.screen = 'transaction';
    this.activeTab = 'Resumen';
  }

  deleteTransaction(transaction: Transaction): void {
    const confirmed = window.confirm(
      `¿Quitar el expediente local “${transaction.name}” (Feature #${transaction.feature})? Se borrarán también sus borradores y avance guardados en este navegador. No se elimina nada de Azure DevOps.`
    );
    if (!confirmed) return;

    const demoStoryIds: Record<number, number[]> = {
      31077: [31245, 31382, 31383, 31454],
      36950: [37263, 37264, 37320, 37321],
      36956: [37349, 37350, 37351, 37352]
    };
    const storyIds = transaction.userStories?.map(story => story.id) ?? demoStoryIds[transaction.feature] ?? [];
    for (const storyId of storyIds) delete this.casesByHu[storyId];
    this.transactions = this.transactions.filter(item => item.id !== transaction.id);
    this.progressValue = this.selected.progress;
    this.selectedHu = this.userStories[0]?.id ?? 0;
    this.screen = 'dashboard';
    this.persistLocal();
    this.toast = `Se quitó el expediente local de la Feature #${transaction.feature}. La información de Azure DevOps sigue intacta.`;
  }

  async lookupAdo(): Promise<void> {
    const featureId = this.featureIdFromInput(this.adoFeatureId);
    this.lookupError = '';
    this.lookupDone = false;
    this.lookupResult = null;
    this.lookupStories = [];
    this.lookupTestCaseCount = 0;
    if (!featureId) {
      this.lookupError = 'Ingresa un ID de Feature o una URL de un work item de Azure DevOps.';
      return;
    }
    this.lookupLoading = true;
    try {
      const response = await fetch(`/api/features/${featureId}`);
      const data = await response.json() as AdoFeatureResult | { error?: string };
      if (!response.ok) throw new Error('error' in data && data.error ? data.error : 'No se pudo consultar Azure DevOps.');
      this.lookupResult = data as AdoFeatureResult;
      this.lookupTitle = this.lookupResult.feature.title;
      this.lookupStoryCount = this.lookupResult.stories.length;
      this.lookupBugCount = this.lookupResult.bugs.length;
      this.lookupTestCaseCount = this.lookupResult.stories.reduce((total, story) => total + (story.testCases?.length ?? 0), 0);
      this.lookupStories = this.lookupResult.stories;
      this.adoFeatureId = String(featureId);
      this.lookupDone = true;
    } catch (error) {
      this.lookupError = error instanceof Error ? error.message : 'Error al consultar Azure DevOps.';
    } finally {
      this.lookupLoading = false;
      this.changeDetector.detectChanges();
    }
  }

  createTransaction(): void {
    const ado = this.lookupResult;
    const featureId = ado?.feature.id;
    if (!featureId) return;
    const existing = this.transactions.find(transaction => transaction.feature === featureId);
    if (existing) {
      existing.name = ado.feature.title;
      existing.stories = ado.stories.length;
      existing.userStories = ado.stories;
      existing.bugs = ado.bugs;
      this.openTransaction(existing);
      this.toast = `La Feature #${featureId} ya tenía expediente; actualicé sus datos desde ADO.`;
      this.persistLocal();
    } else {
      const transaction: Transaction = {
        id: featureId, name: ado.feature.title, feature: featureId,
        state: 'Revisión de HU', progress: 0, owner: 'Equipo QA', color: 'blue',
        stories: ado.stories.length, bugs: ado.bugs, userStories: ado.stories
      };
      this.transactions.unshift(transaction);
      this.progressValue = 0;
      this.screen = 'transaction';
      this.activeTab = 'Resumen';
      this.toast = `Expediente local de Feature #${featureId} creado.`;
      this.persistLocal();
    }
    this.modalOpen = false;
    this.lookupDone = false;
    this.lookupResult = null;
    this.adoFeatureId = '';
    this.lookupStories = [];
  }

  async refreshAdo(): Promise<void> {
    const target = this.selected;
    if (!target.feature) {
      this.toast = 'Crea un expediente antes de consultar Azure DevOps.';
      return;
    }
    this.refreshLoading = true;
    try {
      const response = await fetch(`/api/features/${target.feature}`);
      const data = await response.json() as AdoFeatureResult | { error?: string };
      if (!response.ok) throw new Error('error' in data && data.error ? data.error : 'No se pudo actualizar Azure DevOps.');
      const ado = data as AdoFeatureResult;
      target.name = ado.feature.title;
      target.stories = ado.stories.length;
      target.userStories = ado.stories;
      target.bugs = ado.bugs;
      if (this.selected.id === target.id) this.selectedHu = this.userStories[0]?.id ?? 0;
      this.persistLocal();
      if (this.selected.id === target.id) this.toast = `Feature #${ado.feature.id} actualizada desde Azure DevOps.`;
    } catch (error) {
      this.toast = error instanceof Error ? error.message : 'Error al actualizar Azure DevOps.';
    } finally {
      this.refreshLoading = false;
      this.changeDetector.detectChanges();
    }
  }

  private featureIdFromInput(value: string): number | null {
    const text = value.trim();
    let idText = /^\d+$/.test(text) ? text : '';
    if (!idText) {
      try { idText = /\/_workitems\/edit\/(\d+)\/?$/.exec(new URL(text).pathname)?.[1] || ''; }
      catch { return null; }
    }
    if (!idText) return null;
    const id = Number(idText);
    return Number.isSafeInteger(id) && id > 0 ? id : null;
  }

  saveProgress(): void {
    if (!this.selected.feature) return;
    this.selected.progress = Number(this.progressValue) || 0;
    this.persistLocal();
    this.toast = 'Avance guardado en este navegador.';
  }

  startNewCase(): void {
    this.editingCaseId = null;
    this.caseTitle = '';
    this.casePreconditions = '';
    this.caseSteps = [{ action: '', expected: '' }];
    this.caseModalOpen = true;
  }

  editCase(testCase: TestCase): void {
    this.editingCaseId = testCase.id;
    this.caseTitle = testCase.title;
    this.casePreconditions = testCase.preconditions;
    this.caseSteps = testCase.steps.length
      ? testCase.steps.map(step => ({ ...step }))
      : [{ action: '', expected: '' }];
    this.caseModalOpen = true;
  }

  addCaseStep(): void {
    this.caseSteps = [...this.caseSteps, { action: '', expected: '' }];
  }

  removeCaseStep(index: number): void {
    if (this.caseSteps.length <= 1) return;
    this.caseSteps = this.caseSteps.filter((_, current) => current !== index);
  }

  importAdoTestCase(story: UserStoryStub, source: AdoTestCase): void {
    const cases = this.casesByHu[story.id] ?? [];
    if (cases.some(testCase => testCase.sourceAdoId === source.adoId)) {
      this.toast = `El test case de ADO #${source.adoId} ya está agregado al guion local.`;
      return;
    }
    const next = Math.max(0, ...cases.map(testCase => Number(testCase.id.split('-').at(-1)) || 0)) + 1;
    const imported: TestCase = {
      id: `${story.id}-${String(next).padStart(3, '0')}`,
      hu: story.id,
      title: source.title,
      preconditions: source.preconditions,
      steps: source.steps.map(step => ({ ...step })),
      sourceAdoId: source.adoId
    };
    this.casesByHu[story.id] = [...cases, imported];
    this.persistLocal();
    this.toast = `Test case de ADO #${source.adoId} agregado como ${imported.id}. No se modificó Azure DevOps.`;
  }

  async importTestCaseExcel(event: Event): Promise<void> {
    const input = event.target as HTMLInputElement;
    const file = input.files?.[0];
    if (!file) return;
    if (!file.name.toLowerCase().endsWith('.xlsx')) {
      this.toast = 'Selecciona un archivo .xlsx.';
      input.value = '';
      return;
    }
    this.importLoading = true;
    try {
      const response = await fetch('/api/import/test-cases', {
        method: 'POST',
        headers: { 'Content-Type': file.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
        body: file
      });
      const result = await response.json() as ImportedWorkbook & { error?: string };
      if (!response.ok) throw new Error(result.error || 'No se pudo leer el Excel.');

      const stories = this.userStories;
      const byId = new Map(stories.map(story => [story.id, story]));
      let added = 0;
      let duplicates = 0;
      let withoutHu = 0;
      let firstAddedHu: number | null = null;
      for (const sheet of result.sheets) {
        const sheetHu = sheet.huId ?? (result.sheets.length === 1 ? this.selectedHu : null);
        for (const source of sheet.cases) {
          const hu = source.huId ?? sheetHu;
          if (!hu || !byId.has(hu)) { withoutHu += 1; continue; }
          const cases = this.casesByHu[hu] ?? [];
          if (cases.some(testCase => testCase.id === source.sourceId || Boolean(source.sourceId && testCase.sourceExcelId === source.sourceId))) {
            duplicates += 1;
            continue;
          }
          if (!source.title.trim()) continue;
          const requestedId = new RegExp(`^${hu}-\\d{3}$`).test(source.sourceId) ? source.sourceId : '';
          const next = Math.max(0, ...cases.map(testCase => Number(testCase.id.split('-').at(-1)) || 0)) + 1;
          const id = requestedId && !cases.some(testCase => testCase.id === requestedId)
            ? requestedId
            : `${hu}-${String(next).padStart(3, '0')}`;
          const imported: TestCase = {
            id, hu, title: source.title,
            preconditions: source.preconditions || 'Pendiente de definir',
            steps: source.steps,
            ...(source.sourceId ? { sourceExcelId: source.sourceId } : {})
          };
          this.casesByHu[hu] = [...cases, imported];
          firstAddedHu ??= hu;
          added += 1;
        }
      }
      this.persistLocal();
      if (firstAddedHu !== null) this.selectedHu = firstAddedHu;
      const skipped = result.skippedSheets.length ? ` Se omitieron ${result.skippedSheets.length} hoja(s) sin el formato esperado.` : '';
      const unassigned = withoutHu ? ` ${withoutHu} caso(s) sin una HU de esta transacción.` : '';
      this.toast = `${added} caso(s) importado(s); ${duplicates} duplicado(s).${unassigned}${skipped}`;
    } catch (error) {
      this.toast = error instanceof Error ? error.message : 'No se pudo importar el Excel.';
    } finally {
      input.value = '';
      this.importLoading = false;
      this.changeDetector.detectChanges();
    }
  }

  get caseDraftValid(): boolean {
    return Boolean(this.caseTitle.trim()) && this.caseSteps.length > 0 && this.caseSteps.every(step =>
      step.action.trim() && step.expected.trim()
    );
  }

  saveCase(): void {
    const title = this.caseTitle.trim();
    if (!this.caseDraftValid) return;
    const cases = this.casesByHu[this.selectedHu] ?? [];
    const steps = this.caseSteps.map(step => ({ action: step.action.trim(), expected: step.expected.trim() }));
    if (this.editingCaseId) {
      this.casesByHu[this.selectedHu] = cases.map(testCase => testCase.id === this.editingCaseId
        ? { ...testCase, title, preconditions: this.casePreconditions.trim() || 'Pendiente de definir', steps }
        : testCase);
      const updatedId = this.editingCaseId;
      this.editingCaseId = null;
      this.caseTitle = '';
      this.casePreconditions = '';
      this.caseSteps = [{ action: '', expected: '' }];
      this.caseModalOpen = false;
      this.persistLocal();
      this.toast = `Caso ${updatedId} actualizado en este navegador.`;
      return;
    }
    const next = Math.max(0, ...cases.map(testCase => Number(testCase.id.split('-').at(-1)) || 0)) + 1;
    const testCase: TestCase = {
      id: `${this.selectedHu}-${String(next).padStart(3, '0')}`,
      hu: this.selectedHu,
      title,
      preconditions: this.casePreconditions.trim() || 'Pendiente de definir',
      steps,
    };
    this.casesByHu[this.selectedHu] = [...cases, testCase];
    this.caseTitle = '';
    this.casePreconditions = '';
    this.caseSteps = [{ action: '', expected: '' }];
    this.caseModalOpen = false;
    this.persistLocal();
    this.toast = `Caso ${testCase.id} guardado localmente.`;
  }

  async exportCasesToExcel(): Promise<void> {
    const allCases = this.userStories.flatMap(story =>
      (this.casesByHu[story.id] ?? []).map(testCase => ({ story, testCase }))
    );
    const completeCases = allCases.filter(({ testCase }) =>
      testCase.title.trim() && testCase.steps?.length > 0 &&
      testCase.steps.every(step => step.action.trim() && step.expected.trim())
    );
    if (!completeCases.length) {
      this.toast = 'Agrega al menos un borrador completo, con título, pasos, acciones y resultados esperados.';
      return;
    }

    this.exportLoading = true;
    try {
      const response = await fetch('/api/exports/test-cases', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          featureId: this.selected.feature,
          featureTitle: this.selected.name,
          cases: completeCases.map(({ story, testCase }) => ({
            id: testCase.id,
            huId: story.id,
            huTitle: story.title,
            title: testCase.title,
            sourceAdoId: testCase.sourceAdoId,
            preconditions: testCase.preconditions,
            steps: testCase.steps
          }))
        })
      });
      if (!response.ok) {
        const error = await response.json() as { error?: string };
        throw new Error(error.error || 'No se pudo generar el Excel.');
      }
      const blob = await response.blob();
      const downloadUrl = URL.createObjectURL(blob);
      const anchor = document.createElement('a');
      anchor.href = downloadUrl;
      anchor.download = `Guion_Pruebas_${this.selected.feature}.xlsx`;
      anchor.click();
      URL.revokeObjectURL(downloadUrl);
      const excluded = allCases.length - completeCases.length;
      this.toast = `Excel descargado con ${completeCases.length} casos${excluded ? `; ${excluded} borradores incompletos se omitieron` : ''}.`;
    } catch (error) {
      this.toast = error instanceof Error ? error.message : 'Error al exportar el guion.';
    } finally {
      this.exportLoading = false;
      this.changeDetector.detectChanges();
    }
  }

  private persistLocal(): void {
    try {
      localStorage.setItem(this.storageKey, JSON.stringify({ transactions: this.transactions, casesByHu: this.casesByHu }));
    } catch {
      this.toast = 'No se pudieron guardar los cambios en el almacenamiento local.';
    }
  }

  showToast(message: string): void {
    this.toast = message;
  }

  setTab(tab: string): void {
    this.activeTab = tab;
    if (tab === 'Test cases') this.selectedHu = this.userStories[0]?.id ?? 0;
    const map: Record<string, Screen> = {
      Resumen: 'transaction',
      'Test cases': 'cases',
      Ejecución: 'execution',
      Documentos: 'transaction',
      Cierre: 'closure'
    };
    this.screen = map[tab];
  }

  bugStateLabel(state: BugState): string {
    return state === 'Active' ? 'Creado' : state === 'Resolved' ? 'Por validar' : state === 'Closed' ? 'Cerrado' : state;
  }

  storyStateLabel(state?: string): string {
    if (!state?.trim()) return this.selected.userStories ? 'Sin estado' : 'Demo';
    const labels: Record<string, string> = {
      new: 'Nueva', nuevo: 'Nueva',
      active: 'Activa', activo: 'Activo', activa: 'Activa',
      resolved: 'Resuelta', resuelto: 'Resuelta', resuelta: 'Resuelta',
      closed: 'Cerrada', cerrado: 'Cerrada', cerrada: 'Cerrada',
      removed: 'Retirada', eliminado: 'Retirada', eliminada: 'Retirada'
    };
    return labels[state.trim().toLowerCase()] || state;
  }

  storyStateClass(state?: string): string {
    switch (state?.trim().toLowerCase()) {
      case 'active': case 'activo': case 'activa': return 'state-blue';
      case 'resolved': case 'resuelto': case 'resuelta': return 'state-amber';
      case 'closed': case 'cerrado': case 'cerrada': return 'state-green';
      case 'removed': case 'eliminado': case 'eliminada': return 'state-red';
      default: return 'state-violet';
    }
  }
}
