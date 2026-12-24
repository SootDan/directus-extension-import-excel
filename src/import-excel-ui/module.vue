<template>
  <private-view :title="t('title')" class="import-excel-ui">
    <div class="step">
      <h2>{{ t('chooseCollection') }}</h2>
      <VSelect
        v-model="selectedCollection"
        :items="collections"
        item-text="label"
        item-value="value"
        :label="t('selectCollectionPlaceholder')"
        @update:modelValue="fetchFields"
      />
    </div>

    <div class="step">
      <h2>{{ t('uploadExcelFile') }}</h2>
      <VInput
        type="file"
        @change="handleFileUpload"
        accept=".xlsx, .xls"
        :label="t('fileLabel')"
        :placeholder="t('filePlaceholder')"
      />
      <p class="info-text">{{ t('acceptedFormats') }}</p>
    </div>

    <div v-if="sheetRows.length" class="step">
      <h2>{{ t('headerRowTitle') }}</h2>
      <p class="info-text">{{ t('headerRowHelp') }}</p>

      <label class="no-header">
        <input type="radio" name="header-row" :checked="headerRow === 0" @change="selectHeaderRow(0)" />
        {{ t('noHeaderRow') }}
      </label>

      <div class="header-picker">
        <table>
          <tbody>
            <tr
              v-for="(row, index) in headerCandidates"
              :key="'header-row-' + index"
              :class="{ selected: headerRow === index + 1, skipped: index + 1 < headerRow }"
              @click="selectHeaderRow(index + 1)"
            >
              <td class="row-number">
                <label @click.stop>
                  <input
                    type="radio"
                    name="header-row"
                    :checked="headerRow === index + 1"
                    @change="selectHeaderRow(index + 1)"
                  />
                  {{ index + 1 }}
                </label>
              </td>
              <td v-for="col in sheetWidth" :key="col" :title="cellText(row[col - 1])">
                {{ cellText(row[col - 1]) }}
              </td>
            </tr>
          </tbody>
        </table>
      </div>
    </div>

    <div v-if="headerRow !== null && columns.length" class="step">
      <h2>{{ t('columnMapping') }}</h2>
      <p class="info-text">{{ t('columnMappingHelp') }}</p>

      <div class="mapping-table">
        <div class="mapping-row header">
          <div class="column">{{ t('sourceColumn') }}</div>
          <div class="column">{{ t('exampleData') }}</div>
          <div class="column">{{ t('targetField') }}</div>
          <div class="column">{{ t('caseMode') }}</div>
        </div>

        <div v-for="(name, index) in columns" :key="'mapping-row-' + index" class="mapping-row">
          <div class="column">{{ name || `${t('column')} ${index + 1}` }}</div>

          <div class="column example-data">
            <div v-for="(row, rowIndex) in exampleRows" :key="'example-' + index + '-' + rowIndex">
              {{ previewValue(row[index], index) }}
            </div>
          </div>

          <div class="column">
            <VSelect
              v-model="mapping[index]"
              :items="getAvailableFields(index)"
              item-text="label"
              item-value="value"
              clearable
              :placeholder="t('selectFieldPlaceholder')"
            />
          </div>

          <div class="column">
            <VSelect
              v-model="caseModes[index]"
              :items="caseModeItems"
              item-text="label"
              item-value="value"
            />
          </div>
        </div>
      </div>
    </div>

    <div v-if="headerRow !== null && columns.length && contactFields.length" class="step">
      <h2>{{ t('keyFieldTitle') }}</h2>
      <VSelect
        v-model="keyField"
        :items="contactFields"
        item-text="label"
        item-value="value"
        :label="t('keyFieldLabel')"
        :placeholder="t('selectKeyFieldPlaceholder')"
        clearable
      />
      <p class="info-text">{{ t('keyFieldHelp1') }}</p>
      <p class="info-text">{{ t('keyFieldHelp2') }}</p>
    </div>

    <div v-if="headerRow !== null && columns.length" class="step">
      <h2>{{ t('importTitle') }}</h2>
      <VButton
        @click="importFile"
        :disabled="!selectedCollection || isLoading"
        :loading="isLoading"
        color="primary"
        :xLarge="true"
      >
        {{ t('importButton') }}
    </VButton>

    </div>

    <div
      v-if="successMessage || errorMessage"
      :class="['alert', alertType]"
    >
      {{ successMessage || errorMessage }}
    </div>

    <!-- ℹ️ Details at the bottom: errors row by row -->
    <div v-if="failedRows.length > 0" class="alert info">
      <strong>{{ t('errorsDetected') }}</strong>
      <VButton
        @click="copyErrors"
        :xSmall="true"
        :secondary="true"
        style="margin-left: 10px;"
      >
        {{ t('copyErrors') }}
      </VButton>
      <ul>
        <li v-for="row in failedRows" :key="row.row">
          {{ errorText(row) }}
        </li>
      </ul>
    </div>

  </private-view>
</template>

<script setup>
import { ref, shallowRef, computed, onMounted } from 'vue';
import { useApi, useStores } from '@directus/extensions-sdk';
import { useI18n } from 'vue-i18n';
import { messages } from '../shared/i18nModule';
import { readRows } from '../shared/sheetRows';
import { CASE_MODES, convertValue } from '../shared/convertValue';


// Stores and API
const api = useApi();
const { useCollectionsStore } = useStores();
const collectionsStore = useCollectionsStore();

// State
const selectedCollection = ref(null);
const collections = ref([]);
const contactFields = ref([]);
const selectedFile = ref(null);
const sheetRows = shallowRef([]);
const headerRow = ref(null); // Excel row number, 0 = no header, null = not chosen yet
const mapping = ref({});
const caseModes = ref({}); // column index -> case mode
const importResult = ref(null); 
const successMessage = ref('');
const errorMessage = ref('');
const failedRows = ref([]);

const projectLanguage = ref('');

const isLoading = ref(false);

const keyField = ref('');

// 🔄 Retrieves the project language
async function fetchProjectInfo() {
  try {
    const response = await api.get('/server/info');
    projectLanguage.value = response.data.data.project.default_language || 'en-US';
    console.log('✅ Project language :', projectLanguage.value);
  } catch (err) {
    console.error('❌ Unable to retrieve the project language', err);
  }
}

const { t, locale } = useI18n({
  locale: projectLanguage.value,
  messages,
});


// 🔄 Retrieves visible collections
const availableCollections = computed(() =>
  collectionsStore.visibleCollections
    .filter((col) => col.schema && col.schema.name)
    .map((col) => ({
      value: col.collection,
      label: col.name,
    }))
    .sort((a, b) => a.label.localeCompare(b.label))
);

// 🔄 Retrieves fields from the selected collection
async function fetchFields(collection) {
  try {
    const response = await api.get(`/fields/${collection}`);
    contactFields.value = response.data.data
      .filter((f) => !f.field.startsWith('$'))
      .map((f) => {
        let label = f.field;
        const translations = f.meta?.translations;
        if (Array.isArray(translations)) {
          const match = translations.find((t) => t.language === projectLanguage.value);
          if (match?.translation) label = match.translation;
        }
        return { value: f.field, label, type: f.type };
      });

    console.log(`✅ Fields recovered for ${collection} :`, contactFields.value);
  } catch (err) {
    console.error(`❌ Error retrieving fields for ${collection} :`, err);
  }
}

// ⚙️ Filter fields to avoid duplicate mapping
function getAvailableFields(currentIndex) {
  const usedFields = Object.entries(mapping.value)
    .filter(([index, value]) => value && Number(index) !== currentIndex)
    .map(([, value]) => value);

  return contactFields.value
    .filter(field => !usedFields.includes(field.value))
    .sort((a, b) => a.label.localeCompare(b.label)); // alphabetical order
}


// 🏷️ Header row selection
const MAX_HEADER_CANDIDATES = 50;
const EXAMPLE_ROW_COUNT = 3;

const headerCandidates = computed(() => sheetRows.value.slice(0, MAX_HEADER_CANDIDATES));
const sheetWidth = computed(() => widthOf(headerCandidates.value));
const dataRows = computed(() => sheetRows.value.slice(headerRow.value ?? 0));

const exampleRows = computed(() =>
  dataRows.value.filter((row) => row.some((value) => cellText(value) !== '')).slice(0, EXAMPLE_ROW_COUNT)
);

// Column names from the header row. Empty string if a column has no name.
const columns = computed(() => {
  const header = headerRow.value ? sheetRows.value[headerRow.value - 1] : [];
  const width = Math.max(header.length, widthOf(dataRows.value));
  return Array.from({ length: width }, (_, index) => cellText(header[index]));
});

function widthOf(rows) {
  return rows.reduce((width, row) => Math.max(width, row.length), 0);
}

function cellText(value) {
  return value === undefined || value === null ? '' : String(value).trim();
}

const caseModeItems = computed(() => CASE_MODES.map((mode) => ({ value: mode, label: t(`case_${mode}`) })));

// Shows a value the way it will be imported. Invalid dates are shown unchanged.
function previewValue(value, index) {
  const fieldType = contactFields.value.find((field) => field.value === mapping.value[index])?.type;
  return convertValue(value, { caseMode: caseModes.value[index], fieldType }) ?? value;
}

function selectHeaderRow(rowNumber) {
  headerRow.value = rowNumber;
  // Keep the fields already chosen for columns that still exist
  mapping.value = Object.fromEntries(columns.value.map((_, index) => [index, mapping.value[index] || '']));
  caseModes.value = Object.fromEntries(columns.value.map((_, index) => [index, caseModes.value[index] || 'none']));
}


// 📤 Import Excel file
async function importFile() {
  try {
    isLoading.value = true; 
    const formData = new FormData();
    formData.append('file', selectedFile.value);
    formData.append('collection', selectedCollection.value);
    formData.append('mapping', JSON.stringify(mapping.value));
    formData.append('caseModes', JSON.stringify(caseModes.value));
    formData.append('language', locale.value);
    formData.append('headerRow', String(headerRow.value));
    if (keyField.value) {
      formData.append('keyField', keyField.value);
    }
    const response = await api.post('/import-excel-api', formData, {
      headers: { 'Content-Type': 'multipart/form-data' }
    });

    importResult.value = response.data;
    successMessage.value = response.data.message || 'Import OK.';
    errorMessage.value = '';
    failedRows.value = response.data.failed || [];

    console.log('✅ Successful import', response);
  } catch (err) {
    errorMessage.value = err?.response?.data?.message || 'An error has occurred during import.';
    successMessage.value = '';
    failedRows.value = [];
    importResult.value = null;

    console.error('❌ Error when importing :', err);
  } finally {
    isLoading.value = false;
  }
}



// 📁 Manage file upload
function handleFileUpload(e) {
  const file = e.target.files[0];
  if (!file) return;
  selectedFile.value = file;

  const reader = new FileReader();
  reader.onload = (e) => {
    headerRow.value = null;
    mapping.value = {};
    caseModes.value = {};
    sheetRows.value = readRows(new Uint8Array(e.target.result), 'array');
  };
  reader.readAsArrayBuffer(file);
}

function errorText({ row, error }) {
  return t('errorRow', { row, error });
}

// 📋 Copy errors to clipboard
async function copyErrors() {
  try {
    await navigator.clipboard.writeText(failedRows.value.map(errorText).join('\n'));
    alert(t('copySuccess'));
  } catch {
    alert(t('copyFailed'));
  }
}

const alertType = computed(() => {
  if (!importResult.value) return null;

  const hasFailed = (importResult.value.failed || []).length > 0;
  const hasCreatedOrUpdated =
    (importResult.value.created || 0) > 0 || (importResult.value.updated || 0) > 0;

  if (hasFailed && !hasCreatedOrUpdated) return 'error';
  if (hasFailed && hasCreatedOrUpdated) return 'warning';
  if (!hasFailed && hasCreatedOrUpdated) return 'success';

  return 'info';
});


// 🔁 Initialization
onMounted(async () => {
  await fetchProjectInfo();
  collections.value = availableCollections.value;
  selectedCollection.value = collections.value[0]?.value || null;
  if (selectedCollection.value) {
    await fetchFields(selectedCollection.value);
  }
});
</script>

<style scoped>
.step {
  margin-bottom: 30px;
  padding: 0 46px;
}
.no-header {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  margin: 10px 0;
  cursor: pointer;
}

.header-picker {
  max-height: 360px;
  overflow: auto;
  border: 1px solid var(--theme--border-color, #ccc);
  border-radius: 6px;
}

.header-picker table {
  border-collapse: collapse;
}

.header-picker tr {
  cursor: pointer;
}

.header-picker tr:hover {
  background: var(--theme--background-subdued, #f0f4f9);
}

.header-picker tr.skipped {
  opacity: 0.45;
}

.header-picker tr.selected {
  background: var(--theme--primary-background, #e8e4ff);
  font-weight: bold;
}

.header-picker td {
  max-width: 200px;
  padding: 6px 12px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  border-bottom: 1px solid var(--theme--border-color-subdued, #eee);
}

.header-picker .row-number label {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  cursor: pointer;
}

.mapping-table {
  display: flex;
  flex-direction: column;
  gap: 10px;
  margin-top: 10px;
  width: 100%;
  box-sizing: border-box;
}

.mapping-row {
  display: grid;
  grid-template-columns: 1fr 1fr 1.5fr 1.5fr;
  gap: 20px;
  align-items: center;
}

.mapping-row.header {
  font-weight: bold;
  border-bottom: 1px solid #ccc;
  padding-bottom: 5px;
}

.column {
  overflow-wrap: anywhere;
}

.example-data {
  font-family: monospace;
  /* background-color: #f8f8f8; */
  /* padding: 5px; */
  font-style: italic;
  font-size: 0.9em;
  border-radius: 4px;
}

/* Alerts */
.alert {
  padding: 12px 46px;
  border-radius: 6px;
  margin-top: 16px;
  max-width: 800px;
  margin-left: auto;
  margin-right: auto;
}

.alert.success {
  background: var(--theme--success-background, #e0ffe0);
  color: var(--theme--success-foreground, #067d06);
  border: 1px solid var(--theme--success-border, #9de89d);
}

.alert.error {
  background: var(--theme--danger-background, #ffe0e0);
  color: var(--theme--danger-foreground, #c00);
  border: 1px solid var(--theme--danger-border, #ef9a9a);
}

.alert.warning {
  background: var(--theme--warning-background, #fffbe6);
  color: var(--theme--warning-foreground, #8a6d3b);
  border: 1px solid var(--theme--warning-border, #ffecb5);
}

</style>
