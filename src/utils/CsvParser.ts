/**
 * CSV Parser Utility for Process Import
 * Parses CSV files into process data objects
 */

export interface ICsvParseResult {
  success: boolean;
  data: ICsvProcessRow[];
  errors: string[];
}

export interface ICsvProcessRow {
  title: string;
  summary: string;
  category: string;
  status?: string;
  owner?: string;
  primaryActionLabel?: string;
  primaryActionType?: string;
  primaryActionUrl?: string;
  flowUrl?: string;
  agentUrl?: string;
  steps: { title: string; description: string }[];
}

const REQUIRED_COLUMNS = ['Title', 'Summary', 'Category'];

/**
 * Parse CSV text into array of process rows
 */
export function parseCsv(csvText: string): ICsvParseResult {
  const errors: string[] = [];
  const lines = csvText.split(/\r?\n/).filter(line => line.trim());

  if (lines.length < 2) {
    return { success: false, data: [], errors: ['CSV must have header row and at least one data row'] };
  }

  // Parse header row
  const headers = parseRow(lines[0]);
  
  // Validate required columns
  for (const required of REQUIRED_COLUMNS) {
    if (!headers.some(h => h.toLowerCase() === required.toLowerCase())) {
      errors.push(`Missing required column: ${required}`);
    }
  }

  if (errors.length > 0) {
    return { success: false, data: [], errors };
  }

  // Parse data rows
  const data: ICsvProcessRow[] = [];
  for (let i = 1; i < lines.length; i++) {
    const values = parseRow(lines[i]);
    if (values.length === 0) continue;

    const row = mapRowToProcess(headers, values, i + 1, errors);
    if (row) {
      data.push(row);
    }
  }

  return {
    success: errors.length === 0,
    data,
    errors
  };
}

/**
 * Parse a single CSV row, handling quoted fields
 */
function parseRow(line: string): string[] {
  const result: string[] = [];
  let current = '';
  let inQuotes = false;

  for (let i = 0; i < line.length; i++) {
    const char = line[i];
    const nextChar = line[i + 1];

    if (char === '"') {
      if (inQuotes && nextChar === '"') {
        // Escaped quote
        current += '"';
        i++;
      } else {
        // Toggle quote mode
        inQuotes = !inQuotes;
      }
    } else if (char === ',' && !inQuotes) {
      result.push(current.trim());
      current = '';
    } else {
      current += char;
    }
  }
  
  result.push(current.trim());
  return result;
}

/**
 * Map row values to process object
 */
function mapRowToProcess(
  headers: string[],
  values: string[],
  rowNum: number,
  errors: string[]
): ICsvProcessRow | null {
  const getValue = (columnName: string): string => {
    const index = headers.findIndex(h => h.toLowerCase() === columnName.toLowerCase());
    return index >= 0 && index < values.length ? values[index] : '';
  };

  const title = getValue('Title');
  const summary = getValue('Summary');
  const category = getValue('Category');

  // Validate required fields
  if (!title) {
    errors.push(`Row ${rowNum}: Missing Title`);
    return null;
  }
  if (!summary) {
    errors.push(`Row ${rowNum}: Missing Summary`);
    return null;
  }
  if (!category) {
    errors.push(`Row ${rowNum}: Missing Category`);
    return null;
  }

  // Extract steps (Step1Title, Step1Description, Step2Title, etc.)
  const steps: { title: string; description: string }[] = [];
  for (let stepNum = 1; stepNum <= 10; stepNum++) {
    const stepTitle = getValue(`Step${stepNum}Title`);
    const stepDesc = getValue(`Step${stepNum}Description`);
    if (stepTitle) {
      steps.push({ title: stepTitle, description: stepDesc || '' });
    }
  }

  return {
    title,
    summary,
    category,
    status: getValue('Status') || 'Draft',
    owner: getValue('Owner') || undefined,
    primaryActionLabel: getValue('PrimaryActionLabel') || getValue('Primary Action Label') || undefined,
    primaryActionType: getValue('PrimaryActionType') || getValue('Primary Action Type') || undefined,
    primaryActionUrl: getValue('PrimaryActionUrl') || getValue('PrimaryActionLink') || getValue('Primary Action Link') || getValue('Primary Action Url') || undefined,
    flowUrl: getValue('FlowUrl') || undefined,
    agentUrl: getValue('AgentUrl') || undefined,
    steps
  };
}

/**
 * Generate sample CSV template
 */
export function generateCsvTemplate(): string {
  const headers = [
    'Title',
    'Summary',
    'Category',
    'Status',
    'Owner',
    'PrimaryActionLabel',
    'PrimaryActionType',
    'PrimaryActionUrl',
    'FlowUrl',
    'AgentUrl',
    'Step1Title',
    'Step1Description',
    'Step2Title',
    'Step2Description'
  ];
  
  const sampleRow = [
    'Sample Process',
    'This is a sample process description',
    'HR',
    'Draft',
    'user@domain.com',
    'Open Form',
    'Form',
    'https://example.com/form',
    'https://flow.microsoft.com/trigger',
    'https://agent.microsoft.com',
    'First Step',
    'Description of first step',
    'Second Step',
    'Description of second step'
  ];

  return headers.join(',') + '\n' + sampleRow.map(v => `"${v}"`).join(',');
}
