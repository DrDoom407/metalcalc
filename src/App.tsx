import { useEffect, useMemo, useState } from 'react';
import ExcelJS from 'exceljs';

type MaterialPreset = {
  name: string;
  density: number | null;
};

type FormValues = {
  material: string;
  density: string;
  thickness: string;
  width: string;
  length: string;
  pieces: string;
  pricePerKg: string;
};

type QuotationDetails = {
  customerName: string;
  quotationReference: string;
  date: string;
  preparedBy: string;
  notes: string;
};

type CalculationResults = {
  weightPerPieceKg: number;
  totalWeightKg: number;
  totalWeightTonnes: number;
  totalPrice: number;
  pricePerTonne: number;
};

type QuotationLine = {
  id: number;
  material: string;
  density: number;
  thickness: number;
  width: number;
  length: number;
  pieces: number;
  pricePerKg: number;
  weightPerPieceKg: number;
  totalWeightKg: number;
  totalWeightTonnes: number;
  totalPrice: number;
};

type QuotationTotals = {
  totalLines: number;
  totalPieces: number;
  totalWeightKg: number;
  totalWeightTonnes: number;
  totalPrice: number;
};

const materialPresets: MaterialPreset[] = [
  { name: 'Stainless Steel 304', density: 7930 },
  { name: 'Stainless Steel 316', density: 7980 },
  { name: 'Stainless Steel 430', density: 7700 },
  { name: 'Stainless Steel 441', density: 7700 },
  { name: 'Carbon Steel', density: 7850 },
  { name: 'Aluminium', density: 2700 },
  { name: 'Custom material', density: null },
];

const initialFormValues: FormValues = {
  material: materialPresets[0].name,
  density: String(materialPresets[0].density),
  thickness: '1',
  width: '1000',
  length: '2000',
  pieces: '1',
  pricePerKg: '0',
};

const initialQuotationDetails: QuotationDetails = {
  customerName: '',
  quotationReference: '',
  date: '',
  preparedBy: '',
  notes: '',
};

const quotationDetailLabels: Record<keyof QuotationDetails, string> = {
  customerName: 'Customer name',
  quotationReference: 'Quotation reference',
  date: 'Date',
  preparedBy: 'Prepared by',
  notes: 'Notes',
};

function parsePositiveNumber(value: string): number | null {
  if (value.trim() === '') {
    return null;
  }

  const parsedValue = Number(value.replace(',', '.'));
  return Number.isFinite(parsedValue) ? parsedValue : null;
}

function calculateResults(values: FormValues): CalculationResults | null {
  const density = parsePositiveNumber(values.density);
  const thickness = parsePositiveNumber(values.thickness);
  const width = parsePositiveNumber(values.width);
  const length = parsePositiveNumber(values.length);
  const pieces = parsePositiveNumber(values.pieces);
  const pricePerKg = parsePositiveNumber(values.pricePerKg);

  if (
    density === null ||
    thickness === null ||
    width === null ||
    length === null ||
    pieces === null ||
    pricePerKg === null ||
    density < 0 ||
    thickness < 0 ||
    width < 0 ||
    length < 0 ||
    pieces <= 0 ||
    pricePerKg < 0
  ) {
    return null;
  }

  const volumeM3 = (thickness / 1000) * (width / 1000) * (length / 1000);
  const weightPerPieceKg = volumeM3 * density;
  const totalWeightKg = weightPerPieceKg * pieces;
  const totalWeightTonnes = totalWeightKg / 1000;
  const totalPrice = totalWeightKg * pricePerKg;
  const pricePerTonne = pricePerKg * 1000;

  return {
    weightPerPieceKg,
    totalWeightKg,
    totalWeightTonnes,
    totalPrice,
    pricePerTonne,
  };
}

function validateForm(values: FormValues): string[] {
  const errors: string[] = [];
  const requiredFields: Array<[keyof FormValues, string]> = [
    ['density', 'Density is required.'],
    ['thickness', 'Thickness is required.'],
    ['width', 'Width is required.'],
    ['length', 'Length is required.'],
    ['pieces', 'Number of pieces is required.'],
    ['pricePerKg', 'Price per kg is required.'],
  ];

  requiredFields.forEach(([field, message]) => {
    if (values[field].trim() === '') {
      errors.push(message);
    }
  });

  const numericFields: Array<[keyof FormValues, string]> = [
    ['density', 'Density must be a valid number.'],
    ['thickness', 'Thickness must be a valid number.'],
    ['width', 'Width must be a valid number.'],
    ['length', 'Length must be a valid number.'],
    ['pieces', 'Number of pieces must be a valid number.'],
    ['pricePerKg', 'Price per kg must be a valid number.'],
  ];

  numericFields.forEach(([field, message]) => {
    const value = values[field];
    if (value.trim() !== '' && parsePositiveNumber(value) === null) {
      errors.push(message);
    }
  });

  const nonNegativeFields: Array<[keyof FormValues, string]> = [
    ['density', 'Density cannot be negative.'],
    ['thickness', 'Thickness cannot be negative.'],
    ['width', 'Width cannot be negative.'],
    ['length', 'Length cannot be negative.'],
    ['pricePerKg', 'Price per kg cannot be negative.'],
  ];

  nonNegativeFields.forEach(([field, message]) => {
    const value = parsePositiveNumber(values[field]);
    if (value !== null && value < 0) {
      errors.push(message);
    }
  });

  const pieces = parsePositiveNumber(values.pieces);
  if (pieces !== null && pieces <= 0) {
    errors.push('Number of pieces must be greater than 0.');
  }

  return errors;
}

function formatNumber(value: number, fractionDigits: number): string {
  return new Intl.NumberFormat('en-US', {
    minimumFractionDigits: fractionDigits,
    maximumFractionDigits: fractionDigits,
  }).format(value);
}

function formatCompactNumber(value: number, maximumFractionDigits: number): string {
  return new Intl.NumberFormat('en-US', {
    maximumFractionDigits,
  }).format(value);
}

function formatCurrency(value: number): string {
  return new Intl.NumberFormat('en-US', {
    style: 'currency',
    currency: 'EUR',
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(value);
}

function formatDimensions(thickness: number, width: number, length: number): string {
  return `${formatCompactNumber(thickness, 2)} x ${Math.round(width)} x ${Math.round(length)} mm`;
}

function buildCalculationSummary(values: FormValues, results: CalculationResults): string {
  return `${values.pieces} pieces of ${values.material}, ${values.thickness} x ${values.width} x ${
    values.length
  } mm, total weight ${formatNumber(results.totalWeightKg, 2)} kg, total price ${formatCurrency(
    results.totalPrice,
  )}.`;
}

function createQuotationLine(values: FormValues, results: CalculationResults): QuotationLine | null {
  const density = parsePositiveNumber(values.density);
  const thickness = parsePositiveNumber(values.thickness);
  const width = parsePositiveNumber(values.width);
  const length = parsePositiveNumber(values.length);
  const pieces = parsePositiveNumber(values.pieces);
  const pricePerKg = parsePositiveNumber(values.pricePerKg);

  if (
    density === null ||
    thickness === null ||
    width === null ||
    length === null ||
    pieces === null ||
    pricePerKg === null
  ) {
    return null;
  }

  return {
    id: Date.now(),
    material: values.material,
    density,
    thickness,
    width,
    length,
    pieces,
    pricePerKg,
    weightPerPieceKg: results.weightPerPieceKg,
    totalWeightKg: results.totalWeightKg,
    totalWeightTonnes: results.totalWeightTonnes,
    totalPrice: results.totalPrice,
  };
}

function calculateQuotationTotals(lines: QuotationLine[]): QuotationTotals {
  return lines.reduce<QuotationTotals>(
    (totals, line) => ({
      totalLines: totals.totalLines + 1,
      totalPieces: totals.totalPieces + line.pieces,
      totalWeightKg: totals.totalWeightKg + line.totalWeightKg,
      totalWeightTonnes: totals.totalWeightTonnes + line.totalWeightTonnes,
      totalPrice: totals.totalPrice + line.totalPrice,
    }),
    {
      totalLines: 0,
      totalPieces: 0,
      totalWeightKg: 0,
      totalWeightTonnes: 0,
      totalPrice: 0,
    },
  );
}

function buildSummary(values: FormValues, results: CalculationResults): string {
  const pricePerKg = parsePositiveNumber(values.pricePerKg) ?? 0;

  return [
    'MetalCalc summary',
    `Material: ${values.material}`,
    `Dimensions: ${values.thickness} mm x ${values.width} mm x ${values.length} mm`,
    `Pieces: ${values.pieces}`,
    `Density: ${values.density} kg/m³`,
    `Weight per piece: ${formatNumber(results.weightPerPieceKg, 2)} kg`,
    `Total weight: ${formatNumber(results.totalWeightKg, 2)} kg (${formatNumber(
      results.totalWeightTonnes,
      3,
    )} t)`,
    `Price per kg: ${formatCurrency(pricePerKg)}`,
    `Total price: ${formatCurrency(results.totalPrice)}`,
  ].join('\n');
}

function getQuotationDetailEntries(details: QuotationDetails): Array<[string, string]> {
  return (Object.entries(details) as Array<[keyof QuotationDetails, string]>)
    .map(([field, value]) => [quotationDetailLabels[field], value.trim()] as [string, string])
    .filter(([, value]) => value.length > 0);
}

function buildAllLinesSummary(
  lines: QuotationLine[],
  totals: QuotationTotals,
  details: QuotationDetails,
): string {
  const lineSummaries = lines.map(
    (line, index) =>
      `${index + 1}. ${line.material}, ${formatDimensions(line.thickness, line.width, line.length)}, ${formatNumber(
        line.pieces,
        0,
      )} pieces, total weight ${formatNumber(line.totalWeightKg, 2)} kg, total price ${formatCurrency(
        line.totalPrice,
      )}.`,
  );
  const detailEntries = getQuotationDetailEntries(details);
  const detailSummary =
    detailEntries.length > 0
      ? ['Quotation details', ...detailEntries.map(([label, value]) => `${label}: ${value}`), '']
      : [];

  return [
    'MetalCalc quotation summary',
    ...detailSummary,
    ...lineSummaries,
    '',
    `Final total weight: ${formatNumber(totals.totalWeightKg, 2)} kg (${formatNumber(
      totals.totalWeightTonnes,
      3,
    )} t)`,
    `Final total price: ${formatCurrency(totals.totalPrice)}`,
  ].join('\n');
}

function escapeCsvValue(value: string | number): string {
  const textValue = String(value);

  if (/[;"\n\r]/.test(textValue)) {
    return `"${textValue.replaceAll('"', '""')}"`;
  }

  return textValue;
}

function formatCsvNumber(value: number, fractionDigits: number): string {
  return value.toFixed(fractionDigits);
}

function roundNumber(value: number, fractionDigits: number): number {
  return Number(value.toFixed(fractionDigits));
}

function buildQuotationCsv(lines: QuotationLine[], totals: QuotationTotals, details: QuotationDetails): string {
  const detailEntries = getQuotationDetailEntries(details);
  const detailRows: Array<Array<string | number>> =
    detailEntries.length > 0
      ? [['Quotation details'], ...detailEntries.map(([label, value]) => [label, value]), []]
      : [];
  const rows: Array<Array<string | number>> = [
    ...detailRows,
    [
      'Line',
      'Material',
      'Density kg/m3',
      'Thickness mm',
      'Width mm',
      'Length mm',
      'Pieces',
      'Price per kg EUR',
      'Weight per piece kg',
      'Total weight kg',
      'Total weight t',
      'Total price EUR',
    ],
    ...lines.map((line, index) => [
      index + 1,
      line.material,
      formatCsvNumber(line.density, 0),
      formatCsvNumber(line.thickness, 2),
      formatCsvNumber(line.width, 0),
      formatCsvNumber(line.length, 0),
      formatCsvNumber(line.pieces, 0),
      formatCsvNumber(line.pricePerKg, 2),
      formatCsvNumber(line.weightPerPieceKg, 2),
      formatCsvNumber(line.totalWeightKg, 2),
      formatCsvNumber(line.totalWeightTonnes, 3),
      formatCsvNumber(line.totalPrice, 2),
    ]),
    [],
    ['Totals'],
    ['Total lines', formatCsvNumber(totals.totalLines, 0)],
    ['Total pieces', formatCsvNumber(totals.totalPieces, 0)],
    ['Total weight kg', formatCsvNumber(totals.totalWeightKg, 2)],
    ['Total weight t', formatCsvNumber(totals.totalWeightTonnes, 3)],
    ['Total price EUR', formatCsvNumber(totals.totalPrice, 2)],
  ];

  return rows.map((row) => row.map(escapeCsvValue).join(';')).join('\r\n');
}

function downloadCsvFile(csvContent: string) {
  const csvBlob = new Blob(['\uFEFF', csvContent], {
    type: 'text/csv;charset=utf-8;',
  });
  const csvUrl = URL.createObjectURL(csvBlob);
  const downloadLink = document.createElement('a');

  downloadLink.href = csvUrl;
  downloadLink.download = 'metalcalc-quotation.csv';
  document.body.appendChild(downloadLink);
  downloadLink.click();
  document.body.removeChild(downloadLink);
  URL.revokeObjectURL(csvUrl);
}

function applyBorderToRow(row: ExcelJS.Row) {
  const thinBorder = {
    top: { style: 'thin' as const, color: { argb: 'FFD9E1E8' } },
    left: { style: 'thin' as const, color: { argb: 'FFD9E1E8' } },
    bottom: { style: 'thin' as const, color: { argb: 'FFD9E1E8' } },
    right: { style: 'thin' as const, color: { argb: 'FFD9E1E8' } },
  };

  row.eachCell({ includeEmpty: true }, (cell) => {
    cell.border = thinBorder;
  });
}

function applyDataNumberFormats(row: ExcelJS.Row) {
  row.getCell(8).numFmt = '0.00';
  row.getCell(9).numFmt = '0.00';
  row.getCell(10).numFmt = '0.00';
  row.getCell(11).numFmt = '0.000';
  row.getCell(12).numFmt = '0.00';
}

function downloadBlob(blob: Blob, fileName: string) {
  const fileUrl = URL.createObjectURL(blob);
  const downloadLink = document.createElement('a');

  downloadLink.href = fileUrl;
  downloadLink.download = fileName;
  document.body.appendChild(downloadLink);
  downloadLink.click();
  document.body.removeChild(downloadLink);
  URL.revokeObjectURL(fileUrl);
}

async function downloadExcelFile(lines: QuotationLine[], totals: QuotationTotals, details: QuotationDetails) {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Quotation');
  const detailEntries = getQuotationDetailEntries(details);

  worksheet.columns = [
    { key: 'line', width: 22 },
    { key: 'material', width: 28 },
    { key: 'density', width: 16 },
    { key: 'thickness', width: 16 },
    { key: 'width', width: 14 },
    { key: 'length', width: 14 },
    { key: 'pieces', width: 12 },
    { key: 'pricePerKg', width: 18 },
    { key: 'weightPerPiece', width: 20 },
    { key: 'totalWeightKg', width: 18 },
    { key: 'totalWeightTonnes', width: 16 },
    { key: 'totalPrice', width: 18 },
  ];

  worksheet.mergeCells('A1:L1');
  const titleCell = worksheet.getCell('A1');
  titleCell.value = 'MetalCalc quotation';
  titleCell.font = { bold: true, size: 16, color: { argb: 'FF17202A' } };
  titleCell.alignment = { vertical: 'middle', horizontal: 'center' };
  worksheet.getRow(1).height = 24;

  let headerRowNumber = 3;

  if (detailEntries.length > 0) {
    detailEntries.forEach(([label, value], index) => {
      const row = worksheet.getRow(3 + index);
      const valueCell = row.getCell(2);

      row.getCell(1).value = label;
      valueCell.value = value;
      row.getCell(1).font = { bold: true };
      row.getCell(1).alignment = { vertical: 'middle' };
      valueCell.alignment = { vertical: 'middle', wrapText: true };
      worksheet.mergeCells(row.number, 2, row.number, 12);

      if (label === quotationDetailLabels.notes) {
        row.height = Math.max(34, Math.ceil(value.length / 95) * 18);
      }
    });

    headerRowNumber = 3 + detailEntries.length + 1;
  }

  const headerRow = worksheet.getRow(headerRowNumber);
  headerRow.values = [
    'Line',
    'Material',
    'Density kg/m3',
    'Thickness mm',
    'Width mm',
    'Length mm',
    'Pieces',
    'Price per kg EUR',
    'Weight per piece kg',
    'Total weight kg',
    'Total weight t',
    'Total price EUR',
  ];
  headerRow.height = 22;
  headerRow.eachCell({ includeEmpty: true }, (cell) => {
    cell.font = { bold: true, color: { argb: 'FF17202A' } };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE8EEF3' },
    };
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
  });
  applyBorderToRow(headerRow);

  lines.forEach((line, index) => {
    const row = worksheet.getRow(headerRowNumber + index + 1);

    row.values = [
      index + 1,
      line.material,
      roundNumber(line.density, 0),
      line.thickness,
      roundNumber(line.width, 0),
      roundNumber(line.length, 0),
      roundNumber(line.pieces, 0),
      roundNumber(line.pricePerKg, 2),
      roundNumber(line.weightPerPieceKg, 2),
      roundNumber(line.totalWeightKg, 2),
      roundNumber(line.totalWeightTonnes, 3),
      roundNumber(line.totalPrice, 2),
    ];

    row.alignment = { vertical: 'middle' };
    applyDataNumberFormats(row);
    applyBorderToRow(row);
  });

  const totalsHeadingRowNumber = headerRowNumber + lines.length + 2;
  const totalsHeadingRow = worksheet.getRow(totalsHeadingRowNumber);
  totalsHeadingRow.getCell(1).value = 'Totals';
  totalsHeadingRow.getCell(1).font = { bold: true };

  const totalsRows = [
    ['Total lines', totals.totalLines],
    ['Total pieces', roundNumber(totals.totalPieces, 0)],
    ['Total weight kg', roundNumber(totals.totalWeightKg, 2)],
    ['Total weight t', roundNumber(totals.totalWeightTonnes, 3)],
    ['Total price EUR', roundNumber(totals.totalPrice, 2)],
  ];

  totalsRows.forEach(([label, value], index) => {
    const row = worksheet.getRow(totalsHeadingRowNumber + index + 1);

    row.getCell(1).value = label;
    row.getCell(2).value = value;

    row.getCell(1).font = { bold: true };
    row.getCell(2).font = { bold: true };
    row.getCell(1).alignment = { vertical: 'middle' };
    row.getCell(2).alignment = { vertical: 'middle' };

    if (index === 2) row.getCell(2).numFmt = '0.00';
    if (index === 3) row.getCell(2).numFmt = '0.000';
    if (index === 4) row.getCell(2).numFmt = '0.00';

    applyBorderToRow(row);
  });

  const excelBuffer = await workbook.xlsx.writeBuffer();
  const excelBlob = new Blob([excelBuffer as BlobPart], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });

  downloadBlob(excelBlob, 'metalcalc-quotation.xlsx');
}

async function copyTextToClipboard(text: string): Promise<boolean> {
  if (navigator.clipboard) {
    try {
      await navigator.clipboard.writeText(text);
      return true;
    } catch {
      // Try the older browser method below.
    }
  }

  const textArea = document.createElement('textarea');
  textArea.value = text;
  textArea.setAttribute('readonly', '');
  textArea.style.position = 'fixed';
  textArea.style.left = '-9999px';
  document.body.appendChild(textArea);
  textArea.select();

  const copied = document.execCommand('copy');
  document.body.removeChild(textArea);
  return copied;
}

function App() {
  const [quotationDetails, setQuotationDetails] = useState<QuotationDetails>(initialQuotationDetails);
  const [formValues, setFormValues] = useState<FormValues>(initialFormValues);
  const [copyMessage, setCopyMessage] = useState('');
  const [lineMessage, setLineMessage] = useState('');
  const [allLinesCopyMessage, setAllLinesCopyMessage] = useState('');
  const [exportMessage, setExportMessage] = useState('');
  const [quotationLines, setQuotationLines] = useState<QuotationLine[]>([]);

  const errors = useMemo(() => validateForm(formValues), [formValues]);
  const results = useMemo(() => calculateResults(formValues), [formValues]);
  const quotationTotals = useMemo(() => calculateQuotationTotals(quotationLines), [quotationLines]);
  const canCopySummary = results !== null && errors.length === 0;
  const hasQuotationLines = quotationLines.length > 0;
  const pricePerKgValue = parsePositiveNumber(formValues.pricePerKg);
  const showZeroPriceWarning = pricePerKgValue === 0;
  const calculationSummary = results ? buildCalculationSummary(formValues, results) : '';

  useEffect(() => {
    if (copyMessage !== 'Copied!') {
      return;
    }

    const timeoutId = window.setTimeout(() => {
      setCopyMessage('');
    }, 2000);

    return () => window.clearTimeout(timeoutId);
  }, [copyMessage]);

  useEffect(() => {
    if (lineMessage !== 'Line added.') {
      return;
    }

    const timeoutId = window.setTimeout(() => {
      setLineMessage('');
    }, 2000);

    return () => window.clearTimeout(timeoutId);
  }, [lineMessage]);

  useEffect(() => {
    if (allLinesCopyMessage !== 'Copied!') {
      return;
    }

    const timeoutId = window.setTimeout(() => {
      setAllLinesCopyMessage('');
    }, 2000);

    return () => window.clearTimeout(timeoutId);
  }, [allLinesCopyMessage]);

  useEffect(() => {
    if (!exportMessage) {
      return;
    }

    const timeoutId = window.setTimeout(() => {
      setExportMessage('');
    }, 2000);

    return () => window.clearTimeout(timeoutId);
  }, [exportMessage]);

  useEffect(() => {
    const revealElements = document.querySelectorAll<HTMLElement>('[data-reveal]');
    const prefersReducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

    if (prefersReducedMotion) {
      revealElements.forEach((element) => element.classList.add('is-visible'));
      return;
    }

    const observer = new IntersectionObserver(
      (entries) => {
        entries.forEach((entry) => {
          if (entry.isIntersecting) {
            entry.target.classList.add('is-visible');
            observer.unobserve(entry.target);
          }
        });
      },
      { threshold: 0.18 },
    );

    revealElements.forEach((element) => observer.observe(element));

    return () => observer.disconnect();
  }, []);

  function updateField(field: keyof FormValues, value: string) {
    setFormValues((currentValues) => ({
      ...currentValues,
      [field]: value,
    }));
    setCopyMessage('');
    setLineMessage('');
  }

  function updateQuotationDetail(field: keyof QuotationDetails, value: string) {
    setQuotationDetails((currentDetails) => ({
      ...currentDetails,
      [field]: value,
    }));
    setAllLinesCopyMessage('');
    setExportMessage('');
  }

  function handleMaterialChange(materialName: string) {
    const selectedMaterial = materialPresets.find((material) => material.name === materialName);

    setFormValues((currentValues) => ({
      ...currentValues,
      material: materialName,
      density:
        selectedMaterial?.density === null || selectedMaterial?.density === undefined
          ? currentValues.density
          : String(selectedMaterial.density),
    }));
    setCopyMessage('');
    setLineMessage('');
  }

  function handleAddLine() {
    if (!results || errors.length > 0) {
      setLineMessage('Please fix the current inputs before adding a line.');
      return;
    }

    const quotationLine = createQuotationLine(formValues, results);

    if (!quotationLine) {
      setLineMessage('Please fix the current inputs before adding a line.');
      return;
    }

    setQuotationLines((currentLines) => [...currentLines, quotationLine]);
    setLineMessage('Line added.');
  }

  function handleRemoveLine(lineId: number) {
    setQuotationLines((currentLines) => currentLines.filter((line) => line.id !== lineId));
    setAllLinesCopyMessage('');
    setExportMessage('');
  }

  function handleClearAllLines() {
    setQuotationLines([]);
    setAllLinesCopyMessage('');
    setExportMessage('');
  }

  async function handleCopyAllLinesSummary() {
    if (!hasQuotationLines) {
      return;
    }

    const summary = buildAllLinesSummary(quotationLines, quotationTotals, quotationDetails);

    if (await copyTextToClipboard(summary)) {
      setAllLinesCopyMessage('Copied!');
      return;
    }

    setAllLinesCopyMessage('Could not copy automatically. Please copy the table manually.');
  }

  function handleExportCsv() {
    if (!hasQuotationLines) {
      return;
    }

    const csvContent = buildQuotationCsv(quotationLines, quotationTotals, quotationDetails);
    downloadCsvFile(csvContent);
    setExportMessage('CSV exported.');
  }

  async function handleExportExcel() {
    if (!hasQuotationLines) {
      return;
    }

    await downloadExcelFile(quotationLines, quotationTotals, quotationDetails);
    setExportMessage('Excel exported.');
  }

  async function handleCopySummary() {
    if (!results) {
      return;
    }

    const summary = buildSummary(formValues, results);

    if (await copyTextToClipboard(summary)) {
      setCopyMessage('Copied!');
      return;
    }

    setCopyMessage('Could not copy automatically. Please copy the results manually.');
  }

  return (
    <main className="app-shell">
      <section className="hero">
        <div className="hero-glow" aria-hidden="true" />
        <div className="hero-line" aria-hidden="true" />
        <div className="hero-content">
          <div className="badge-row">
            <span className="hero-badge">Free web calculator</span>
            <span className="hero-badge secondary-badge">Excel export included</span>
          </div>
          <p className="eyebrow hero-eyebrow">Industrial sheet calculator</p>
          <h1 className="hero-title">MetalCalc</h1>
          <p className="hero-subtitle">Industrial sheet weight and quotation calculator</p>
          <p className="hero-description">
            Build material quotations, calculate theoretical sheet weight and export professional Excel files in
            seconds.
          </p>
          <div className="hero-actions">
            <a className="hero-action primary-action" href="#calculator">
              Start calculating
            </a>
            <a className="hero-action secondary-action" href="#features">
              View features
            </a>
          </div>
        </div>
      </section>

      <section id="features" className="feature-grid" aria-label="MetalCalc feature highlights">
        <article className="feature-card" data-reveal>
          <span>01</span>
          <h2>Accurate sheet weight calculation</h2>
          <p>Use material density, dimensions and quantity to calculate theoretical sheet weight.</p>
        </article>
        <article className="feature-card" data-reveal>
          <span>02</span>
          <h2>Multi-line quotation builder</h2>
          <p>Add several material lines and keep running totals for weight, pieces and price.</p>
        </article>
        <article className="feature-card" data-reveal>
          <span>03</span>
          <h2>Styled Excel export</h2>
          <p>Generate a formatted quotation workbook with optional quotation details.</p>
        </article>
        <article className="feature-card" data-reveal>
          <span>04</span>
          <h2>CSV export for Excel</h2>
          <p>Download semicolon-separated CSV files that work well with European Excel setups.</p>
        </article>
      </section>

      <section id="calculator" className="calculator-section" data-reveal>
        <div className="calculator-intro">
          <span>Quotation workspace</span>
          <h2>Build your quotation</h2>
          <p>Enter material dimensions, add lines and export a professional quotation file.</p>
        </div>

        <div className="calculator-layout" aria-label="Metal sheet calculator">
          <form className="input-panel">
          <section className="quotation-details-section" aria-label="Quotation details">
            <div className="section-heading compact-heading">
              <h2>Quotation details</h2>
              <p>Optional information for summaries and exports.</p>
            </div>

            <div className="quotation-details-grid">
              <label>
                Customer name
                <input
                  type="text"
                  value={quotationDetails.customerName}
                  onChange={(event) => updateQuotationDetail('customerName', event.target.value)}
                  placeholder="Customer or company"
                />
              </label>

              <label>
                Quotation reference
                <input
                  type="text"
                  value={quotationDetails.quotationReference}
                  onChange={(event) => updateQuotationDetail('quotationReference', event.target.value)}
                  placeholder="Reference"
                />
              </label>

              <label>
                Date
                <input
                  type="date"
                  value={quotationDetails.date}
                  onChange={(event) => updateQuotationDetail('date', event.target.value)}
                />
              </label>

              <label>
                Prepared by
                <input
                  type="text"
                  value={quotationDetails.preparedBy}
                  onChange={(event) => updateQuotationDetail('preparedBy', event.target.value)}
                  placeholder="Name"
                />
              </label>

              <label className="full-width-field">
                Notes
                <textarea
                  value={quotationDetails.notes}
                  onChange={(event) => updateQuotationDetail('notes', event.target.value)}
                  placeholder="Optional notes"
                  rows={3}
                />
              </label>
            </div>
          </section>

          <div className="section-heading">
            <h2>Sheet details</h2>
            <p>Enter dimensions in millimetres and density in kg/m³.</p>
          </div>

          <label>
            Material
            <select value={formValues.material} onChange={(event) => handleMaterialChange(event.target.value)}>
              {materialPresets.map((material) => (
                <option key={material.name} value={material.name}>
                  {material.name}
                </option>
              ))}
            </select>
          </label>

          <div className="field-grid">
            <label>
              Density (kg/m³)
              <input
                type="number"
                min="0"
                step="0.01"
                value={formValues.density}
                onChange={(event) => updateField('density', event.target.value)}
                placeholder="kg/m³"
              />
            </label>

            <label>
              Thickness (mm)
              <input
                type="number"
                min="0"
                step="0.01"
                value={formValues.thickness}
                onChange={(event) => updateField('thickness', event.target.value)}
                placeholder="mm"
              />
            </label>

            <label>
              Width (mm)
              <input
                type="number"
                min="0"
                step="0.01"
                value={formValues.width}
                onChange={(event) => updateField('width', event.target.value)}
                placeholder="mm"
              />
            </label>

            <label>
              Length (mm)
              <input
                type="number"
                min="0"
                step="0.01"
                value={formValues.length}
                onChange={(event) => updateField('length', event.target.value)}
                placeholder="mm"
              />
            </label>

            <label>
              Number of pieces
              <input
                type="number"
                min="1"
                step="1"
                value={formValues.pieces}
                onChange={(event) => updateField('pieces', event.target.value)}
                placeholder="pieces"
              />
            </label>

            <label>
              Price per kg (€/kg)
              <input
                type="number"
                min="0"
                step="0.01"
                value={formValues.pricePerKg}
                onChange={(event) => updateField('pricePerKg', event.target.value)}
                placeholder="EUR/kg"
              />
            </label>
          </div>
          </form>

          <aside className="results-panel">
          <div className="section-heading">
            <h2>Results</h2>
            <p>Values update automatically when inputs change.</p>
          </div>

          {errors.length > 0 && (
            <div className="error-box" role="alert">
              {errors.map((error) => (
                <p key={error}>{error}</p>
              ))}
            </div>
          )}

          <div className="result-grid">
            <ResultCard
              label="Weight per piece"
              value={results ? `${formatNumber(results.weightPerPieceKg, 2)} kg` : '-'}
            />
            <ResultCard
              label="Total weight (kg)"
              value={results ? `${formatNumber(results.totalWeightKg, 2)} kg` : '-'}
            />
            <ResultCard
              label="Total weight (t)"
              value={results ? `${formatNumber(results.totalWeightTonnes, 3)} t` : '-'}
            />
            <ResultCard label="Total price" value={results ? formatCurrency(results.totalPrice) : '-'} />
            <ResultCard label="Price per tonne" value={results ? formatCurrency(results.pricePerTonne) : '-'} />
          </div>

          <section className="calculation-summary" aria-label="Calculation summary">
            <h3>Calculation summary</h3>
            <p>{calculationSummary || 'Complete all fields to see a compact summary.'}</p>
          </section>

          {showZeroPriceWarning && (
            <p className="soft-warning">Price per kg is 0. Total price will be €0.00.</p>
          )}

          <div className="button-stack">
            <button className="copy-button" type="button" onClick={handleAddLine}>
              Add line
            </button>

            <button className="secondary-button" type="button" onClick={handleCopySummary} disabled={!canCopySummary}>
              Copy summary
            </button>
          </div>

          {lineMessage && <p className={lineMessage === 'Line added.' ? 'success-message' : 'warning-message'}>{lineMessage}</p>}
          {copyMessage && <p className="copy-message">{copyMessage}</p>}
          </aside>
        </div>
      </section>

      <section className="quotation-panel" aria-labelledby="quotation-lines-title" data-reveal>
        <div className="quotation-header">
          <div className="section-heading">
            <h2 id="quotation-lines-title">Quotation lines</h2>
            <p>Added material lines are kept here for the final quotation totals.</p>
          </div>

          <div className="table-actions">
            <button className="secondary-button" type="button" onClick={handleCopyAllLinesSummary} disabled={!hasQuotationLines}>
              Copy all lines summary
            </button>
            <button className="secondary-button" type="button" onClick={handleExportCsv} disabled={!hasQuotationLines}>
              Export CSV
            </button>
            <button className="secondary-button" type="button" onClick={handleExportExcel} disabled={!hasQuotationLines}>
              Export Excel
            </button>
            <button className="danger-button" type="button" onClick={handleClearAllLines} disabled={!hasQuotationLines}>
              Clear all lines
            </button>
          </div>
        </div>

        {hasQuotationLines ? (
          <>
            <div className="table-wrapper">
              <table>
                <thead>
                  <tr>
                    <th>#</th>
                    <th>Material</th>
                    <th>Dimensions</th>
                    <th>Qty</th>
                    <th>Weight</th>
                    <th>Price</th>
                    <th>Actions</th>
                  </tr>
                </thead>
                <tbody>
                  {quotationLines.map((line, index) => (
                    <tr key={line.id}>
                      <td data-label="#" className="line-number">
                        {index + 1}
                      </td>
                      <td data-label="Material">{line.material}</td>
                      <td data-label="Dimensions">{formatDimensions(line.thickness, line.width, line.length)}</td>
                      <td data-label="Qty">{formatNumber(line.pieces, 0)}</td>
                      <td data-label="Weight">
                        <strong>{formatNumber(line.totalWeightKg, 2)} kg</strong>
                        <span className="line-detail">{formatNumber(line.weightPerPieceKg, 2)} kg/pc</span>
                      </td>
                      <td data-label="Price">
                        <strong>{formatCurrency(line.totalPrice)}</strong>
                        <span className="line-detail">{formatCurrency(line.pricePerKg)}/kg</span>
                      </td>
                      <td data-label="Actions">
                        <button className="remove-button" type="button" onClick={() => handleRemoveLine(line.id)}>
                          Remove
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="totals-grid" aria-label="Quotation totals">
              <ResultCard label="Total number of lines" value={formatNumber(quotationTotals.totalLines, 0)} />
              <ResultCard label="Total pieces" value={formatNumber(quotationTotals.totalPieces, 0)} />
              <ResultCard label="Total weight (kg)" value={`${formatNumber(quotationTotals.totalWeightKg, 2)} kg`} />
              <ResultCard label="Total weight (t)" value={`${formatNumber(quotationTotals.totalWeightTonnes, 3)} t`} />
              <ResultCard label="Total price" value={formatCurrency(quotationTotals.totalPrice)} />
            </div>
          </>
        ) : (
          <p className="empty-state">No quotation lines yet. Add your first material line to build a quotation.</p>
        )}

        {allLinesCopyMessage && <p className="copy-message">{allLinesCopyMessage}</p>}
        {exportMessage && <p className="success-message">{exportMessage}</p>}
      </section>

      <p className="disclaimer">
        This calculator uses theoretical density values. Final weights may vary depending on tolerances, material
        standards and supplier specifications.
      </p>

      <section className="custom-version-section" aria-labelledby="custom-version-title" data-reveal>
        <div>
          <span className="contact-eyebrow">Tailored industrial version</span>
          <h2 id="custom-version-title">Need a custom version?</h2>
          <p>
            MetalCalc can be adapted to your company format: logo, materials, density values, quotation fields and
            Excel layout.
          </p>
          <p className="contact-secondary">
            Useful for workshops, metal distributors, sheet cutting services and industrial quotation workflows.
          </p>
        </div>
        <a
          className="contact-button"
          href="mailto:victor.pelaez.06@gmail.com?subject=Custom%20MetalCalc%20version%20request"
        >
          Request custom version
        </a>
      </section>

      <footer className="site-footer">
        <span>Built with React, TypeScript and ExcelJS.</span>
        <span>MetalCalc v4.3</span>
        <span>Created by Victor Pelaez</span>
        <a href="https://github.com/DrDoom407/metalcalc" target="_blank" rel="noreferrer">
          GitHub
        </a>
      </footer>
    </main>
  );
}

function ResultCard({ label, value }: { label: string; value: string }) {
  return (
    <article className="result-card">
      <span>{label}</span>
      <strong>{value}</strong>
    </article>
  );
}

export default App;
