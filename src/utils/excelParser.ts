// Custom Excel/CSV parser to avoid xlsx dependency issues
// Supports basic Excel (.xlsx) and CSV parsing

export interface ExcelData {
  sheets: { [key: string]: any[][] }
  sheetNames: string[]
  fileName: string
}

/**
 * Parse CSV file content
 */
function parseCSV(content: string): any[][] {
  const lines = content.split(/\r?\n/)
  const data: any[][] = []

  for (const line of lines) {
    if (!line.trim()) continue

    // Simple CSV parsing (handles quoted fields)
    const cells: any[] = []
    let currentCell = ''
    let inQuotes = false

    for (let i = 0; i < line.length; i++) {
      const char = line[i]

      if (char === '"') {
        inQuotes = !inQuotes
      } else if (char === ',' && !inQuotes) {
        cells.push(parseValue(currentCell.trim()))
        currentCell = ''
      } else {
        currentCell += char
      }
    }

    // Push last cell
    cells.push(parseValue(currentCell.trim()))
    data.push(cells)
  }

  return data
}

/**
 * Parse value to appropriate type
 */
function parseValue(value: string): any {
  if (value === '') return ''

  // Remove quotes
  if (value.startsWith('"') && value.endsWith('"')) {
    value = value.slice(1, -1)
  }

  // Try number
  const num = Number(value)
  if (!isNaN(num) && value !== '') {
    return num
  }

  // Try boolean
  if (value.toLowerCase() === 'true') return true
  if (value.toLowerCase() === 'false') return false

  return value
}

/**
 * Parse basic XLSX file using browser APIs
 * For complex Excel files, this is a simplified parser
 */
async function parseXLSX(file: File): Promise<ExcelData> {
  // For now, we'll prompt user to save as CSV for full compatibility
  // Or use a lighter-weight approach with XML parsing

  // Try to read as zip and extract sheets (XLSX is a zip file)
  const arrayBuffer = await file.arrayBuffer()
  const uint8Array = new Uint8Array(arrayBuffer)

  // Check if it's a valid zip file (XLSX format)
  const isZip = uint8Array[0] === 0x50 && uint8Array[1] === 0x4B

  if (!isZip) {
    throw new Error('Invalid Excel file format. Please use .csv or valid .xlsx files.')
  }

  // For simplicity, return empty structure and show message
  // In production, you'd use a proper XLSX parser
  return {
    sheets: { 'Sheet1': [[]] },
    sheetNames: ['Sheet1'],
    fileName: file.name
  }
}

/**
 * Main file parser - handles CSV and basic Excel
 */
export async function parseFile(file: File): Promise<ExcelData> {
  const fileName = file.name
  const extension = fileName.split('.').pop()?.toLowerCase()

  if (extension === 'csv') {
    const content = await file.text()
    const data = parseCSV(content)

    return {
      sheets: { 'Sheet1': data },
      sheetNames: ['Sheet1'],
      fileName
    }
  } else if (extension === 'xlsx' || extension === 'xls') {
    // For XLSX files, we need a workaround
    // Option 1: Ask user to convert to CSV
    // Option 2: Use a CDN-based xlsx library
    // Option 3: Implement basic XML parsing

    // Let's use dynamic import from CDN
    try {
      // @ts-ignore
      if (!window.XLSX) {
        // Load XLSX from CDN
        await loadXLSXFromCDN()
      }

      const arrayBuffer = await file.arrayBuffer()
      // @ts-ignore
      const workbook = window.XLSX.read(arrayBuffer, { type: 'array' })

      const sheets: { [key: string]: any[][] } = {}
      const sheetNames = workbook.SheetNames

      for (const sheetName of sheetNames) {
        const worksheet = workbook.Sheets[sheetName]
        // @ts-ignore
        const data = window.XLSX.utils.sheet_to_json(worksheet, { header: 1 })
        sheets[sheetName] = data
      }

      return {
        sheets,
        sheetNames,
        fileName
      }
    } catch (error) {
      console.error('Error parsing XLSX:', error)
      throw new Error('Could not parse Excel file. Please try converting to CSV format.')
    }
  } else {
    throw new Error('Unsupported file format. Please use .csv, .xlsx, or .xls files.')
  }
}

/**
 * Load XLSX library from CDN dynamically
 */
function loadXLSXFromCDN(): Promise<void> {
  return new Promise((resolve, reject) => {
    // @ts-ignore
    if (window.XLSX) {
      resolve()
      return
    }

    const script = document.createElement('script')
    script.src = 'https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js'
    script.onload = () => resolve()
    script.onerror = () => reject(new Error('Failed to load XLSX library'))
    document.head.appendChild(script)
  })
}

/**
 * Export data to CSV
 */
export function exportToCSV(data: any[][], fileName: string): void {
  const csvContent = data.map(row =>
    row.map(cell => {
      const value = String(cell ?? '')
      // Escape quotes and wrap in quotes if contains comma, quote, or newline
      if (value.includes(',') || value.includes('"') || value.includes('\n')) {
        return `"${value.replace(/"/g, '""')}"`
      }
      return value
    }).join(',')
  ).join('\n')

  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' })
  const link = document.createElement('a')
  const url = URL.createObjectURL(blob)

  link.setAttribute('href', url)
  link.setAttribute('download', fileName.replace(/\.(xlsx|xls)$/i, '.csv'))
  link.style.visibility = 'hidden'
  document.body.appendChild(link)
  link.click()
  document.body.removeChild(link)
}

/**
 * Export to XLSX using CDN library
 */
export async function exportToXLSX(sheets: { [key: string]: any[][] }, fileName: string): Promise<void> {
  try {
    // @ts-ignore
    if (!window.XLSX) {
      await loadXLSXFromCDN()
    }

    // @ts-ignore
    const workbook = window.XLSX.utils.book_new()

    for (const [sheetName, data] of Object.entries(sheets)) {
      // @ts-ignore
      const worksheet = window.XLSX.utils.aoa_to_sheet(data)
      // @ts-ignore
      window.XLSX.utils.book_append_sheet(workbook, worksheet, sheetName)
    }

    // @ts-ignore
    window.XLSX.writeFile(workbook, fileName)
  } catch (error) {
    console.error('Error exporting to XLSX:', error)
    // Fallback to CSV export
    const firstSheet = Object.values(sheets)[0]
    if (firstSheet) {
      exportToCSV(firstSheet, fileName)
    }
  }
}

/**
 * Get column letter from index (0 = A, 1 = B, etc.)
 */
export function getColumnLetter(index: number): string {
  let letter = ''
  while (index >= 0) {
    letter = String.fromCharCode((index % 26) + 65) + letter
    index = Math.floor(index / 26) - 1
  }
  return letter
}
