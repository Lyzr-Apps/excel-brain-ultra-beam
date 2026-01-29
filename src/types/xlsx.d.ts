// Type declaration for XLSX library loaded from CDN
declare global {
  interface Window {
    XLSX?: {
      read: (data: any, options: any) => any
      utils: {
        sheet_to_json: (sheet: any, options: any) => any
        aoa_to_sheet: (data: any[][]) => any
        book_new: () => any
        book_append_sheet: (workbook: any, worksheet: any, name: string) => void
      }
      writeFile: (workbook: any, filename: string) => void
    }
  }
}

export {}
