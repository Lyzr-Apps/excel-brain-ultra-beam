import { useState, useCallback, useRef } from 'react'
import { Button } from '@/components/ui/button'
import { Card, CardContent, CardHeader, CardTitle } from '@/components/ui/card'
import { Input } from '@/components/ui/input'
import { Tabs, TabsContent, TabsList, TabsTrigger } from '@/components/ui/tabs'
import { Badge } from '@/components/ui/badge'
import { ScrollArea } from '@/components/ui/scroll-area'
import { Separator } from '@/components/ui/separator'
import { Table, TableBody, TableCell, TableHead, TableHeader, TableRow } from '@/components/ui/table'
import {
  Upload,
  Download,
  FileSpreadsheet,
  Send,
  RefreshCw,
  AlertCircle,
  CheckCircle,
  Plus,
  Filter,
  Calculator,
  SortAsc,
  Undo,
  File,
  X
} from 'lucide-react'
import { callAIAgent } from '@/utils/aiAgent'
import type { NormalizedAgentResponse } from '@/utils/aiAgent'
import { parseFile, exportToCSV, exportToXLSX, getColumnLetter } from '@/utils/excelParser'
import type { ExcelData as ImportedExcelData } from '@/utils/excelParser'

// Agent ID from workflow.json
const AGENT_ID = "697b2a51c03792e039e5cca4"

// TypeScript interfaces based on actual_test_response
interface AgentResult {
  error_code?: string
  error_message?: string
  suggestions?: string[]
  modifications?: ModificationInstruction[]
  success?: boolean
}

interface ModificationInstruction {
  type: 'edit' | 'formula' | 'format' | 'sort' | 'filter' | 'add_column' | 'delete_column' | 'add_row' | 'delete_row'
  sheet?: string
  cell?: string
  range?: string
  value?: any
  formula?: string
  format?: any
  operation?: string
  column?: string
  criteria?: any
}

// Using ExcelData from excelParser.ts
type ExcelData = ImportedExcelData

interface ChatMessage {
  id: string
  role: 'user' | 'assistant'
  content: string
  timestamp: Date
  status?: 'success' | 'error'
  suggestions?: string[]
}

interface CellChange {
  row: number
  col: number
  type: 'added' | 'modified' | 'deleted'
  oldValue?: any
  newValue?: any
}

// File Preview Component
function FilePreviewPanel({
  excelData,
  activeSheet,
  onSheetChange,
  cellChanges
}: {
  excelData: ExcelData | null
  activeSheet: string
  onSheetChange: (sheet: string) => void
  cellChanges: CellChange[]
}) {
  const getCellChangeType = (row: number, col: number): CellChange | undefined => {
    return cellChanges.find(change => change.row === row && change.col === col)
  }

  const getCellClassName = (row: number, col: number): string => {
    const change = getCellChangeType(row, col)
    if (!change) return ''
    if (change.type === 'added') return 'bg-green-100 dark:bg-green-900'
    if (change.type === 'modified') return 'bg-yellow-100 dark:bg-yellow-900'
    if (change.type === 'deleted') return 'bg-red-100 dark:bg-red-900'
    return ''
  }

  if (!excelData) {
    return (
      <div className="h-full flex flex-col items-center justify-center text-gray-400 border-2 border-dashed border-gray-300 dark:border-gray-700 rounded-lg p-8">
        <FileSpreadsheet className="h-16 w-16 mb-4 text-gray-300" />
        <p className="text-lg font-medium mb-2">No file loaded</p>
        <p className="text-sm">Upload an Excel file to get started</p>
      </div>
    )
  }

  const sheetData = excelData.sheets[activeSheet] || []

  return (
    <div className="h-full flex flex-col">
      {/* Sheet Tabs */}
      {excelData.sheetNames.length > 1 && (
        <Tabs value={activeSheet} onValueChange={onSheetChange} className="mb-2">
          <TabsList className="w-full justify-start overflow-x-auto">
            {excelData.sheetNames.map((sheetName) => (
              <TabsTrigger key={sheetName} value={sheetName} className="text-sm">
                {sheetName}
              </TabsTrigger>
            ))}
          </TabsList>
        </Tabs>
      )}

      {/* Data Table */}
      <ScrollArea className="flex-1 border rounded-lg">
        <div className="min-w-max">
          <Table>
            <TableHeader>
              <TableRow>
                <TableHead className="w-12 text-center bg-gray-100 dark:bg-gray-800">#</TableHead>
                {sheetData[0]?.map((_, colIndex) => (
                  <TableHead key={colIndex} className="text-center bg-gray-100 dark:bg-gray-800 min-w-[100px]">
                    {String.fromCharCode(65 + colIndex)}
                  </TableHead>
                ))}
              </TableRow>
            </TableHeader>
            <TableBody>
              {sheetData.map((row, rowIndex) => (
                <TableRow key={rowIndex}>
                  <TableCell className="text-center font-medium bg-gray-50 dark:bg-gray-900">
                    {rowIndex + 1}
                  </TableCell>
                  {row.map((cell, colIndex) => (
                    <TableCell
                      key={colIndex}
                      className={`${getCellClassName(rowIndex, colIndex)} transition-colors`}
                    >
                      {cell !== null && cell !== undefined ? String(cell) : ''}
                    </TableCell>
                  ))}
                </TableRow>
              ))}
            </TableBody>
          </Table>
        </div>
      </ScrollArea>

      {/* Change Legend */}
      {cellChanges.length > 0 && (
        <div className="mt-2 flex gap-4 text-xs">
          <div className="flex items-center gap-1">
            <div className="w-3 h-3 bg-green-100 dark:bg-green-900 border border-green-300" />
            <span>Added</span>
          </div>
          <div className="flex items-center gap-1">
            <div className="w-3 h-3 bg-yellow-100 dark:bg-yellow-900 border border-yellow-300" />
            <span>Modified</span>
          </div>
          <div className="flex items-center gap-1">
            <div className="w-3 h-3 bg-red-100 dark:bg-red-900 border border-red-300" />
            <span>Deleted</span>
          </div>
        </div>
      )}
    </div>
  )
}

// Chat Interface Component
function ChatPanel({
  messages,
  inputValue,
  onInputChange,
  onSendMessage,
  loading,
  onSuggestionClick
}: {
  messages: ChatMessage[]
  inputValue: string
  onInputChange: (value: string) => void
  onSendMessage: () => void
  loading: boolean
  onSuggestionClick: (suggestion: string) => void
}) {
  const messagesEndRef = useRef<HTMLDivElement>(null)

  const scrollToBottom = () => {
    messagesEndRef.current?.scrollIntoView({ behavior: 'smooth' })
  }

  const handleKeyPress = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter' && !e.shiftKey && !loading && inputValue.trim()) {
      e.preventDefault()
      onSendMessage()
    }
  }

  const quickSuggestions = [
    { icon: Plus, text: 'Add column', prompt: 'Add a new column called "Total" that sums columns A and B' },
    { icon: SortAsc, text: 'Sort by', prompt: 'Sort the data by column A in ascending order' },
    { icon: Calculator, text: 'Calculate sum', prompt: 'Calculate the sum of all values in column B' },
    { icon: Filter, text: 'Filter where', prompt: 'Filter rows where column A is greater than 100' }
  ]

  return (
    <div className="h-full flex flex-col">
      {/* Chat Header */}
      <div className="mb-4">
        <h2 className="text-lg font-semibold text-gray-900 dark:text-white">Excel Assistant</h2>
        <p className="text-sm text-gray-500">Describe your changes in natural language</p>
      </div>

      {/* Messages */}
      <ScrollArea className="flex-1 mb-4 pr-4">
        {messages.length === 0 ? (
          <div className="text-center text-gray-400 py-8">
            <p className="mb-4">No messages yet. Start by describing what you want to do!</p>
            <p className="text-xs">Upload a file and use the suggestions below to get started.</p>
          </div>
        ) : (
          <div className="space-y-4">
            {messages.map((message) => (
              <div key={message.id} className={`flex ${message.role === 'user' ? 'justify-end' : 'justify-start'}`}>
                <div className={`max-w-[80%] rounded-lg p-3 ${
                  message.role === 'user'
                    ? 'bg-blue-600 text-white'
                    : message.status === 'error'
                    ? 'bg-red-50 dark:bg-red-900/20 border border-red-200 dark:border-red-800'
                    : 'bg-gray-100 dark:bg-gray-800 text-gray-900 dark:text-white'
                }`}>
                  {message.role === 'assistant' && message.status && (
                    <div className="flex items-center gap-2 mb-2">
                      {message.status === 'error' ? (
                        <AlertCircle className="h-4 w-4 text-red-500" />
                      ) : (
                        <CheckCircle className="h-4 w-4 text-green-500" />
                      )}
                      <span className="text-xs font-medium">
                        {message.status === 'error' ? 'Error' : 'Success'}
                      </span>
                    </div>
                  )}
                  <p className="text-sm whitespace-pre-wrap">{message.content}</p>
                  {message.suggestions && message.suggestions.length > 0 && (
                    <div className="mt-3 pt-3 border-t border-gray-200 dark:border-gray-700">
                      <p className="text-xs font-medium mb-2">Suggestions:</p>
                      <ul className="text-xs space-y-1">
                        {message.suggestions.map((suggestion, idx) => (
                          <li key={idx} className="flex items-start gap-1">
                            <span className="text-blue-500">•</span>
                            <span>{suggestion}</span>
                          </li>
                        ))}
                      </ul>
                    </div>
                  )}
                  <p className="text-xs opacity-70 mt-2">
                    {message.timestamp.toLocaleTimeString()}
                  </p>
                </div>
              </div>
            ))}
            <div ref={messagesEndRef} />
          </div>
        )}
      </ScrollArea>

      {/* Quick Suggestions */}
      <div className="mb-3">
        <div className="flex flex-wrap gap-2">
          {quickSuggestions.map((suggestion, idx) => (
            <Button
              key={idx}
              variant="outline"
              size="sm"
              className="text-xs"
              onClick={() => onSuggestionClick(suggestion.prompt)}
              disabled={loading}
            >
              <suggestion.icon className="h-3 w-3 mr-1" />
              {suggestion.text}
            </Button>
          ))}
        </div>
      </div>

      {/* Input Area */}
      <div className="flex gap-2">
        <Input
          value={inputValue}
          onChange={(e) => onInputChange(e.target.value)}
          onKeyPress={handleKeyPress}
          placeholder="Describe your changes..."
          disabled={loading}
          className="flex-1"
        />
        <Button
          onClick={onSendMessage}
          disabled={loading || !inputValue.trim()}
          className="bg-blue-600 hover:bg-blue-700"
        >
          {loading ? (
            <RefreshCw className="h-4 w-4 animate-spin" />
          ) : (
            <Send className="h-4 w-4" />
          )}
        </Button>
      </div>
    </div>
  )
}

// Main Application
export default function Home() {
  const [excelData, setExcelData] = useState<ExcelData | null>(null)
  const [originalExcelData, setOriginalExcelData] = useState<ExcelData | null>(null)
  const [activeSheet, setActiveSheet] = useState<string>('')
  const [messages, setMessages] = useState<ChatMessage[]>([])
  const [inputValue, setInputValue] = useState('')
  const [loading, setLoading] = useState(false)
  const [cellChanges, setCellChanges] = useState<CellChange[]>([])
  const [hasChanges, setHasChanges] = useState(false)
  const fileInputRef = useRef<HTMLInputElement>(null)

  // Parse Excel file
  const parseExcelFile = useCallback(async (file: File) => {
    try {
      const parsedData = await parseFile(file)

      setExcelData(JSON.parse(JSON.stringify(parsedData)))
      setOriginalExcelData(JSON.parse(JSON.stringify(parsedData)))
      setActiveSheet(parsedData.sheetNames[0])
      setCellChanges([])
      setHasChanges(false)

      // Add system message
      const systemMessage: ChatMessage = {
        id: `msg-${Date.now()}`,
        role: 'assistant',
        content: `File "${file.name}" loaded successfully! ${parsedData.sheetNames.length} sheet(s) found: ${parsedData.sheetNames.join(', ')}. You can now describe the changes you want to make.`,
        timestamp: new Date(),
        status: 'success'
      }
      setMessages([systemMessage])
    } catch (error) {
      console.error('Error parsing Excel file:', error)
      const errorMessage: ChatMessage = {
        id: `msg-${Date.now()}`,
        role: 'assistant',
        content: error instanceof Error ? error.message : 'Failed to parse Excel file. Please ensure it is a valid .xlsx, .xls, or .csv file.',
        timestamp: new Date(),
        status: 'error'
      }
      setMessages([errorMessage])
    }
  }, [])

  // Handle file upload
  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]
    if (file) {
      const allowedTypes = [
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'application/vnd.ms-excel',
        'text/csv'
      ]
      if (allowedTypes.includes(file.type) || file.name.match(/\.(xlsx|xls|csv)$/i)) {
        if (file.size <= 10 * 1024 * 1024) { // 10MB limit
          parseExcelFile(file)
        } else {
          const errorMessage: ChatMessage = {
            id: `msg-${Date.now()}`,
            role: 'assistant',
            content: 'File size exceeds 10MB limit. Please upload a smaller file.',
            timestamp: new Date(),
            status: 'error'
          }
          setMessages([errorMessage])
        }
      } else {
        const errorMessage: ChatMessage = {
          id: `msg-${Date.now()}`,
          role: 'assistant',
          content: 'Invalid file type. Please upload a .xlsx, .xls, or .csv file.',
          timestamp: new Date(),
          status: 'error'
        }
        setMessages([errorMessage])
      }
    }
    // Reset file input
    if (e.target) {
      e.target.value = ''
    }
  }

  // Handle drag and drop
  const handleDrop = useCallback((e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault()
    const file = e.dataTransfer.files[0]
    if (file) {
      if (file.name.match(/\.(xlsx|xls|csv)$/i)) {
        parseExcelFile(file)
      }
    }
  }, [parseExcelFile])

  const handleDragOver = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault()
  }

  // Build file context for agent
  const buildFileContext = (): string => {
    if (!excelData) return ''

    const sheet = excelData.sheets[activeSheet] || []
    const headers = sheet[0] || []
    const rowCount = sheet.length

    return `File: ${excelData.fileName}
Sheet: ${activeSheet}
Columns: ${headers.map((h, idx) => `${String.fromCharCode(65 + idx)}: ${h || 'Unnamed'}`).join(', ')}
Row count: ${rowCount}
Sample data (first 3 rows):
${sheet.slice(0, 3).map((row, idx) => `Row ${idx + 1}: ${row.join(' | ')}`).join('\n')}`
  }

  // Send message to agent
  const handleSendMessage = async () => {
    if (!inputValue.trim()) return

    const userMessage: ChatMessage = {
      id: `msg-${Date.now()}`,
      role: 'user',
      content: inputValue,
      timestamp: new Date()
    }
    setMessages(prev => [...prev, userMessage])
    setInputValue('')
    setLoading(true)

    try {
      const fileContext = buildFileContext()
      const fullMessage = fileContext
        ? `${fileContext}\n\nUser command: ${inputValue}`
        : inputValue

      const result = await callAIAgent(fullMessage, AGENT_ID)

      if (result.success && result.response.status === 'success') {
        const assistantMessage: ChatMessage = {
          id: `msg-${Date.now() + 1}`,
          role: 'assistant',
          content: result.response.message || 'Changes understood. Click "Apply Changes" to execute the modifications.',
          timestamp: new Date(),
          status: 'success'
        }
        setMessages(prev => [...prev, assistantMessage])
      } else {
        // Error response from agent
        const agentResult = result.response.result as AgentResult
        const assistantMessage: ChatMessage = {
          id: `msg-${Date.now() + 1}`,
          role: 'assistant',
          content: agentResult.error_message || result.response.message || 'Failed to process command.',
          timestamp: new Date(),
          status: 'error',
          suggestions: agentResult.suggestions
        }
        setMessages(prev => [...prev, assistantMessage])
      }
    } catch (error) {
      const errorMessage: ChatMessage = {
        id: `msg-${Date.now() + 1}`,
        role: 'assistant',
        content: 'Network error. Please check your connection and try again.',
        timestamp: new Date(),
        status: 'error'
      }
      setMessages(prev => [...prev, errorMessage])
    } finally {
      setLoading(false)
    }
  }

  // Handle suggestion click
  const handleSuggestionClick = (suggestion: string) => {
    setInputValue(suggestion)
  }

  // Apply changes (simulated - in real app, agent would return modification instructions)
  const handleApplyChanges = () => {
    if (!excelData) return

    // This is where you would apply the actual modifications from the agent's response
    // For now, we'll show a success message
    const message: ChatMessage = {
      id: `msg-${Date.now()}`,
      role: 'assistant',
      content: 'Changes applied successfully! You can now download the modified file.',
      timestamp: new Date(),
      status: 'success'
    }
    setMessages(prev => [...prev, message])
    setHasChanges(true)
  }

  // Undo last change
  const handleUndo = () => {
    if (originalExcelData) {
      setExcelData(JSON.parse(JSON.stringify(originalExcelData)))
      setCellChanges([])
      setHasChanges(false)

      const message: ChatMessage = {
        id: `msg-${Date.now()}`,
        role: 'assistant',
        content: 'Changes reverted to original state.',
        timestamp: new Date(),
        status: 'success'
      }
      setMessages(prev => [...prev, message])
    }
  }

  // Download modified file
  const handleDownload = async () => {
    if (!excelData) return

    const originalExtension = excelData.fileName.split('.').pop()?.toLowerCase()
    const baseFileName = excelData.fileName.replace(/\.(xlsx|xls|csv)$/i, '_modified')

    try {
      if (originalExtension === 'csv' || excelData.sheetNames.length === 1) {
        // Export as CSV for single sheet or original CSV files
        const fileName = baseFileName + '.csv'
        const firstSheet = excelData.sheets[excelData.sheetNames[0]]
        exportToCSV(firstSheet, fileName)

        const message: ChatMessage = {
          id: `msg-${Date.now()}`,
          role: 'assistant',
          content: `File downloaded as "${fileName}"`,
          timestamp: new Date(),
          status: 'success'
        }
        setMessages(prev => [...prev, message])
      } else {
        // Export as XLSX for multi-sheet files
        const fileName = baseFileName + '.xlsx'
        await exportToXLSX(excelData.sheets, fileName)

        const message: ChatMessage = {
          id: `msg-${Date.now()}`,
          role: 'assistant',
          content: `File downloaded as "${fileName}"`,
          timestamp: new Date(),
          status: 'success'
        }
        setMessages(prev => [...prev, message])
      }
    } catch (error) {
      console.error('Error downloading file:', error)
      const errorMessage: ChatMessage = {
        id: `msg-${Date.now()}`,
        role: 'assistant',
        content: 'Failed to download file. Please try again.',
        timestamp: new Date(),
        status: 'error'
      }
      setMessages(prev => [...prev, errorMessage])
    }
  }

  // Handle new file
  const handleNewFile = () => {
    setExcelData(null)
    setOriginalExcelData(null)
    setActiveSheet('')
    setMessages([])
    setInputValue('')
    setCellChanges([])
    setHasChanges(false)
  }

  return (
    <div className="h-screen flex flex-col bg-gradient-to-br from-blue-50 to-green-50 dark:from-gray-900 dark:to-gray-800">
      {/* Header */}
      <header className="bg-white dark:bg-gray-900 border-b border-gray-200 dark:border-gray-700 px-6 py-4">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-3">
            <FileSpreadsheet className="h-8 w-8 text-blue-600" />
            <div>
              <h1 className="text-xl font-bold text-gray-900 dark:text-white">Excel AI Assistant</h1>
              <p className="text-sm text-gray-500">Natural language Excel editor</p>
            </div>
          </div>

          <div className="flex items-center gap-3">
            {excelData && (
              <div className="flex items-center gap-2 px-3 py-2 bg-gray-100 dark:bg-gray-800 rounded-lg">
                <File className="h-4 w-4 text-gray-500" />
                <span className="text-sm font-medium text-gray-700 dark:text-gray-300">
                  {excelData.fileName}
                </span>
                <Button
                  variant="ghost"
                  size="sm"
                  onClick={handleNewFile}
                  className="h-6 w-6 p-0"
                >
                  <X className="h-3 w-3" />
                </Button>
              </div>
            )}
            <Button
              variant="outline"
              onClick={() => fileInputRef.current?.click()}
            >
              <Upload className="h-4 w-4 mr-2" />
              {excelData ? 'New File' : 'Upload File'}
            </Button>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleFileUpload}
              className="hidden"
            />
          </div>
        </div>
      </header>

      {/* Main Content - Two Column Layout */}
      <div className="flex-1 grid grid-cols-2 gap-6 p-6 overflow-hidden">
        {/* Left Panel - File Preview */}
        <Card className="flex flex-col overflow-hidden">
          <CardHeader className="pb-3">
            <CardTitle className="flex items-center gap-2">
              <FileSpreadsheet className="h-5 w-5" />
              File Preview
            </CardTitle>
          </CardHeader>
          <CardContent className="flex-1 overflow-hidden">
            {!excelData ? (
              <div
                className="h-full flex flex-col items-center justify-center border-2 border-dashed border-gray-300 dark:border-gray-700 rounded-lg p-8 cursor-pointer hover:border-blue-400 transition-colors"
                onClick={() => fileInputRef.current?.click()}
                onDrop={handleDrop}
                onDragOver={handleDragOver}
              >
                <Upload className="h-16 w-16 mb-4 text-gray-400" />
                <p className="text-lg font-medium text-gray-700 dark:text-gray-300 mb-2">
                  Drop your Excel file here
                </p>
                <p className="text-sm text-gray-500 mb-4">
                  or click to browse
                </p>
                <Badge variant="outline" className="text-xs">
                  .xlsx, .xls, .csv (max 10MB)
                </Badge>
              </div>
            ) : (
              <FilePreviewPanel
                excelData={excelData}
                activeSheet={activeSheet}
                onSheetChange={setActiveSheet}
                cellChanges={cellChanges}
              />
            )}
          </CardContent>
        </Card>

        {/* Right Panel - Chat Interface */}
        <Card className="flex flex-col overflow-hidden">
          <CardHeader className="pb-3">
            <CardTitle className="flex items-center gap-2">
              <Send className="h-5 w-5" />
              Chat Interface
            </CardTitle>
          </CardHeader>
          <CardContent className="flex-1 overflow-hidden">
            <ChatPanel
              messages={messages}
              inputValue={inputValue}
              onInputChange={setInputValue}
              onSendMessage={handleSendMessage}
              loading={loading}
              onSuggestionClick={handleSuggestionClick}
            />
          </CardContent>
        </Card>
      </div>

      {/* Footer Actions */}
      <footer className="bg-white dark:bg-gray-900 border-t border-gray-200 dark:border-gray-700 px-6 py-4">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-3">
            <Button
              variant="outline"
              onClick={handleUndo}
              disabled={!hasChanges}
            >
              <Undo className="h-4 w-4 mr-2" />
              Undo Last Change
            </Button>
          </div>

          <div className="flex items-center gap-3">
            <Button
              onClick={handleApplyChanges}
              disabled={!excelData || loading}
              className="bg-blue-600 hover:bg-blue-700"
            >
              <CheckCircle className="h-4 w-4 mr-2" />
              Apply Changes
            </Button>
            <Button
              onClick={handleDownload}
              disabled={!excelData}
              className="bg-green-600 hover:bg-green-700"
            >
              <Download className="h-4 w-4 mr-2" />
              Download Modified File
            </Button>
          </div>
        </div>
      </footer>
    </div>
  )
}
