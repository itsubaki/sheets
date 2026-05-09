import { SpreadsheetCanvas } from '@/components/spreadsheet/spreadsheet-canvas';

export default function Home() {
  return (
    <main className="flex h-screen flex-col bg-background">
      {/* Header */}
      <header className="flex items-center justify-between border-b border-border bg-card px-4 py-2">
        <div className="flex items-center gap-3">
          <div className="flex h-8 w-8 items-center justify-center rounded bg-primary text-primary-foreground">
            <svg
              width="20"
              height="20"
              viewBox="0 0 24 24"
              fill="none"
              stroke="currentColor"
              strokeWidth="2"
            >
              <rect x="3" y="3" width="18" height="18" rx="2" />
              <path d="M3 9h18" />
              <path d="M3 15h18" />
              <path d="M9 3v18" />
              <path d="M15 3v18" />
            </svg>
          </div>
          <div>
            <h1 className="font-semibold text-foreground">Spreadsheet</h1>
            <p className="text-xs text-muted-foreground">Untitled spreadsheet</p>
          </div>
        </div>
        <div className="flex items-center gap-2 text-sm text-muted-foreground">
          <span className="hidden sm:inline">Use arrow keys to navigate</span>
          <span className="hidden sm:inline">•</span>
          <span className="hidden sm:inline">Enter to edit</span>
          <span className="hidden sm:inline">•</span>
          <span>Formulas: =SUM, =AVERAGE, =MIN, =MAX, =COUNT</span>
        </div>
      </header>

      {/* Spreadsheet */}
      <div className="flex-1">
        <SpreadsheetCanvas />
      </div>
    </main>
  );
}
