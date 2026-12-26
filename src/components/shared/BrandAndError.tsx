import React from 'react';

export function CortexaMark({ className = 'w-7 h-7' }: { className?: string }) {
  return (
    <svg viewBox="0 0 36 36" fill="none" className={className} aria-hidden="true">
      <rect x="2" y="2" width="32" height="32" rx="7" fill="#170F42" stroke="#05E1F7" strokeWidth="1.5" />
      <path d="M23.5 12.2C21.9 10.7 19.7 9.9 17.3 10C12.9 10.2 9.5 13.7 9.5 18C9.5 22.4 13.1 26 17.5 26C19.8 26 21.9 25.1 23.5 23.6" stroke="#F4F1E8" strokeWidth="2.6" strokeLinecap="round" />
      <path d="M18.5 14.5L26.5 18L18.5 21.5" stroke="#05E1F7" strokeWidth="2.2" strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

interface EBState {
  hasError: boolean;
  message: string;
}

export class ErrorBoundary extends React.Component<{ children: React.ReactNode }, EBState> {
  constructor(props: { children: React.ReactNode }) {
    super(props);
    this.state = { hasError: false, message: '' };
  }

  static getDerivedStateFromError(error: Error): EBState {
    return { hasError: true, message: error.message };
  }

  render() {
    if (this.state.hasError) {
      return (
        <div className="min-h-screen flex items-center justify-center bg-[#F4F1E8] dark:bg-[#0B081F] p-8">
          <div className="max-w-lg w-full bg-white dark:bg-[#170F42] border border-slate-200 dark:border-slate-700 rounded-lg p-6">
            <h2 className="text-lg font-semibold text-[#170F42] dark:text-[#F4F1E8]">Workspace Recovery Required</h2>
            <p className="mt-2 text-sm text-slate-600 dark:text-slate-300 break-words">{this.state.message}</p>
            <button
              onClick={() => window.location.reload()}
              className="mt-4 px-4 py-2 text-xs font-semibold bg-[#0B8CD0] text-white rounded-md hover:bg-[#0977b3]"
            >
              Reload Workspace
            </button>
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}
