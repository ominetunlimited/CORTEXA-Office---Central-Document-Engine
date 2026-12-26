import React, { useEffect, useState } from 'react';
import { CloudOff, Download, RefreshCw, Wifi, X } from 'lucide-react';

interface BeforeInstallPromptEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: 'accepted' | 'dismissed'; platform: string }>;
}

export function useOnlineStatus(): boolean {
  const [isOnline, setIsOnline] = useState(
    typeof navigator !== 'undefined' ? navigator.onLine : true,
  );

  useEffect(() => {
    const handleOnline = () => setIsOnline(true);
    const handleOffline = () => setIsOnline(false);

    window.addEventListener('online', handleOnline);
    window.addEventListener('offline', handleOffline);
    return () => {
      window.removeEventListener('online', handleOnline);
      window.removeEventListener('offline', handleOffline);
    };
  }, []);

  return isOnline;
}

export function usePWAInstall() {
  const [deferredPrompt, setDeferredPrompt] = useState<BeforeInstallPromptEvent | null>(null);
  const [isInstalled, setIsInstalled] = useState(false);
  const [isIOS, setIsIOS] = useState(false);

  useEffect(() => {
    const isStandalone =
      window.matchMedia('(display-mode: standalone)').matches ||
      (window.navigator as unknown as { standalone?: boolean }).standalone === true;
    setIsInstalled(isStandalone);

    const ua = window.navigator.userAgent.toLowerCase();
    setIsIOS(/iphone|ipad|ipod/.test(ua));

    const onBeforeInstall = (e: Event) => {
      e.preventDefault();
      setDeferredPrompt(e as BeforeInstallPromptEvent);
    };
    const onInstalled = () => {
      setIsInstalled(true);
      setDeferredPrompt(null);
    };

    window.addEventListener('beforeinstallprompt', onBeforeInstall);
    window.addEventListener('appinstalled', onInstalled);
    return () => {
      window.removeEventListener('beforeinstallprompt', onBeforeInstall);
      window.removeEventListener('appinstalled', onInstalled);
    };
  }, []);

  const install = async () => {
    if (!deferredPrompt) return false;
    await deferredPrompt.prompt();
    const { outcome } = await deferredPrompt.userChoice;
    if (outcome === 'accepted') {
      setIsInstalled(true);
      setDeferredPrompt(null);
      return true;
    }
    return false;
  };

  return {
    isInstallable: Boolean(deferredPrompt),
    isInstalled,
    isIOS,
    install,
  };
}

export const PWAInstallButton: React.FC = () => {
  const { isInstallable, isInstalled, isIOS, install } = usePWAInstall();
  const [showIOSGuide, setShowIOSGuide] = useState(false);

  if (isInstalled) return null;

  if (isInstallable) {
    return (
      <button
        type="button"
        onClick={() => void install()}
        className="flex items-center gap-1.5 px-2.5 py-1.5 text-[11px] font-semibold rounded-md bg-[#0B8CD0] text-white hover:bg-[#0977b3] transition whitespace-nowrap"
        title="Install CORTEXA Office for offline desktop and mobile use"
      >
        <Download className="w-3.5 h-3.5" /> Install App
      </button>
    );
  }

  if (isIOS) {
    return (
      <>
        <button
          type="button"
          onClick={() => setShowIOSGuide(true)}
          className="flex items-center gap-1.5 px-2.5 py-1.5 text-[11px] font-medium rounded-md border border-slate-300 dark:border-slate-700 text-[#170F42] dark:text-[#F4F1E8] hover:bg-slate-50 dark:hover:bg-slate-800 whitespace-nowrap"
        >
          <Download className="w-3.5 h-3.5" /> Install
        </button>

        {showIOSGuide && (
          <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 p-4">
            <div className="w-full max-w-sm rounded-lg bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-700 p-5 space-y-3 text-xs">
              <div className="flex items-center justify-between">
                <h3 className="text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8]">Install CORTEXA Office</h3>
                <button type="button" onClick={() => setShowIOSGuide(false)}>
                  <X className="w-4 h-4 text-slate-400" />
                </button>
              </div>
              <p className="text-slate-600 dark:text-slate-300 leading-relaxed">
                1. Tap the <strong>Share</strong> button in Safari&apos;s toolbar.<br />
                2. Scroll down and select <strong>Add to Home Screen</strong>.<br />
                3. CORTEXA Office launches offline like a native app.
              </p>
              <button
                type="button"
                onClick={() => setShowIOSGuide(false)}
                className="w-full py-2 rounded-md bg-[#170F42] text-[#F4F1E8] font-semibold"
              >
                Done
              </button>
            </div>
          </div>
        )}
      </>
    );
  }

  return null;
};

export const OfflineSyncBadge: React.FC<{
  pendingCount: number;
  syncing: boolean;
  onSyncNow: () => void;
}> = ({ pendingCount, syncing, onSyncNow }) => {
  const isOnline = useOnlineStatus();

  if (!isOnline) {
    return (
      <div className="flex items-center gap-1.5 px-2.5 py-1 rounded-md border border-amber-300 bg-amber-50 dark:bg-amber-950/50 dark:border-amber-800 text-[11px] font-medium text-amber-900 dark:text-amber-200 whitespace-nowrap">
        <CloudOff className="w-3.5 h-3.5 shrink-0" />
        <span>Offline{pendingCount > 0 ? ` · ${pendingCount} queued` : ''}</span>
      </div>
    );
  }

  if (pendingCount > 0) {
    return (
      <button
        type="button"
        onClick={onSyncNow}
        disabled={syncing}
        className="flex items-center gap-1.5 px-2.5 py-1 rounded-md border border-[#0B8CD0]/40 bg-[#0B8CD0]/10 text-[11px] font-medium text-[#0B8CD0] hover:bg-[#0B8CD0]/20 whitespace-nowrap disabled:opacity-60"
        title="Replay queued offline edits to cloud storage"
      >
        <RefreshCw className={`w-3.5 h-3.5 ${syncing ? 'animate-spin' : ''}`} />
        <span>{syncing ? 'Syncing…' : `Sync ${pendingCount}`}</span>
      </button>
    );
  }

  return (
    <div
      className="hidden md:flex items-center gap-1 px-2 py-1 text-[11px] text-emerald-700 dark:text-emerald-400 whitespace-nowrap"
      title="Connected and ready for offline fallback"
    >
      <Wifi className="w-3.5 h-3.5" />
      <span>Online</span>
    </div>
  );
};
