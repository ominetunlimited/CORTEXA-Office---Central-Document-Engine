import React, { useRef, useState } from 'react';
import { Check, ExternalLink, FileUp, Minus, Shield, ShieldCheck } from 'lucide-react';
import { INTEGRATION_PROVIDERS } from '../../data/templates';
import { Organisation, SessionActor } from '../../types/office';
import { updateOrganisationPolicy } from '../../services/documentService';

interface Props {
  actor: SessionActor;
  org: Organisation;
  onOrgUpdated: (next: Organisation) => void;
  onImportExternalFile: (file: File) => Promise<void>;
  onToast: (msg: string) => void;
}

export function IntegrationHub({ actor, org, onOrgUpdated, onImportExternalFile, onToast }: Props) {
  const [name, setName] = useState(org.name);
  const [line1, setLine1] = useState(org.letterheadLine1 || '');
  const [line2, setLine2] = useState(org.letterheadLine2 || '');
  const [retention, setRetention] = useState(org.retentionYears);
  const [extSharing, setExtSharing] = useState(org.externalSharingAllowed);
  const [aiEnabled, setAiEnabled] = useState(org.aiAssistEnabled);
  const fileRef = useRef<HTMLInputElement>(null);

  const handleSavePolicy = async () => {
    try {
      const updated = await updateOrganisationPolicy(actor, org, {
        name,
        letterheadLine1: line1,
        letterheadLine2: line2,
        retentionYears: Math.max(1, Math.min(100, Number(retention) || 7)),
        externalSharingAllowed: extSharing,
        aiAssistEnabled: aiEnabled,
      });
      onOrgUpdated(updated);
      onToast('Organisation integration & governance policy updated.');
    } catch (e) {
      onToast(`Unable to update policy: ${e instanceof Error ? e.message : 'Error'}`);
    }
  };

  return (
    <div className="p-6 md:p-8 max-w-6xl mx-auto space-y-8">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold text-[#170F42] dark:text-[#F4F1E8]">Universal Office Integration Hub</h1>
          <p className="mt-1 text-sm text-slate-600 dark:text-slate-300 max-w-2xl">
            Connect external office tools through official OAuth 2.0 APIs or exchange files directly using the active DOCX, XLSX, ODS, CSV, and PDF interoperability bridge. CORTEXA never collects external account passwords.
          </p>
        </div>
        <div>
          <input
            ref={fileRef}
            type="file"
            accept=".docx,.docm,.odt,.rtf,.xlsx,.xls,.ods,.csv,.tsv,.pdf,.html,.htm,.md,.txt"
            className="hidden"
            onChange={async (e) => {
              const f = e.target.files?.[0];
              e.target.value = '';
              if (f) await onImportExternalFile(f);
            }}
          />
          <button
            onClick={() => fileRef.current?.click()}
            className="flex items-center gap-2 px-4 py-2 text-xs font-semibold rounded-md bg-[#0B8CD0] text-white hover:bg-[#0977b3]"
          >
            <FileUp className="w-4 h-4" /> Import External File
          </button>
        </div>
      </div>

      {/* Capability Matrix Table */}
      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 dark:border-slate-800 flex items-center justify-between">
          <h2 className="text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8]">Provider Capability &amp; Authentication Matrix</h2>
          <span className="text-xs text-slate-500">Server-side OAuth tokens only · Zero password collection</span>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-xs">
            <thead className="bg-[#FAF9F5] dark:bg-[#170F42] text-slate-600 dark:text-slate-300 border-b border-slate-200 dark:border-slate-800">
              <tr>
                <th className="text-left px-4 py-2.5 font-semibold">Provider</th>
                <th className="text-left px-3 py-2.5 font-semibold">Auth Protocol</th>
                <th className="text-center px-2 py-2.5 font-semibold">Import</th>
                <th className="text-center px-2 py-2.5 font-semibold">Export</th>
                <th className="text-center px-2 py-2.5 font-semibold">Sync API</th>
                <th className="text-center px-2 py-2.5 font-semibold">Embed</th>
                <th className="text-left px-4 py-2.5 font-semibold">Current State</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
              {INTEGRATION_PROVIDERS.map((p) => (
                <tr key={p.id} className="hover:bg-slate-50 dark:hover:bg-slate-900/40">
                  <td className="px-4 py-3">
                    <div className="font-semibold text-[#170F42] dark:text-[#F4F1E8]">{p.name}</div>
                    <div className="text-[11px] text-slate-500 mt-0.5">{p.supportedFormats.join(' · ')}</div>
                  </td>
                  <td className="px-3 py-3 text-slate-600 dark:text-slate-300">{p.authProtocol}</td>
                  <td className="px-2 py-3 text-center">{capIcon(p.importCopy)}</td>
                  <td className="px-2 py-3 text-center">{capIcon(p.exportCopy)}</td>
                  <td className="px-2 py-3 text-center">{capIcon(p.syncApi)}</td>
                  <td className="px-2 py-3 text-center">{capIcon(p.embedSupported)}</td>
                  <td className="px-4 py-3">
                    <div className={`font-medium ${p.status === 'local_bridge' ? 'text-emerald-700 dark:text-emerald-400' : 'text-amber-700 dark:text-amber-300'}`}>
                      {p.status === 'local_bridge' ? 'Local File Bridge Active' : 'Requires Server OAuth Setup'}
                    </div>
                    <p className="text-[11px] text-slate-500 dark:text-slate-400 mt-0.5 max-w-xs">{p.setupNote}</p>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* Organisation Governance & Letterhead Policy */}
      <div className="bg-white dark:bg-[#120C34] border border-slate-200 dark:border-slate-800 rounded-lg p-5 space-y-4">
        <div className="flex items-center gap-2">
          <ShieldCheck className="w-4 h-4 text-[#0B8CD0]" />
          <h2 className="text-sm font-semibold text-[#170F42] dark:text-[#F4F1E8]">Organisation Policy &amp; Institutional Letterhead</h2>
        </div>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-4 text-xs">
          <label className="space-y-1">
            <span className="font-medium text-slate-600 dark:text-slate-300">Organisation Name</span>
            <input value={name} onChange={(e) => setName(e.target.value)} className="w-full px-3 py-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]" />
          </label>
          <label className="space-y-1">
            <span className="font-medium text-slate-600 dark:text-slate-300">Default Retention (Years)</span>
            <input type="number" min={1} max={100} value={retention} onChange={(e) => setRetention(Number(e.target.value))} className="w-full px-3 py-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42] tabular-nums" />
          </label>
          <label className="space-y-1">
            <span className="font-medium text-slate-600 dark:text-slate-300">Letterhead Heading</span>
            <input value={line1} onChange={(e) => setLine1(e.target.value)} className="w-full px-3 py-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]" />
          </label>
          <label className="space-y-1">
            <span className="font-medium text-slate-600 dark:text-slate-300">Letterhead Subtitle</span>
            <input value={line2} onChange={(e) => setLine2(e.target.value)} className="w-full px-3 py-2 rounded border border-slate-300 dark:border-slate-700 bg-white dark:bg-[#170F42]" />
          </label>
        </div>
        <div className="flex flex-wrap gap-6 pt-1 text-xs">
          <label className="flex items-center gap-2 text-slate-700 dark:text-slate-200">
            <input type="checkbox" checked={extSharing} onChange={(e) => setExtSharing(e.target.checked)} />
            Allow external collaborator sharing (restricted per document)
          </label>
          <label className="flex items-center gap-2 text-slate-700 dark:text-slate-200">
            <input type="checkbox" checked={aiEnabled} onChange={(e) => setAiEnabled(e.target.checked)} />
            Enable optional AI writing assistance (off by default for confidentiality)
          </label>
        </div>
        <div className="flex items-center justify-between pt-2 border-t border-slate-200 dark:border-slate-800">
          <div className="flex items-center gap-1.5 text-[11px] text-slate-500">
            <Shield className="w-3.5 h-3.5" />
            Policies persist under <code className="font-mono">/organisations/{org.id}</code>
          </div>
          <button onClick={handleSavePolicy} className="px-4 py-2 text-xs font-semibold rounded bg-[#170F42] text-[#F4F1E8] hover:opacity-90 flex items-center gap-1.5">
            Save Policy
          </button>
        </div>
      </div>

      <div className="p-4 rounded-lg border border-slate-200 dark:border-slate-800 bg-[#FAF9F5] dark:bg-[#170F42]/60 text-xs text-slate-600 dark:text-slate-300 flex items-start gap-3">
        <ExternalLink className="w-4 h-4 text-[#0B8CD0] shrink-0 mt-0.5" />
        <p>
          <strong>OAuth Integration Architecture:</strong> To activate live Microsoft Graph or Google Drive sync in production, register server-side OAuth credentials using least-privilege scopes (<code className="font-mono">drive.file</code>, <code className="font-mono">Files.ReadWrite</code>) and store encrypted refresh tokens exclusively server-side.
        </p>
      </div>
    </div>
  );
}

function capIcon(supported: boolean) {
  return supported ? (
    <Check className="w-4 h-4 text-emerald-600 inline-block" aria-label="Supported" />
  ) : (
    <Minus className="w-4 h-4 text-slate-300 dark:text-slate-600 inline-block" aria-label="Not supported" />
  );
}
