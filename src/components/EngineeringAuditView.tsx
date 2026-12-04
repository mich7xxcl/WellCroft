import React from 'react';
import { AlertTriangle, CheckCircle2, Info, ShieldAlert } from 'lucide-react';
import type { DwopPresentation, EngineeringAuditFlag } from '../types/dwop';

interface EngineeringAuditViewProps {
  presentation: DwopPresentation | null;
  onInjectFlagToActions: (flag: EngineeringAuditFlag) => void;
  onGoToIntake: () => void;
}

export const EngineeringAuditView: React.FC<EngineeringAuditViewProps> = ({
  presentation,
  onInjectFlagToActions,
  onGoToIntake,
}) => {
  if (!presentation) {
    return (
      <div className="max-w-xl mx-auto my-20 bg-white border border-slate-200 rounded-md p-8 text-center">
        <h2 className="text-lg font-bold text-slate-900">Engineering Audit Pending</h2>
        <p className="mt-2 text-sm text-slate-600">
          Run DWOP synthesis on your well package first to view cross-document engineering checks on casing drift, anti-collision SF, ECD margin, NMDC spacing, and T&D limits.
        </p>
        <button
          type="button"
          onClick={onGoToIntake}
          className="mt-5 px-4 py-2 text-sm font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-md transition-colors cursor-pointer"
        >
          Go to Document Intake
        </button>
      </div>
    );
  }

  const flags = presentation.engineeringAuditFlags || [];

  return (
    <div className="max-w-[1200px] mx-auto px-6 py-8 space-y-6">
      <div className="border-b border-slate-200 pb-5 flex flex-col sm:flex-row sm:items-end justify-between gap-4">
        <div>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            Pre-Spud Engineering Cross-Check Audit
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Automated consistency checks performed across {presentation.metadata.wellName} design, BHA, PPFG, torque & drag, and anti-collision/magnetic files.
          </p>
        </div>
        <div className="text-xs text-slate-500 tabular-nums">
          {flags.filter((f) => f.severity === 'critical').length} Critical ·{' '}
          {flags.filter((f) => f.severity === 'warning').length} Watch ·{' '}
          {flags.filter((f) => f.severity === 'info').length} Verified
        </div>
      </div>

      {flags.length === 0 ? (
        <div className="bg-white border border-slate-200 rounded-md p-8 text-center">
          <CheckCircle2 className="w-7 h-7 text-emerald-600 mx-auto mb-2" />
          <p className="text-sm font-semibold text-slate-900">
            No cross-document engineering flags recorded
          </p>
        </div>
      ) : (
        <div className="bg-white border border-slate-200 rounded-md divide-y divide-slate-200">
          {flags.map((flag, idx) => {
            const isCritical = flag.severity === 'critical';
            const isWarning = flag.severity === 'warning';
            return (
              <div key={idx} className="p-5 flex flex-col md:flex-row md:items-start justify-between gap-4">
                <div className="space-y-1.5 max-w-3xl">
                  <div className="flex items-center gap-2 text-xs font-semibold">
                    {isCritical ? (
                      <span className="inline-flex items-center gap-1 text-red-700">
                        <ShieldAlert className="w-4 h-4" />
                        Critical Flag
                      </span>
                    ) : isWarning ? (
                      <span className="inline-flex items-center gap-1 text-amber-700">
                        <AlertTriangle className="w-4 h-4" />
                        Watch Item
                      </span>
                    ) : (
                      <span className="inline-flex items-center gap-1 text-blue-700">
                        <Info className="w-4 h-4" />
                        Engineering Note
                      </span>
                    )}
                    <span aria-hidden="true" className="text-slate-300">
                      ·
                    </span>
                    <span className="text-slate-600">{flag.discipline}</span>
                  </div>

                  <p className="text-sm font-semibold text-slate-900">{flag.finding}</p>
                  <p className="text-sm text-slate-600">
                    <span className="font-medium text-slate-800">Recommended Mitigation: </span>
                    {flag.recommendation}
                  </p>
                </div>

                <button
                  type="button"
                  onClick={() => onInjectFlagToActions(flag)}
                  className="px-3 py-1.5 text-xs font-semibold text-slate-700 bg-slate-100 hover:bg-slate-200 rounded transition-colors whitespace-nowrap shrink-0 cursor-pointer self-start"
                >
                  Add to Action Register Slide
                </button>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};
