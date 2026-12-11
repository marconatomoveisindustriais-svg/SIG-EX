import React, { useEffect, useRef } from 'react';
import {
  Clipboard,
  ClipboardPaste,
  Columns3,
  Copy,
  Eraser,
  Link2,
  ListChecks,
  Merge,
  MessageSquarePlus,
  Paintbrush,
  Rows3,
  Scissors,
  Trash2,
} from 'lucide-react';

interface ContextMenuProps {
  x: number;
  y: number;
  onClose: () => void;
  onCut: () => void;
  onCopy: () => void;
  onPaste: () => void;
  onPasteValues: () => void;
  onInsertRow: () => void;
  onInsertCol: () => void;
  onDeleteRow: () => void;
  onDeleteCol: () => void;
  onClearContents: () => void;
  onClearFormats: () => void;
  onToggleMerge: () => void;
  onOpenComment: () => void;
  onOpenHyperlink: () => void;
  onOpenValidation: () => void;
}

export const ContextMenu: React.FC<ContextMenuProps> = ({
  x,
  y,
  onClose,
  onCut,
  onCopy,
  onPaste,
  onPasteValues,
  onInsertRow,
  onInsertCol,
  onDeleteRow,
  onDeleteCol,
  onClearContents,
  onClearFormats,
  onToggleMerge,
  onOpenComment,
  onOpenHyperlink,
  onOpenValidation,
}) => {
  const menuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const handleDown = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        onClose();
      }
    };
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('mousedown', handleDown);
    window.addEventListener('keydown', handleEsc);
    return () => {
      window.removeEventListener('mousedown', handleDown);
      window.removeEventListener('keydown', handleEsc);
    };
  }, [onClose]);

  const clampedX = Math.max(8, Math.min(x, window.innerWidth - 245));
  const clampedY = Math.max(8, Math.min(y, window.innerHeight - 440));

  const items: Array<
    | { divider: true }
    | { label: string; shortcut?: string; icon: React.ReactNode; action: () => void; danger?: boolean }
  > = [
    { label: 'Recortar', shortcut: 'Ctrl+X', icon: <Scissors className="h-3.5 w-3.5" />, action: onCut },
    { label: 'Copiar', shortcut: 'Ctrl+C', icon: <Copy className="h-3.5 w-3.5" />, action: onCopy },
    { label: 'Colar', shortcut: 'Ctrl+V', icon: <ClipboardPaste className="h-3.5 w-3.5" />, action: onPaste },
    { label: 'Colar somente valores', icon: <Clipboard className="h-3.5 w-3.5" />, action: onPasteValues },
    { divider: true },
    { label: 'Inserir linha acima', icon: <Rows3 className="h-3.5 w-3.5" />, action: onInsertRow },
    { label: 'Inserir coluna à esquerda', icon: <Columns3 className="h-3.5 w-3.5" />, action: onInsertCol },
    { label: 'Excluir linha', icon: <Trash2 className="h-3.5 w-3.5" />, action: onDeleteRow, danger: true },
    { label: 'Excluir coluna', icon: <Trash2 className="h-3.5 w-3.5" />, action: onDeleteCol, danger: true },
    { divider: true },
    { label: 'Mesclar / Desmesclar', icon: <Merge className="h-3.5 w-3.5" />, action: onToggleMerge },
    { label: 'Inserir / Editar nota', icon: <MessageSquarePlus className="h-3.5 w-3.5" />, action: onOpenComment },
    { label: 'Inserir / Editar hiperlink', icon: <Link2 className="h-3.5 w-3.5" />, action: onOpenHyperlink },
    { label: 'Validação de dados (Lista)', icon: <ListChecks className="h-3.5 w-3.5" />, action: onOpenValidation },
    { label: 'Limpar formatação', icon: <Paintbrush className="h-3.5 w-3.5" />, action: onClearFormats },
    { label: 'Limpar conteúdo', shortcut: 'Del', icon: <Eraser className="h-3.5 w-3.5" />, action: onClearContents },
  ];

  return (
    <div
      ref={menuRef}
      style={{ left: clampedX, top: clampedY }}
      className="fixed z-50 w-56 rounded-lg border border-sky-200 bg-white py-1.5 shadow-xl"
    >
      {items.map((item, idx) => {
        if ('divider' in item) {
          return <div key={idx} className="my-1 border-t border-slate-100" />;
        }
        return (
          <button
            key={item.label}
            type="button"
            onClick={() => {
              item.action();
              onClose();
            }}
            className={`flex w-full items-center justify-between px-3 py-1.5 text-left text-xs transition-colors ${
              item.danger
                ? 'text-rose-600 hover:bg-rose-50'
                : 'text-slate-700 hover:bg-sky-50 hover:text-sky-900'
            }`}
          >
            <span className="flex items-center gap-2.5">
              <span className={item.danger ? 'text-rose-500' : 'text-sky-600'}>{item.icon}</span>
              {item.label}
            </span>
            {item.shortcut && <span className="text-[10px] text-slate-400">{item.shortcut}</span>}
          </button>
        );
      })}
    </div>
  );
};
