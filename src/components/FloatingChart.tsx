import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  BarChart3,
  BarChartHorizontal,
  CircleDot,
  LineChart,
  PieChart,
  SlidersHorizontal,
  Trash2,
  TrendingUp,
} from 'lucide-react';
import {
  ChartConfig,
  ChartPalette,
  ChartType,
  EvaluatedCell,
  Sheet,
} from '../types/spreadsheet';
import { cellKey, parseA1Range } from '../utils/cellCoords';

interface FloatingChartProps {
  chart: ChartConfig;
  sheet: Sheet;
  evaluatedMap: Record<string, EvaluatedCell>;
  isSelected: boolean;
  onSelect: () => void;
  onUpdate: (updated: ChartConfig) => void;
  onDelete: () => void;
}

const CHART_PALETTES: Record<ChartPalette, { label: string; colors: string[] }> = {
  sky: {
    label: 'Azul Celeste',
    colors: ['#0EA5E9', '#38BDF8', '#0284C7', '#7DD3FC', '#0369A1', '#60A5FA', '#2563EB', '#93C5FD'],
  },
  emerald: {
    label: 'Esmeralda',
    colors: ['#10B981', '#34D399', '#059669', '#6EE7B7', '#047857', '#14B8A6', '#0D9488', '#5EEAD4'],
  },
  amber: {
    label: 'Âmbar Solar',
    colors: ['#F59E0B', '#FBBF24', '#D97706', '#FCD34D', '#B45309', '#FB923C', '#EA580C', '#FDBA74'],
  },
  violet: {
    label: 'Violeta',
    colors: ['#8B5CF6', '#A78BFA', '#7C3AED', '#C4B5FD', '#6D28D9', '#6366F1', '#4F46E5', '#A5B4FC'],
  },
  slate: {
    label: 'Ardósia',
    colors: ['#334155', '#475569', '#1E293B', '#64748B', '#0F172A', '#94A3B8', '#0284C7', '#CBD5E1'],
  },
};

function formatCompactAxis(val: number): string {
  const abs = Math.abs(val);
  if (abs >= 1_000_000) return `${(val / 1_000_000).toFixed(1).replace('.', ',')}M`;
  if (abs >= 10_000) return `${(val / 1_000).toFixed(1).replace('.', ',')}k`;
  return Math.round(val).toLocaleString('pt-BR');
}

export const FloatingChart: React.FC<FloatingChartProps> = ({
  chart,
  evaluatedMap,
  isSelected,
  onSelect,
  onUpdate,
  onDelete,
}) => {
  const [hoveredIdx, setHoveredIdx] = useState<number | null>(null);
  const [showSettings, setShowSettings] = useState(false);
  const [draftLabelRange, setDraftLabelRange] = useState(chart.labelRange);
  const [draftDataRange, setDraftDataRange] = useState(chart.dataRange);
  const [rangeError, setRangeError] = useState<string | null>(null);

  const dragRef = useRef<{ startX: number; startY: number; origX: number; origY: number } | null>(
    null
  );
  const resizeRef = useRef<{
    startX: number;
    startY: number;
    origW: number;
    origH: number;
  } | null>(null);

  useEffect(() => {
    setDraftLabelRange(chart.labelRange);
    setDraftDataRange(chart.dataRange);
    setRangeError(null);
  }, [chart.labelRange, chart.dataRange]);

  const paletteKey: ChartPalette = chart.palette || 'sky';
  const colors = CHART_PALETTES[paletteKey]?.colors || CHART_PALETTES.sky.colors;
  const primaryColor = colors[2] || colors[0];
  const areaFillColor = colors[1] || colors[0];

  const seriesData = useMemo(() => {
    const labelRng = parseA1Range(chart.labelRange);
    const dataRng = parseA1Range(chart.dataRange);
    if (!dataRng) return [];

    const labels: string[] = [];
    if (labelRng) {
      for (let r = labelRng.startRow; r <= labelRng.endRow; r++) {
        for (let c = labelRng.startCol; c <= labelRng.endCol; c++) {
          const ev = evaluatedMap[cellKey(r, c)];
          labels.push(ev?.formatted || `${r + 1}`);
        }
      }
    }

    const items: { label: string; value: number; formatted: string }[] = [];
    let idx = 0;
    for (let r = dataRng.startRow; r <= dataRng.endRow; r++) {
      for (let c = dataRng.startCol; c <= dataRng.endCol; c++) {
        const ev = evaluatedMap[cellKey(r, c)];
        const val = typeof ev?.value === 'number' && Number.isFinite(ev.value) ? ev.value : 0;
        items.push({
          label: labels[idx] || `Item ${idx + 1}`,
          value: val,
          formatted: ev?.formatted || val.toLocaleString('pt-BR'),
        });
        idx++;
      }
    }
    return items;
  }, [chart.labelRange, chart.dataRange, evaluatedMap]);

  const handleMouseDownDrag = (e: React.MouseEvent) => {
    e.stopPropagation();
    onSelect();
    dragRef.current = {
      startX: e.clientX,
      startY: e.clientY,
      origX: chart.x,
      origY: chart.y,
    };

    const onMove = (me: MouseEvent) => {
      if (!dragRef.current) return;
      const dx = me.clientX - dragRef.current.startX;
      const dy = me.clientY - dragRef.current.startY;
      onUpdate({
        ...chart,
        x: Math.max(40, dragRef.current.origX + dx),
        y: Math.max(28, dragRef.current.origY + dy),
      });
    };

    const onUp = () => {
      dragRef.current = null;
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const handleMouseDownResize = (e: React.MouseEvent) => {
    e.stopPropagation();
    resizeRef.current = {
      startX: e.clientX,
      startY: e.clientY,
      origW: chart.width,
      origH: chart.height,
    };
    const onMove = (me: MouseEvent) => {
      if (!resizeRef.current) return;
      const dw = me.clientX - resizeRef.current.startX;
      const dh = me.clientY - resizeRef.current.startY;
      onUpdate({
        ...chart,
        width: Math.max(340, resizeRef.current.origW + dw),
        height: Math.max(230, resizeRef.current.origH + dh),
      });
    };
    const onUp = () => {
      resizeRef.current = null;
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  const rawMin = seriesData.length > 0 ? Math.min(0, ...seriesData.map((d) => d.value)) : 0;
  const rawMax = seriesData.length > 0 ? Math.max(0, ...seriesData.map((d) => d.value)) : 1;
  const span = rawMax - rawMin || 1;
  const positiveTotal = seriesData.reduce((s, d) => s + Math.max(0, d.value), 0);

  const svgW = Math.max(240, chart.width - 32);
  const svgH = Math.max(140, chart.height - 88);

  const chartTypes: { id: ChartType; icon: React.ReactNode; label: string }[] = [
    { id: 'column', icon: <BarChart3 className="h-3.5 w-3.5" />, label: 'Colunas' },
    { id: 'bar', icon: <BarChartHorizontal className="h-3.5 w-3.5" />, label: 'Barras' },
    { id: 'line', icon: <LineChart className="h-3.5 w-3.5" />, label: 'Linha' },
    { id: 'area', icon: <TrendingUp className="h-3.5 w-3.5" />, label: 'Área' },
    { id: 'pie', icon: <PieChart className="h-3.5 w-3.5" />, label: 'Pizza' },
    { id: 'doughnut', icon: <CircleDot className="h-3.5 w-3.5" />, label: 'Rosca' },
  ];

  const applyRangeSettings = () => {
    const cleanData = draftDataRange.trim().toUpperCase();
    const cleanLabels = draftLabelRange.trim().toUpperCase();
    if (!parseA1Range(cleanData)) {
      setRangeError('Informe um intervalo de valores válido (ex: B2:B10).');
      return;
    }
    if (cleanLabels && !parseA1Range(cleanLabels)) {
      setRangeError('Informe um intervalo de rótulos válido (ex: A2:A10).');
      return;
    }
    setRangeError(null);
    onUpdate({
      ...chart,
      labelRange: cleanLabels,
      dataRange: cleanData,
    });
    setShowSettings(false);
  };

  return (
    <div
      style={{
        left: chart.x,
        top: chart.y,
        width: chart.width,
        height: chart.height,
      }}
      onMouseDown={handleMouseDownDrag}
      className={`absolute z-20 flex flex-col rounded-xl bg-white shadow-md transition-shadow ${
        isSelected ? 'ring-2 ring-sky-500 shadow-lg' : 'border border-sky-200/80'
      }`}
    >
      {/* Header */}
      <div className="flex cursor-move items-center justify-between gap-2 border-b border-slate-100 px-3.5 py-2">
        <input
          type="text"
          value={chart.title}
          onMouseDown={(e) => e.stopPropagation()}
          onChange={(e) => onUpdate({ ...chart, title: e.target.value })}
          className="min-w-0 flex-1 bg-transparent text-xs font-semibold text-slate-800 outline-none focus:text-sky-700"
        />
        <div
          className="flex shrink-0 items-center gap-0.5"
          onMouseDown={(e) => e.stopPropagation()}
        >
          {chartTypes.map((ct) => (
            <button
              key={ct.id}
              type="button"
              title={ct.label}
              onClick={() => onUpdate({ ...chart, type: ct.id })}
              className={`rounded p-1 transition-colors ${
                chart.type === ct.id
                  ? 'bg-sky-100 text-sky-700'
                  : 'text-slate-400 hover:bg-slate-100 hover:text-slate-700'
              }`}
            >
              {ct.icon}
            </button>
          ))}
          <button
            type="button"
            title="Configurar dados e cores do gráfico"
            onClick={() => setShowSettings((v) => !v)}
            className={`ml-0.5 rounded p-1 transition-colors ${
              showSettings
                ? 'bg-sky-600 text-white'
                : 'text-slate-400 hover:bg-slate-100 hover:text-sky-700'
            }`}
          >
            <SlidersHorizontal className="h-3.5 w-3.5" />
          </button>
          <button
            type="button"
            title="Excluir Gráfico"
            onClick={onDelete}
            className="ml-0.5 rounded p-1 text-slate-400 transition-colors hover:bg-rose-50 hover:text-rose-600"
          >
            <Trash2 className="h-3.5 w-3.5" />
          </button>
        </div>
      </div>

      {/* Inline Chart Settings Drawer */}
      {showSettings && (
        <div
          onMouseDown={(e) => e.stopPropagation()}
          className="border-b border-sky-100 bg-sky-50/80 px-3.5 py-2.5 text-[11px]"
        >
          <div className="grid grid-cols-2 gap-2">
            <div>
              <label className="mb-0.5 block font-medium text-slate-600">Intervalo de Rótulos</label>
              <input
                type="text"
                value={draftLabelRange}
                onChange={(e) => setDraftLabelRange(e.target.value)}
                placeholder="Ex: A2:A8"
                className="font-mono-grid w-full rounded border border-sky-200 bg-white px-2 py-1 text-[11px] uppercase outline-none focus:border-sky-500"
              />
            </div>
            <div>
              <label className="mb-0.5 block font-medium text-slate-600">Intervalo de Valores</label>
              <input
                type="text"
                value={draftDataRange}
                onChange={(e) => setDraftDataRange(e.target.value)}
                placeholder="Ex: B2:B8"
                className="font-mono-grid w-full rounded border border-sky-200 bg-white px-2 py-1 text-[11px] uppercase outline-none focus:border-sky-500"
              />
            </div>
          </div>

          <div className="mt-2 flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-1.5">
              <span className="text-[10px] font-medium text-slate-500">Paleta:</span>
              {(Object.keys(CHART_PALETTES) as ChartPalette[]).map((pk) => (
                <button
                  key={pk}
                  type="button"
                  title={CHART_PALETTES[pk].label}
                  onClick={() => onUpdate({ ...chart, palette: pk })}
                  style={{ backgroundColor: CHART_PALETTES[pk].colors[0] }}
                  className={`h-4 w-4 rounded-full border border-white shadow-sm ${
                    paletteKey === pk ? 'ring-2 ring-sky-600 ring-offset-1' : 'opacity-75 hover:opacity-100'
                  }`}
                />
              ))}
              <label className="ml-2 flex cursor-pointer items-center gap-1 text-[11px] text-slate-700">
                <input
                  type="checkbox"
                  checked={!!chart.showValues}
                  onChange={(e) => onUpdate({ ...chart, showValues: e.target.checked })}
                  className="rounded accent-sky-600"
                />
                Rótulos
              </label>
            </div>

            <button
              type="button"
              onClick={applyRangeSettings}
              className="rounded bg-sky-600 px-2.5 py-1 text-[11px] font-medium text-white hover:bg-sky-700"
            >
              Aplicar Dados
            </button>
          </div>
          {rangeError && <p className="mt-1 text-[10px] font-medium text-rose-600">{rangeError}</p>}
        </div>
      )}

      {/* Chart Canvas */}
      <div className="relative flex-1 overflow-hidden p-3.5" onMouseDown={(e) => e.stopPropagation()}>
        {seriesData.length === 0 ? (
          <div className="flex h-full items-center justify-center text-center text-xs text-slate-400">
            Selecione um intervalo numérico válido para o gráfico.
          </div>
        ) : chart.type === 'pie' || chart.type === 'doughnut' ? (
          <div className="flex h-full items-center justify-around gap-3">
            {(() => {
              const diameter = Math.max(90, Math.min(svgW * 0.52, svgH - 8));
              const safeTotal = positiveTotal > 0 ? positiveTotal : 1;
              let cumAngle = -Math.PI / 2;

              return (
                <div className="relative flex shrink-0 items-center justify-center">
                  <svg width={diameter} height={diameter} viewBox="-1.08 -1.08 2.16 2.16">
                    {positiveTotal <= 0 ? (
                      <circle cx={0} cy={0} r={1} fill="#E2E8F0" />
                    ) : (
                      seriesData.map((d, i) => {
                        const val = Math.max(0, d.value);
                        if (val === 0) return null;
                        const slice = (val / safeTotal) * Math.PI * 2;
                        if (slice >= Math.PI * 1.999) {
                          return (
                            <circle
                              key={i}
                              cx={0}
                              cy={0}
                              r={1}
                              fill={colors[i % colors.length]}
                              className="cursor-pointer transition-opacity hover:opacity-85"
                              onMouseEnter={() => setHoveredIdx(i)}
                              onMouseLeave={() => setHoveredIdx(null)}
                            />
                          );
                        }
                        const x1 = Math.cos(cumAngle);
                        const y1 = Math.sin(cumAngle);
                        const x2 = Math.cos(cumAngle + slice);
                        const y2 = Math.sin(cumAngle + slice);
                        const largeArc = slice > Math.PI ? 1 : 0;
                        const path = `M 0 0 L ${x1} ${y1} A 1 1 0 ${largeArc} 1 ${x2} ${y2} Z`;
                        cumAngle += slice;
                        return (
                          <path
                            key={i}
                            d={path}
                            fill={colors[i % colors.length]}
                            stroke="#ffffff"
                            strokeWidth={0.03}
                            className="cursor-pointer transition-opacity hover:opacity-85"
                            onMouseEnter={() => setHoveredIdx(i)}
                            onMouseLeave={() => setHoveredIdx(null)}
                          />
                        );
                      })
                    )}
                    {chart.type === 'doughnut' && (
                      <>
                        <circle cx={0} cy={0} r={0.54} fill="#ffffff" />
                        <text
                          x={0}
                          y={-0.06}
                          textAnchor="middle"
                          className="fill-slate-400 text-[0.17px] font-medium"
                        >
                          Total
                        </text>
                        <text
                          x={0}
                          y={0.18}
                          textAnchor="middle"
                          className="fill-slate-800 text-[0.23px] font-bold"
                        >
                          {formatCompactAxis(positiveTotal)}
                        </text>
                      </>
                    )}
                  </svg>
                </div>
              );
            })()}
            <div className="flex max-h-full min-w-0 flex-col gap-1 overflow-y-auto pr-1 text-[11px]">
              {seriesData.map((d, i) => {
                const pct =
                  positiveTotal > 0 ? Math.round((Math.max(0, d.value) / positiveTotal) * 100) : 0;
                return (
                  <div
                    key={i}
                    onMouseEnter={() => setHoveredIdx(i)}
                    onMouseLeave={() => setHoveredIdx(null)}
                    className={`flex items-center gap-2 rounded px-1.5 py-0.5 ${
                      hoveredIdx === i ? 'bg-sky-50' : ''
                    }`}
                  >
                    <span
                      className="h-2.5 w-2.5 shrink-0 rounded-sm"
                      style={{ backgroundColor: colors[i % colors.length] }}
                    />
                    <span className="max-w-[92px] truncate text-slate-600">{d.label}</span>
                    <span className="font-mono-grid ml-auto font-medium text-slate-800">
                      {chart.showValues ? `${d.formatted} (${pct}%)` : d.formatted}
                    </span>
                  </div>
                );
              })}
            </div>
          </div>
        ) : chart.type === 'bar' ? (
          /* Horizontal Bar Chart */
          <svg width="100%" height="100%" viewBox={`0 0 ${svgW} ${svgH}`} className="overflow-visible">
            {(() => {
              const labelW = Math.min(115, Math.max(66, svgW * 0.25));
              const plotRight = svgW - (chart.showValues ? 44 : 14);
              const plotW = Math.max(60, plotRight - labelW);
              const plotTop = 8;
              const plotBottom = svgH - 22;
              const plotH = Math.max(40, plotBottom - plotTop);
              const zeroX = labelW + ((0 - rawMin) / span) * plotW;

              const ticks = [0, 0.25, 0.5, 0.75, 1];
              const slotH = plotH / seriesData.length;
              const barH = Math.min(26, Math.max(6, slotH * 0.62));

              return (
                <>
                  {ticks.map((t) => {
                    const x = labelW + t * plotW;
                    const tickVal = rawMin + t * span;
                    return (
                      <g key={t}>
                        <line
                          x1={x}
                          y1={plotTop}
                          x2={x}
                          y2={plotBottom}
                          stroke="#E2E8F0"
                          strokeDasharray="3 3"
                        />
                        <text
                          x={x}
                          y={svgH - 6}
                          textAnchor="middle"
                          className="fill-slate-400 text-[9px]"
                        >
                          {formatCompactAxis(tickVal)}
                        </text>
                      </g>
                    );
                  })}
                  <line x1={zeroX} y1={plotTop} x2={zeroX} y2={plotBottom} stroke="#CBD5E1" />

                  {seriesData.map((d, i) => {
                    const y = plotTop + i * slotH + (slotH - barH) / 2;
                    const valX = labelW + ((d.value - rawMin) / span) * plotW;
                    const rectX = Math.min(zeroX, valX);
                    const rectW = Math.max(2, Math.abs(valX - zeroX));
                    return (
                      <g
                        key={i}
                        onMouseEnter={() => setHoveredIdx(i)}
                        onMouseLeave={() => setHoveredIdx(null)}
                        className="cursor-pointer"
                      >
                        <text
                          x={labelW - 6}
                          y={y + barH / 2 + 3}
                          textAnchor="end"
                          className="fill-slate-600 text-[9.5px]"
                        >
                          {d.label.length > 13 ? `${d.label.slice(0, 12)}…` : d.label}
                        </text>
                        <rect
                          x={rectX}
                          y={y}
                          width={rectW}
                          height={barH}
                          rx={3}
                          fill={hoveredIdx === i ? primaryColor : colors[i % colors.length]}
                        />
                        {chart.showValues && (
                          <text
                            x={d.value >= 0 ? rectX + rectW + 4 : rectX - 4}
                            y={y + barH / 2 + 3}
                            textAnchor={d.value >= 0 ? 'start' : 'end'}
                            className="fill-slate-600 text-[9px] font-medium"
                          >
                            {formatCompactAxis(d.value)}
                          </text>
                        )}
                      </g>
                    );
                  })}
                </>
              );
            })()}
          </svg>
        ) : (
          /* Column, Line & Area Charts */
          <svg width="100%" height="100%" viewBox={`0 0 ${svgW} ${svgH}`} className="overflow-visible">
            {(() => {
              const plotTop = chart.showValues ? 16 : 8;
              const plotBottom = svgH - 26;
              const plotH = Math.max(40, plotBottom - plotTop);
              const zeroY = plotBottom - ((0 - rawMin) / span) * plotH;

              return (
                <>
                  {[0, 0.25, 0.5, 0.75, 1].map((t) => {
                    const y = plotBottom - t * plotH;
                    const tickVal = rawMin + t * span;
                    return (
                      <g key={t}>
                        <line
                          x1={42}
                          y1={y}
                          x2={svgW - 8}
                          y2={y}
                          stroke="#E2E8F0"
                          strokeDasharray="3 3"
                        />
                        <text x={36} y={y + 3} textAnchor="end" className="fill-slate-400 text-[9px]">
                          {formatCompactAxis(tickVal)}
                        </text>
                      </g>
                    );
                  })}
                  <line x1={42} y1={zeroY} x2={svgW - 8} y2={zeroY} stroke="#CBD5E1" />

                  {chart.type === 'column' &&
                    seriesData.map((d, i) => {
                      const plotW = svgW - 54;
                      const slotW = plotW / seriesData.length;
                      const barW = Math.min(38, Math.max(6, slotW * 0.62));
                      const x = 46 + i * slotW + (slotW - barW) / 2;
                      const valY = plotBottom - ((d.value - rawMin) / span) * plotH;
                      const rectY = Math.min(zeroY, valY);
                      const barH = Math.max(2, Math.abs(zeroY - valY));
                      return (
                        <g
                          key={i}
                          onMouseEnter={() => setHoveredIdx(i)}
                          onMouseLeave={() => setHoveredIdx(null)}
                          className="cursor-pointer"
                        >
                          <rect
                            x={x}
                            y={rectY}
                            width={barW}
                            height={barH}
                            rx={4}
                            fill={hoveredIdx === i ? primaryColor : colors[i % colors.length]}
                          />
                          {chart.showValues && (
                            <text
                              x={x + barW / 2}
                              y={d.value >= 0 ? rectY - 4 : rectY + barH + 10}
                              textAnchor="middle"
                              className="fill-slate-600 text-[8.5px] font-medium"
                            >
                              {formatCompactAxis(d.value)}
                            </text>
                          )}
                          <text
                            x={x + barW / 2}
                            y={svgH - 10}
                            textAnchor="middle"
                            className="fill-slate-500 text-[9px]"
                          >
                            {d.label.length > 10 ? `${d.label.slice(0, 9)}…` : d.label}
                          </text>
                        </g>
                      );
                    })}

                  {(chart.type === 'line' || chart.type === 'area') &&
                    (() => {
                      const plotW = svgW - 60;
                      const step = seriesData.length > 1 ? plotW / (seriesData.length - 1) : 0;
                      const pts = seriesData.map((d, i) => {
                        const x = seriesData.length === 1 ? 48 + plotW / 2 : 48 + i * step;
                        const y = plotBottom - ((d.value - rawMin) / span) * plotH;
                        return { x, y, ...d };
                      });
                      const linePath = pts
                        .map((p, i) => `${i === 0 ? 'M' : 'L'} ${p.x} ${p.y}`)
                        .join(' ');
                      const areaPath =
                        pts.length > 0
                          ? `${linePath} L ${pts[pts.length - 1].x} ${zeroY} L ${pts[0].x} ${zeroY} Z`
                          : '';
                      return (
                        <g>
                          {chart.type === 'area' && (
                            <path d={areaPath} fill={areaFillColor} fillOpacity={0.24} />
                          )}
                          <path
                            d={linePath}
                            fill="none"
                            stroke={primaryColor}
                            strokeWidth={2.5}
                            strokeLinejoin="round"
                          />
                          {pts.map((p, i) => (
                            <g
                              key={i}
                              onMouseEnter={() => setHoveredIdx(i)}
                              onMouseLeave={() => setHoveredIdx(null)}
                              className="cursor-pointer"
                            >
                              <circle
                                cx={p.x}
                                cy={p.y}
                                r={hoveredIdx === i ? 5.5 : 3.5}
                                fill="#ffffff"
                                stroke={primaryColor}
                                strokeWidth={2}
                              />
                              {chart.showValues && (
                                <text
                                  x={p.x}
                                  y={p.y - 7}
                                  textAnchor="middle"
                                  className="fill-slate-600 text-[8.5px] font-medium"
                                >
                                  {formatCompactAxis(p.value)}
                                </text>
                              )}
                              <text
                                x={p.x}
                                y={svgH - 10}
                                textAnchor="middle"
                                className="fill-slate-500 text-[9px]"
                              >
                                {p.label.length > 9 ? `${p.label.slice(0, 8)}…` : p.label}
                              </text>
                            </g>
                          ))}
                        </g>
                      );
                    })()}
                </>
              );
            })()}
          </svg>
        )}

        {/* Hover Tooltip */}
        {hoveredIdx !== null && seriesData[hoveredIdx] && (
          <div className="pointer-events-none absolute top-2 right-3 rounded-md border border-sky-200 bg-sky-900/95 px-2.5 py-1 text-[11px] text-white shadow">
            <span className="font-medium">{seriesData[hoveredIdx].label}: </span>
            <span className="font-mono-grid font-semibold">{seriesData[hoveredIdx].formatted}</span>
          </div>
        )}
      </div>

      {/* Resize handle */}
      <div
        onMouseDown={handleMouseDownResize}
        title="Redimensionar gráfico"
        className="absolute right-1 bottom-1 h-3.5 w-3.5 cursor-nwse-resize rounded-br-lg border-r-2 border-b-2 border-sky-300 hover:border-sky-500"
      />
    </div>
  );
};
