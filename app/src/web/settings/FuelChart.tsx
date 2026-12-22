/**
 * Inline SVG line chart for one airline's fuel history (no chart library).
 * Three series (短／中／長程) share one HKD/kg Y axis; hovering anywhere near a
 * date shows a tooltip with that date's three rates.
 */

import { useState } from 'react';
import {
  changeFromPrevious,
  fuelSeries,
  type FuelChartGroup,
} from '../../shared/settings/fuelSeries';

const WIDTH = 680;
const HEIGHT = 240;
const PAD = { top: 18, right: 22, bottom: 32, left: 52 };
const TIP_WIDTH = 206;
const TIP_HEIGHT = 92;

/** Colours are inline so the legend swatches and the lines always match. */
const SERIES = [
  { key: 'shortHaul', label: '短程', color: '#2563eb' },
  { key: 'mediumHaul', label: '中程', color: '#059669' },
  { key: 'longHaul', label: '長程', color: '#b45309' },
] as const;

/** 1.5 → "1.5", 3 → "3", 2.25 → "2.25" (rates are HKD/kg with 2 decimals). */
function formatRate(value: number): string {
  return String(Math.round(value * 100) / 100);
}

/** 5.8 → "▲5.8%", -2 → "▼2%", 0 → "0%", null → "—". */
function formatPercent(percent: number | null): string {
  if (percent === null) return '—';
  if (percent === 0) return '0%';
  return `${percent > 0 ? '▲' : '▼'}${Math.abs(percent)}%`;
}

function changeTone(percent: number | null): string {
  if (percent === null || percent === 0) return 'flat';
  return percent > 0 ? 'up' : 'down';
}

export function FuelChart({ group }: { group: FuelChartGroup }): JSX.Element {
  const [hover, setHover] = useState<number | null>(null);
  const data = fuelSeries(group.rows);
  const innerWidth = WIDTH - PAD.left - PAD.right;
  const innerHeight = HEIGHT - PAD.top - PAD.bottom;
  const latest = group.rows[group.rows.length - 1];

  const x = (index: number): number =>
    PAD.left +
    (data.dates.length > 1 ? (index * innerWidth) / (data.dates.length - 1) : innerWidth / 2);
  const y = (value: number): number =>
    PAD.top + innerHeight - (Math.max(0, value) / data.maxRate) * innerHeight;

  /** Long histories would overlap the date labels, so show every Nth one. */
  const labelEvery = Math.max(1, Math.ceil(data.dates.length / 8));
  const hovered = hover !== null && data.dates[hover] !== undefined ? hover : null;

  /** Tooltip sits right of the point, or left of it near the right edge. */
  const tipX = (index: number): number => {
    const right = x(index) + 12;
    const raw = right + TIP_WIDTH <= WIDTH - PAD.right ? right : x(index) - 12 - TIP_WIDTH;
    return Math.min(Math.max(raw, PAD.left), WIDTH - PAD.right - TIP_WIDTH);
  };
  /** Tooltip floats above the highest rate of the hovered date, kept inside the plot. */
  const tipY = (index: number): number => {
    const topValue = Math.max(
      data.shortHaul[index] ?? 0,
      data.mediumHaul[index] ?? 0,
      data.longHaul[index] ?? 0,
    );
    return Math.min(
      Math.max(y(topValue) - TIP_HEIGHT - 10, PAD.top),
      HEIGHT - PAD.bottom - TIP_HEIGHT,
    );
  };

  /** Invisible hover zone: the full-height band around each date. */
  const band = data.dates.length > 1 ? innerWidth / (data.dates.length - 1) : innerWidth;

  return (
    <div className="fuel-chart-card">
      <div className="fuel-chart-head">
        <strong>{group.label}</strong>
        <span className="muted small">
          {data.dates.length} 筆記錄
          {latest
            ? ` · 最新 ${latest.effectiveFrom}：短 ${formatRate(latest.shortHaul)}／中 ${formatRate(
                latest.mediumHaul,
              )}／長 ${formatRate(latest.longHaul)} HKD/kg`
            : ''}
        </span>
      </div>

      <div className="fuel-chart-legend">
        {SERIES.map((item) => (
          <span key={item.key}>
            <i className="fuel-chart-swatch" style={{ background: item.color }} />
            {item.label}
          </span>
        ))}
        <span className="muted">Y 軸：HKD/kg</span>
      </div>

      <div className="fuel-chart">
        <svg
          viewBox={`0 0 ${WIDTH} ${HEIGHT}`}
          role="img"
          aria-label={`${group.label} 燃油價格趨勢（HKD/kg，依生效日期）`}
          onMouseLeave={() => setHover(null)}
        >
          {data.ticks.map((tick) => (
            <g key={tick}>
              <line
                className="fuel-chart-grid"
                x1={PAD.left}
                x2={WIDTH - PAD.right}
                y1={y(tick)}
                y2={y(tick)}
              />
              <text
                className="fuel-chart-axis"
                x={PAD.left - 8}
                y={y(tick) + 4}
                textAnchor="end"
              >
                {formatRate(tick)}
              </text>
            </g>
          ))}

          {data.dates.map((date, index) =>
            index % labelEvery === 0 || index === data.dates.length - 1 ? (
              <text
                key={`${date}_${index}`}
                className="fuel-chart-axis"
                x={x(index)}
                y={HEIGHT - PAD.bottom + 18}
                textAnchor="middle"
              >
                {date.slice(5)}
              </text>
            ) : null,
          )}

          {hovered !== null && (
            <line
              className="fuel-chart-guide"
              x1={x(hovered)}
              x2={x(hovered)}
              y1={PAD.top}
              y2={HEIGHT - PAD.bottom}
            />
          )}

          {SERIES.map((item) => (
            <g key={item.key}>
              <polyline
                fill="none"
                stroke={item.color}
                strokeWidth={2}
                strokeLinecap="round"
                strokeLinejoin="round"
                points={data[item.key]
                  .map((value, index) => `${x(index)},${y(value)}`)
                  .join(' ')}
              />
              {data[item.key].map((value, index) => (
                <circle
                  key={index}
                  cx={x(index)}
                  cy={y(value)}
                  r={hovered === index ? 4.6 : 3.2}
                  fill={item.color}
                  stroke={hovered === index ? '#ffffff' : 'none'}
                  strokeWidth={hovered === index ? 1.5 : 0}
                />
              ))}
            </g>
          ))}

          {/* Transparent bands on top: hovering near a point is enough. */}
          {data.dates.map((date, index) => {
            const left = Math.max(PAD.left, x(index) - band / 2);
            const right = Math.min(WIDTH - PAD.right, x(index) + band / 2);
            return (
              <rect
                key={`hit_${date}_${index}`}
                x={left}
                y={PAD.top}
                width={Math.max(0, right - left)}
                height={innerHeight}
                fill="transparent"
                pointerEvents="all"
                onMouseEnter={() => setHover(index)}
              />
            );
          })}

          {hovered !== null && (
            <g className="fuel-chart-tip" pointerEvents="none">
              <rect
                className="fuel-chart-tip-bg"
                x={tipX(hovered)}
                y={tipY(hovered)}
                width={TIP_WIDTH}
                height={TIP_HEIGHT}
                rx={8}
              />
              <text className="fuel-chart-tip-date" x={tipX(hovered) + 10} y={tipY(hovered) + 16}>
                {data.dates[hovered]}
              </text>
              <text
                className="fuel-chart-tip-unit"
                x={tipX(hovered) + TIP_WIDTH - 10}
                y={tipY(hovered) + 16}
                textAnchor="end"
              >
                HKD/kg
              </text>
              {SERIES.map((item, row) => {
                const change = changeFromPrevious(data[item.key], hovered);
                return (
                  <g key={item.key}>
                    <rect
                      x={tipX(hovered) + 10}
                      y={tipY(hovered) + 25 + row * 14}
                      width={8}
                      height={8}
                      rx={2}
                      fill={item.color}
                    />
                    <text
                      className="fuel-chart-tip-label"
                      x={tipX(hovered) + 24}
                      y={tipY(hovered) + 33 + row * 14}
                    >
                      {item.label}
                    </text>
                    <text
                      className="fuel-chart-tip-value"
                      x={tipX(hovered) + TIP_WIDTH - 76}
                      y={tipY(hovered) + 33 + row * 14}
                      textAnchor="end"
                    >
                      {formatRate(data[item.key][hovered] ?? 0)}
                    </text>
                    <text
                      className={`fuel-chart-tip-change fuel-chart-tip-${changeTone(change.percent)}`}
                      x={tipX(hovered) + TIP_WIDTH - 10}
                      y={tipY(hovered) + 33 + row * 14}
                      textAnchor="end"
                    >
                      {formatPercent(change.percent)}
                    </text>
                  </g>
                );
              })}
              <line
                className="fuel-chart-tip-sep"
                x1={tipX(hovered) + 10}
                x2={tipX(hovered) + TIP_WIDTH - 10}
                y1={tipY(hovered) + 68}
                y2={tipY(hovered) + 68}
              />
              <text
                className="fuel-chart-tip-foot"
                x={tipX(hovered) + 10}
                y={tipY(hovered) + 82}
              >
                {hovered > 0
                  ? `較上一筆（${data.dates[hovered - 1]}）`
                  : '首筆記錄，沒有上一筆可比較'}
              </text>
            </g>
          )}
        </svg>
      </div>
    </div>
  );
}
