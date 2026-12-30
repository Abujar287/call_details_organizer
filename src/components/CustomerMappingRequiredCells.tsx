import React from 'react';
import type { CustomerMappingRow } from '../types/schema';
import { formatTalkTimeSeconds } from '../utils/formatters';

export interface CustomerMappingRequiredCellsProps {
  row: CustomerMappingRow;
}

export const CustomerMappingRequiredCells: React.FC<CustomerMappingRequiredCellsProps> = React.memo(
  ({ row }) => {
    const rDial = row.recentDial ?? 0;
    const isNoDial = rDial === 0;
    const rAns = row.recentAns ?? 0;
    const rAnsRatio = row.recentAnsRatio ?? 0;
    const rTimePeriod = isNoDial ? 'No Dial' : row.recentTimePeriod || '';
    const rCategory = isNoDial ? 'No Dial' : row.recentCategory || '';
    const rFinalCallStatus = isNoDial ? '' : row.recentFinalCallStatus || '';
    const rTotalTalkStr = isNoDial ? '' : formatTalkTimeSeconds(row.recentTotalTalkTime ?? 0);
    const rAvgTalkStr =
      isNoDial || rAns <= 0 ? '' : formatTalkTimeSeconds(row.recentAvgTalkTime ?? 0);

    const isUnansweredPeriod =
      rTimePeriod === 'No Dial' ||
      rTimePeriod === 'Never answered' ||
      rTimePeriod === 'Never_Answer' ||
      rTimePeriod.endsWith('but not answered');

    const categoryColorClass = rCategory.startsWith('Ultra Active')
      ? 'text-[#14532d]'
      : rCategory.startsWith('High Connected')
        ? 'text-[#047857]'
        : rCategory.startsWith('Steady Connected')
          ? 'text-[#0369a1]'
          : rCategory.startsWith('Low Connected')
            ? 'text-[#b45309]'
            : rCategory.startsWith('Poor Connected')
              ? 'text-[#b91c1c]'
              : 'text-[#64748b]';

    const statusColorClass =
      !rFinalCallStatus || rFinalCallStatus === '-' || rFinalCallStatus === 'No Ans'
        ? 'text-[#64748b]'
        : 'text-[#15803d]';

    return (
      <>
        <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right bg-[#f0fdf4]/40 text-[#0f172a]">
          {isNoDial ? '' : rDial.toLocaleString()}
        </td>
        <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right bg-[#f0fdf4]/40 font-semibold text-[#15803d]">
          {isNoDial ? '' : rAns.toLocaleString()}
        </td>
        <td
          title={!isNoDial && rAns > 0 && rAnsRatio > 0 ? rAnsRatio.toFixed(6) : ''}
          className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right bg-[#f0fdf4]/40 font-semibold text-[#0f172a]"
        >
          {!isNoDial && rAns > 0 && rAnsRatio > 0 ? `${(rAnsRatio * 100).toFixed(2)}%` : ''}
        </td>
        <td
          className={`border-r border-[#f1f5f9] px-3 py-2 font-sans text-[12px] whitespace-nowrap bg-[#f0fdf4]/40 ${
            isUnansweredPeriod ? 'text-[#92400e]' : 'text-[#0f172a]'
          }`}
        >
          {rTimePeriod}
        </td>
        <td
          title={
            !isNoDial
              ? `Answer Ratio Required: ${rAns > 0 ? `${(rAnsRatio * 100).toFixed(2)}% ` : ''}(${rAns}/${rDial})${
                  row.lifetimeServed !== null && row.lifetimeServed !== undefined
                    ? ` · Lifetime Served: ${row.lifetimeServed.toLocaleString()}`
                    : ''
                }`
              : 'No calls dialed in selected period'
          }
          className={`border-r border-[#f1f5f9] px-3 py-2 font-sans text-[12px] whitespace-nowrap bg-[#f0fdf4]/40 font-medium ${categoryColorClass}`}
        >
          {rCategory}
        </td>
        <td
          className={`border-r border-[#f1f5f9] px-3 py-2 font-sans text-[12px] whitespace-nowrap bg-[#f0fdf4]/40 font-medium ${statusColorClass}`}
        >
          {rFinalCallStatus}
        </td>
        <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right bg-[#f0fdf4]/40 text-[#0f172a] whitespace-nowrap">
          {rTotalTalkStr}
        </td>
        <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right bg-[#f0fdf4]/40 text-[#0f172a] whitespace-nowrap">
          {rAvgTalkStr}
        </td>
      </>
    );
  }
);

CustomerMappingRequiredCells.displayName = 'CustomerMappingRequiredCells';

export const CustomerMappingLifetimeTalkCells: React.FC<CustomerMappingRequiredCellsProps> =
  React.memo(({ row }) => {
    const totalTalkStr = row.dialed > 0 ? formatTalkTimeSeconds(row.totalTalkTime ?? 0) : '';
    const avgTalkStr = row.ans > 0 ? formatTalkTimeSeconds(row.avgTalkTime ?? 0) : '';
    return (
      <>
        <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#0f172a] whitespace-nowrap">
          {totalTalkStr}
        </td>
        <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#0f172a] whitespace-nowrap">
          {avgTalkStr}
        </td>
      </>
    );
  });

CustomerMappingLifetimeTalkCells.displayName = 'CustomerMappingLifetimeTalkCells';
