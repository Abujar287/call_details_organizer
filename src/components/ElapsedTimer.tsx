import React, { useEffect, useState } from 'react';
import { Clock } from 'lucide-react';
import { formatDuration } from '../utils/formatters';

interface ElapsedTimerProps {
  startedAt?: number;
  showIcon?: boolean;
  className?: string;
}

export const ElapsedTimer: React.FC<ElapsedTimerProps> = ({
  startedAt,
  showIcon = false,
  className = 'font-numeric tabular-nums text-[#64748b]',
}) => {
  const [now, setNow] = useState(() => Date.now());

  useEffect(() => {
    if (!startedAt) return;
    setNow(Date.now());
    const id = window.setInterval(() => setNow(Date.now()), 250);
    return () => window.clearInterval(id);
  }, [startedAt]);

  if (!startedAt) return null;
  const formatted = formatDuration(Math.max(0, now - startedAt));

  if (showIcon) {
    return (
      <span className={`inline-flex items-center gap-1 ${className}`}>
        <Clock className="h-3 w-3 shrink-0 text-[#64748b]" />
        {formatted}
      </span>
    );
  }

  return <span className={className}>{formatted}</span>;
};
