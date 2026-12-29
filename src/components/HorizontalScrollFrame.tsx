import React, { useCallback, useEffect, useRef, useState } from 'react';
import { ChevronLeft, ChevronRight } from 'lucide-react';

interface HorizontalScrollFrameProps {
  children: React.ReactNode;
  className?: string;
  scrollClassName?: string;
  label?: string;
}

export const HorizontalScrollFrame: React.FC<HorizontalScrollFrameProps> = ({
  children,
  className = '',
  scrollClassName = '',
  label = 'Trượt xem ngang',
}) => {
  const scrollRef = useRef<HTMLDivElement | null>(null);
  const [canScrollLeft, setCanScrollLeft] = useState(false);
  const [canScrollRight, setCanScrollRight] = useState(false);

  const updateScrollState = useCallback(() => {
    const el = scrollRef.current;
    if (!el) return;
    const maxScroll = el.scrollWidth - el.clientWidth;
    setCanScrollLeft(el.scrollLeft > 4);
    setCanScrollRight(maxScroll - el.scrollLeft > 4);
  }, []);

  useEffect(() => {
    updateScrollState();
    const el = scrollRef.current;
    if (!el) return;

    const handleScroll = () => updateScrollState();
    el.addEventListener('scroll', handleScroll, { passive: true });
    window.addEventListener('resize', updateScrollState);

    let ro: ResizeObserver | null = null;
    if (typeof ResizeObserver !== 'undefined') {
      ro = new ResizeObserver(() => updateScrollState());
      ro.observe(el);
      if (el.firstElementChild) {
        ro.observe(el.firstElementChild);
      }
    }

    const timer = window.setTimeout(updateScrollState, 120);

    return () => {
      window.clearTimeout(timer);
      el.removeEventListener('scroll', handleScroll);
      window.removeEventListener('resize', updateScrollState);
      ro?.disconnect();
    };
  }, [updateScrollState, children]);

  const scrollByDirection = (direction: 'left' | 'right') => {
    const el = scrollRef.current;
    if (!el) return;
    const step = Math.max(200, Math.round(el.clientWidth * 0.72));
    el.scrollBy({
      left: direction === 'left' ? -step : step,
      behavior: 'smooth',
    });
  };

  const hasOverflow = canScrollLeft || canScrollRight;

  return (
    <div className={className}>
      {hasOverflow && (
        <div className="flex items-center justify-between gap-2 border-b border-slate-200 bg-slate-50 px-3 py-1.5 text-[11px] text-slate-600">
          <span className="truncate font-medium">
            <span className="hidden sm:inline">{label}: </span>
            <span className="sm:hidden">Vuốt hoặc bấm nút để xem thêm cột</span>
            <span className="hidden sm:inline text-slate-500">
              bấm nút hoặc kéo thanh cuộn để xem hết các cột
            </span>
          </span>
          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              disabled={!canScrollLeft}
              onClick={() => scrollByDirection('left')}
              aria-label="Trượt sang trái"
              className="inline-flex items-center gap-0.5 rounded-md border border-slate-300 bg-white px-2 py-1 text-[11px] font-semibold text-slate-700 transition-colors hover:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-40 whitespace-nowrap"
            >
              <ChevronLeft className="h-3.5 w-3.5 shrink-0" />
              <span>Trái</span>
            </button>
            <button
              type="button"
              disabled={!canScrollRight}
              onClick={() => scrollByDirection('right')}
              aria-label="Trượt sang phải"
              className="inline-flex items-center gap-0.5 rounded-md border border-slate-300 bg-white px-2 py-1 text-[11px] font-semibold text-slate-700 transition-colors hover:bg-slate-100 disabled:cursor-not-allowed disabled:opacity-40 whitespace-nowrap"
            >
              <span>Phải</span>
              <ChevronRight className="h-3.5 w-3.5 shrink-0" />
            </button>
          </div>
        </div>
      )}
      <div
        ref={scrollRef}
        className={`overflow-x-auto [scrollbar-width:thin] ${scrollClassName}`}
      >
        {children}
      </div>
    </div>
  );
};
