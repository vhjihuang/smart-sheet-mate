import type { ReactNode } from "react";

interface PageHeaderProps {
  title: ReactNode;
  description?: ReactNode;
  meta?: ReactNode;
  leading?: ReactNode;
  actions?: ReactNode;
}

/** 页面统一顶栏：标题、说明、附加信息、右侧操作保持同一套间距和层级 */
export const PageHeader = ({ title, description, meta, leading, actions }: PageHeaderProps) => (
  <header className="flex flex-wrap items-center justify-between gap-3 border-b border-gray-200 bg-white px-6 py-4">
    <div className="flex min-w-0 items-center gap-3">
      {leading}
      <div className="min-w-0">
        <h1 className="truncate text-base font-semibold text-gray-900">{title}</h1>
        {description && <p className="mt-0.5 text-xs text-gray-500">{description}</p>}
        {meta && <div className="mt-1 flex flex-wrap items-center gap-2">{meta}</div>}
      </div>
    </div>
    {actions && <div className="flex flex-wrap items-center gap-2">{actions}</div>}
  </header>
);
