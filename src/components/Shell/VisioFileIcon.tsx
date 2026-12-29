import type { SVGProps } from 'react';

export function VisioFileIcon({ className, ...props }: SVGProps<SVGSVGElement>) {
  return (
    <svg
      xmlns="http://www.w3.org/2000/svg"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      aria-hidden="true"
      {...props}
    >
      {/* Document silhouette matching Lucide FileSpreadsheet */}
      <path
        d="M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z"
        strokeWidth={2}
      />
      <path d="M14 2v4a2 2 0 0 0 2 2h4" strokeWidth={2} />
      {/* Interior shapes representing drawings */}
      <rect x="7.5" y="10.5" width="4" height="3.25" rx="0.5" strokeWidth={1.75} />
      <path d="M7.5 18.75 L9.5 15.5 L11.5 18.75 Z" strokeWidth={1.75} />
      <circle cx="15" cy="14.75" r="2" strokeWidth={1.75} />
    </svg>
  );
}
