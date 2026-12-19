import { useId } from "react";

import { cn } from "@/lib/cn";
import { appName } from "@/lib/shared";

/** The page character: a page with a turned corner, a sheet grid and two calm eyes. */
export function Mark({ className, title }: { className?: string; title?: string }) {
  const id = useId().replace(/:/g, "");
  return (
    // biome-ignore lint/a11y/noSvgWithoutTitle: the title is set when one is given; otherwise the mark is aria-hidden
    <svg viewBox="150 70 540 700" className={className} role={title ? "img" : undefined} aria-hidden={title ? undefined : true}>
      {title ? <title>{title}</title> : null}
      <defs>
        <mask id={`m${id}`} maskUnits="userSpaceOnUse" x="0" y="0" width="840" height="840">
          <rect width="840" height="840" fill="#fff" />
          <g fill="#000">
            <path d="M510 90V240H660Z" />
            <rect x="250" y="470" width="150" height="74" rx="18" />
            <rect x="440" y="470" width="150" height="74" rx="18" />
            <rect x="250" y="584" width="150" height="74" rx="18" />
            <rect x="440" y="584" width="150" height="74" rx="18" />
          </g>
        </mask>
      </defs>
      <path
        fill="var(--vo-blue)"
        mask={`url(#m${id})`}
        d="M244 90H510L660 240V686A64 64 0 0 1 596 750H244A64 64 0 0 1 180 686V154A64 64 0 0 1 244 90Z"
      />
      <path fill="var(--vo-blue)" d="M532 143V218H607Z" />
      <ellipse className="vo-eye" cx="326" cy="310" rx="44" ry="66" fill="#14110c" />
      <ellipse className="vo-eye" cx="458" cy="310" rx="44" ry="66" fill="#14110c" />
    </svg>
  );
}

export function Wordmark({ className }: { className?: string }) {
  return (
    <span className={cn("inline-flex items-center gap-2 font-semibold tracking-[-0.02em] text-[15px]", className)}>
      <Mark className="h-[22px] w-auto" />
      <span>{appName}</span>
    </span>
  );
}
