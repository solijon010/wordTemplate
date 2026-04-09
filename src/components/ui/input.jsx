import * as React from "react";
import { cn } from "@/lib/utils";

const Input = React.forwardRef(function Input({ className, type, ...props }, ref) {
  return (
    <input
      type={type}
      className={cn(
        "flex h-10 w-full rounded-lg border border-[rgba(31,37,33,0.2)] bg-white/90 px-3 py-2 text-sm text-[#1f2521] shadow-sm transition-all duration-150 outline-none placeholder:text-[#60655f]/60 focus:border-[rgba(13,107,87,0.7)] focus:ring-2 focus:ring-[rgba(13,107,87,0.15)] disabled:cursor-not-allowed disabled:opacity-50",
        className,
      )}
      ref={ref}
      {...props}
    />
  );
});

Input.displayName = "Input";

export { Input };
