import type { ReactNode } from "react"
import { TooltipProvider } from "@/components/ui/tooltip"

export default function Layout({ children }: { children: ReactNode }) {
    return (
        <TooltipProvider>
            <main>
                {children}
            </main>
        </TooltipProvider>
    )
}