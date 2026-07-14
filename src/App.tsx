import { Navigate, Route, Routes } from 'react-router-dom';
import { useState, useEffect, useRef } from 'react';
import { ChevronUp } from 'lucide-react'; // Make sure you have lucide-react installed
import PWABadge from './PWA/PWABadge.tsx';
import InstallPWA from './PWA/InstallPWA.tsx';

import './App.css';
import { Toaster } from '@/components/ui/sonner.tsx';
import MainPage from './pages/MainPage.tsx';
import { ModeToggle } from './components/mode-toggle.tsx';
import { Button } from '@/components/ui/button'; // Assuming you are using shadcn/ui button

function App() {
  const [showScroll, setShowScroll] = useState(false);
  const mainContentRef = useRef<HTMLDivElement>(null);

  // Function to handle scrolling to top
  const scrollToTop = () => {
    if (mainContentRef.current) {
      mainContentRef.current.scrollTo({
        top: 0,
        behavior: 'smooth'
      });
    }
  };

  // Effect to check scroll position
  useEffect(() => {
    const mainElement = mainContentRef.current;
    
    const checkScrollTop = () => {
      if (!mainElement) return;
      
      // Show button if scrolled down more than 400px
      if (mainElement.scrollTop > 400) {
        setShowScroll(true);
      } else {
        setShowScroll(false);
      }
    };

    if (mainElement) {
      mainElement.addEventListener('scroll', checkScrollTop);
    }

    // Cleanup listener on unmount
    return () => {
      if (mainElement) {
        mainElement.removeEventListener('scroll', checkScrollTop);
      }
    };
  }, []);

  return (
    // 1. Main container takes full screen height and uses Flexbox
    <div className="flex flex-col h-screen overflow-hidden bg-background text-foreground" dir="rtl">

      {/* 2. Header fixed at the top, not affected by scrolling */}
      <header
        className={`
          flex shrink-0 items-center justify-between border-b border-border bg-background px-3 py-3
          sm:px-4 transition-all duration-300 ease-in-out z-20
        `}
      >
        {/* Logo or Title can be added here */}
        <div className="font-bold text-lg">بحث</div>

        <div className="flex items-center gap-2">
          <ModeToggle />
        </div>
      </header>

      {/* 3. Main content area: takes remaining space and allows vertical scrolling */}
      <main 
        ref={mainContentRef}
        className="flex-1 overflow-y-auto overflow-x-hidden p-4 sm:p-8 relative scroll-smooth"
      >
        <div className="max-w-4xl mx-auto space-y-6 pb-20">
          <Routes>
            <Route path={"/"} element={<MainPage />} />
            <Route path="*" element={<Navigate to={"/"} replace />} />
          </Routes>

          {/* These elements are placed inside the scrollable area */}
          <InstallPWA />
          <PWABadge />
        </div>
        
        {/* Back to Top Button */}
        <Button
          onClick={scrollToTop}
          className={`
            fixed bottom-8 left-8 z-10 rounded-full w-12 h-12 p-0 shadow-lg transition-all duration-300
            ${showScroll ? 'opacity-100 translate-y-0' : 'opacity-0 translate-y-10 pointer-events-none'}
          `}
          size="icon"
          variant="default"
        >
          <ChevronUp className="h-5 w-5" />
        </Button>
      </main>

      {/* Toaster for notifications */}
      <Toaster
        position="top-center"
        richColors
        closeButton
        expand={false}
        duration={3000}
        dir="rtl" // Ensure notifications direction
      />
    </div>
  );
}

export default App;
