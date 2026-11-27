import { Toaster } from "sonner";
import { AppShell } from "@/components/AppShell";

function App() {
  return (
    <div className="h-screen w-full overflow-hidden bg-gray-50 font-sans antialiased">
      <Toaster position="top-right" richColors />
      <AppShell />
    </div>
  );
}

export default App;
