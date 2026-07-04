import { LayoutGrid, ShieldCheck } from "lucide-react";
import {
  Dialog,
  DialogContent,
  DialogDescription,
  DialogFooter,
  DialogHeader,
  DialogTitle,
} from "@/components/ui/dialog";
import { Button } from "@/components/ui/button";

interface ValidationDialogProps {
  open: boolean;
  onOpenChange: (open: boolean) => void;
  validationErrors: string[];
  validationWarnings: string[];
  onExport: () => void;
}

export const ValidationDialog = ({
  open,
  onOpenChange,
  validationErrors,
  validationWarnings,
  onExport,
}: ValidationDialogProps) => (
  <Dialog open={open} onOpenChange={onOpenChange}>
    <DialogContent className="sm:max-w-lg rounded-3xl border-none shadow-2xl p-0 overflow-hidden bg-white/95 backdrop-blur-xl">
      <div className="h-1.5 w-full bg-linear-to-r from-orange-400 via-amber-400 to-orange-400" />

      <div className="p-6">
        <DialogHeader className="mb-4">
          <div className="flex items-center gap-3 mb-1">
            <div className="p-2 bg-amber-50 rounded-xl">
              {validationErrors.length > 0 ? (
                <LayoutGrid size={20} className="text-red-500" />
              ) : (
                <ShieldCheck size={20} className="text-amber-500" />
              )}
            </div>
            <div>
              <DialogTitle className="text-lg font-black text-gray-800 tracking-tight">
                {validationErrors.length > 0 ? "映射验证失败" : "导出预警提示"}
              </DialogTitle>
              <DialogDescription className="text-xs font-bold text-gray-400 uppercase tracking-tighter">
                在正式导出前，引擎发现了以下潜在问题
              </DialogDescription>
            </div>
          </div>
        </DialogHeader>

        <div className="space-y-4 max-h-[320px] overflow-y-auto pr-2 scrollbar-thin">
          {validationErrors.length > 0 && (
            <div className="space-y-2">
              <h4 className="text-[10px] font-black text-red-500 uppercase tracking-widest flex items-center gap-1.5">
                <span className="w-1.5 h-1.5 rounded-full bg-red-500" />
                阻塞性错误 ({validationErrors.length})
              </h4>
              {validationErrors.map((err, i) => (
                <div key={i} className="p-3 bg-red-50/50 border border-red-100 rounded-2xl flex gap-3 items-start">
                  <LayoutGrid size={14} className="text-red-400 shrink-0 mt-0.5" />
                  <p className="text-xs leading-relaxed text-red-800 font-medium">{err}</p>
                </div>
              ))}
            </div>
          )}

          {validationWarnings.length > 0 && (
            <div className="space-y-2">
              <h4 className="text-[10px] font-black text-amber-500 uppercase tracking-widest flex items-center gap-1.5">
                <span className="w-1.5 h-1.5 rounded-full bg-amber-500" />
                改进建议 ({validationWarnings.length})
              </h4>
              {validationWarnings.map((warn, i) => (
                <div key={i} className="p-3 bg-amber-50/50 border border-amber-100 rounded-2xl flex gap-3 items-start">
                  <ShieldCheck size={14} className="text-amber-400 shrink-0 mt-0.5" />
                  <p className="text-xs leading-relaxed text-amber-800 font-medium">{warn}</p>
                </div>
              ))}
            </div>
          )}
        </div>

        <DialogFooter className="mt-8 flex flex-row gap-3 sm:justify-end">
          <Button
            variant="ghost"
            onClick={() => onOpenChange(false)}
            className="flex-1 sm:flex-none h-10 rounded-xl text-xs font-bold text-gray-500 hover:bg-gray-100"
          >
            返回修改
          </Button>
          {validationErrors.length === 0 && (
            <Button
              onClick={() => {
                onOpenChange(false);
                onExport();
              }}
              className="flex-1 sm:flex-none h-10 rounded-xl bg-gray-900 text-white hover:bg-black text-xs font-black px-6 shadow-xl shadow-black/10"
            >
              继续导出
            </Button>
          )}
        </DialogFooter>
      </div>
    </DialogContent>
  </Dialog>
);
