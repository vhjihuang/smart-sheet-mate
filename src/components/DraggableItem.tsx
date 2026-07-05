import { useDraggable } from "@dnd-kit/core";

interface DraggableItemProps {
  id: string;
  name: string;
  isDisabled?: boolean;
}

export const DraggableItem = ({ id, name, isDisabled }: DraggableItemProps) => {
  const { attributes, listeners, setNodeRef, isDragging } = useDraggable({
    id,
    disabled: isDisabled,
  });

  return (
    <div
      ref={setNodeRef}
      {...(isDisabled ? {} : listeners)}
      {...(isDisabled ? {} : attributes)}
      className={`px-3 py-2 bg-white border border-gray-200 rounded-lg text-sm font-medium shadow-sm flex items-center gap-2 cursor-grab active:cursor-grabbing hover:border-blue-300 hover:bg-blue-50/30 transition-all ${isDragging ? "opacity-50" : isDisabled ? "opacity-40 cursor-not-allowed" : ""}`}
    >
      {name}
    </div>
  );
};
