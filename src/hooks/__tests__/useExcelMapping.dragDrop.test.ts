import { describe, it, expect, vi, beforeEach } from "vitest";
import { renderHook, act } from "@testing-library/react";
import type { DragEndEvent } from "@dnd-kit/core";
import type { MappingNode, SourceColumn, TargetColumn } from "@/types";

const { mockUseWorkbookState, mockUsePreviewExport } = vi.hoisted(() => ({
  mockUseWorkbookState: vi.fn(),
  mockUsePreviewExport: vi.fn(),
}));

vi.mock("@/hooks/useWorkbookState", () => ({
  useWorkbookState: mockUseWorkbookState,
}));

vi.mock("@/hooks/usePreviewExport", () => ({
  usePreviewExport: mockUsePreviewExport,
}));

vi.mock("@/utils/toast", () => ({
  showToast: vi.fn(),
}));

import { useExcelMapping } from "@/hooks/useExcelMapping";

const sourceColumns: SourceColumn[] = [
  { id: "src-0", label: "姓名" },
  { id: "src-1", label: "班级" },
  { id: "src-2", label: "学号" },
];

const targetColumns: TargetColumn[] = [
  { id: "target-a", label: "姓名" },
  { id: "target-b", label: "信息" },
];

const createWorkbookState = (overrides: Partial<ReturnType<typeof mockUseWorkbookState>> = {}) => ({
  sourceColumns,
  sourceRowRoles: ["header"],
  targetColumns,
  rows: [],
  filePath: "",
  templatePath: "",
  templateSheets: [],
  currentTemplateSheetIndex: 0,
  headerRowStart: 0,
  headerRowEnd: 0,
  sourceRecommendationHints: [],
  sourceRecommendationConfidence: "medium",
  sourceRepeatHeaderRows: [],
  templateHeaderRowStart: 0,
  templateHeaderRowEnd: 0,
  currentSheetIndex: 0,
  templateRows: [],
  templateRowRoles: [],
  templateRecommendationHints: [],
  templateRecommendationConfidence: "medium",
  templateRepeatHeaderRows: [],
  dataRowStart: 1,
  isHeaderConfirmed: false,
  isTemplateHeaderConfirmed: false,
  setLoading: vi.fn(),
  loading: false,
  sheets: [],
  last: 0,
  setFilePath: vi.fn(),
  handleImport: vi.fn(),
  handleSheetChange: vi.fn(),
  handleUploadTemplate: vi.fn(),
  handleLoadFile: vi.fn(),
  confirmHeader: vi.fn(),
  skipHeader: vi.fn(),
  confirmTemplateHeader: vi.fn(),
  isSheetLoaded: false,
  setHeaderRowStart: vi.fn(),
  setHeaderRowEnd: vi.fn(),
  setDataRowStart: vi.fn(),
  setTemplateHeaderRowStart: vi.fn(),
  setTemplateHeaderRowEnd: vi.fn(),
  ...overrides,
});

const createPreviewExport = () => ({
  previewData: {},
  setPreviewData: vi.fn(),
  handleDownload: vi.fn(),
  validationDialogOpen: false,
  setValidationDialogOpen: vi.fn(),
  validationErrors: [],
  validationWarnings: [],
  performExport: vi.fn(),
});

const createNode = (id: string, sourceId: string, sourceLabel: string): MappingNode => ({
  id,
  sourceId,
  sourceLabel,
  steps: [],
  forceText: false,
});

const createDragEndEvent = ({
  activeId,
  overId,
  draggedNode,
}: {
  activeId: string;
  overId?: string;
  draggedNode?: MappingNode;
}) =>
  ({
    active: {
      id: activeId,
      data: { current: draggedNode ? { node: draggedNode } : {} },
    },
    over: overId ? { id: overId } : null,
  }) as unknown as DragEndEvent;

describe("useExcelMapping drag and drop", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    mockUseWorkbookState.mockReturnValue(createWorkbookState());
    mockUsePreviewExport.mockReturnValue(createPreviewExport());
  });

  it("应支持同槽位内按悬停项重排", () => {
    const nodeA = createNode("mapping-a", "src-0", "姓名");
    const nodeB = createNode("mapping-b", "src-1", "班级");
    const { result } = renderHook(() => useExcelMapping());

    act(() => {
      result.current.setMappings({
        "target-a": [nodeA, nodeB],
      });
    });

    act(() => {
      result.current.handleDragEnd(
        createDragEndEvent({
          activeId: nodeA.id,
          overId: nodeB.id,
          draggedNode: nodeA,
        }),
      );
    });

    expect(result.current.mappings["target-a"].map((node) => node.id)).toEqual([
      "mapping-b",
      "mapping-a",
    ]);
  });

  it("应支持跨槽位移动并插入到悬停项前", () => {
    const nodeA = createNode("mapping-a", "src-0", "姓名");
    const nodeB = createNode("mapping-b", "src-1", "班级");
    const nodeC = createNode("mapping-c", "src-2", "学号");
    const { result } = renderHook(() => useExcelMapping());

    act(() => {
      result.current.setMappings({
        "target-a": [nodeA, nodeB],
        "target-b": [nodeC],
      });
    });

    act(() => {
      result.current.handleDragEnd(
        createDragEndEvent({
          activeId: nodeB.id,
          overId: nodeC.id,
          draggedNode: nodeB,
        }),
      );
    });

    expect(result.current.mappings["target-a"].map((node) => node.id)).toEqual(["mapping-a"]);
    expect(result.current.mappings["target-b"].map((node) => node.id)).toEqual([
      "mapping-b",
      "mapping-c",
    ]);
  });

  it("应支持把源字段拖到非空槽位中的现有映射项上", () => {
    const nodeC = createNode("mapping-c", "src-2", "学号");
    const { result } = renderHook(() => useExcelMapping());

    act(() => {
      result.current.setMappings({
        "target-b": [nodeC],
      });
    });

    act(() => {
      result.current.handleDragEnd(
        createDragEndEvent({
          activeId: "src-0",
          overId: nodeC.id,
        }),
      );
    });

    expect(result.current.mappings["target-b"]).toHaveLength(2);
    expect(result.current.mappings["target-b"][1].sourceId).toBe("src-0");
    expect(result.current.mappings["target-b"][1].sourceLabel).toBe("姓名");
  });
});
