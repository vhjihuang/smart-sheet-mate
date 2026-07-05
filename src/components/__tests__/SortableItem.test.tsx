import React, { useState } from "react";
import { describe, expect, it, vi } from "vitest";
import { fireEvent, render, screen } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { DndContext } from "@dnd-kit/core";
import { SortableContext, verticalListSortingStrategy } from "@dnd-kit/sortable";
import { SortableItem } from "@/components/SortableItem";
import type { MappingNode } from "@/types";

class ResizeObserverMock {
  observe() {}
  unobserve() {}
  disconnect() {}
}

vi.stubGlobal("ResizeObserver", ResizeObserverMock);

const baseNode: MappingNode = {
  id: "mapping-1",
  sourceId: "src-0",
  sourceLabel: "证件号",
  steps: [],
  forceText: false,
};

function renderSortableItem(node: MappingNode, onUpdate = vi.fn()) {
  const Harness = () => {
    const [currentNode, setCurrentNode] = useState(node);

    return (
      <DndContext onDragStart={() => {}} onDragEnd={() => {}}>
        <SortableContext items={[currentNode.id]} strategy={verticalListSortingStrategy}>
          <SortableItem
            node={currentNode}
            sampleValue="450881201206237414"
            onRemove={() => {}}
            onUpdate={(id, steps, forceText) => {
              onUpdate(id, steps, forceText);
              setCurrentNode((prev) => ({
                ...prev,
                steps,
                forceText: forceText ?? prev.forceText,
              }));
            }}
            canNest={false}
          />
        </SortableContext>
      </DndContext>
    );
  };

  render(
    <Harness />,
  );

  return { onUpdate };
}

describe("SortableItem", () => {
  it("应支持配置文本替换步骤", async () => {
    const user = userEvent.setup();
    const { onUpdate } = renderSortableItem({
      ...baseNode,
      steps: [{ type: "REPLACE", params: { from: "", to: "" } }],
    });

    await user.click(screen.getByTitle("转换工厂"));
    await user.click(await screen.findByText(/高级转换/));
    await user.type(await screen.findByLabelText("替换查找内容"), "身份证");
    await user.type(await screen.findByLabelText("替换目标内容"), "证件");

    expect(onUpdate).toHaveBeenLastCalledWith(
      "mapping-1",
      [{ type: "REPLACE", params: { from: "身份证", to: "证件" } }],
      false,
    );
  });

  it("应支持配置日期格式步骤", async () => {
    const user = userEvent.setup();
    const { onUpdate } = renderSortableItem({
      ...baseNode,
      sourceLabel: "出生日期",
      steps: [{ type: "DATE_FORMAT", params: { toFormat: "YYYY-MM-DD" } }],
    });

    await user.click(screen.getByTitle("转换工厂"));
    await user.click(await screen.findByText(/高级转换/));
    const input = await screen.findByLabelText("日期输出格式");
    fireEvent.change(input, { target: { value: "YYYY年MM月DD日" } });

    expect(onUpdate).toHaveBeenLastCalledWith(
      "mapping-1",
      [{ type: "DATE_FORMAT", params: { toFormat: "YYYY年MM月DD日" } }],
      false,
    );
  });

  it("应支持编辑成绩分级阈值", async () => {
    const user = userEvent.setup();
    const { onUpdate } = renderSortableItem({
      ...baseNode,
      sourceLabel: "成绩",
      steps: [
        {
          type: "SCORE_GRADE",
          params: {
            rules: [
              { min: 90, grade: "A" },
              { min: 80, grade: "B" },
              { min: 60, grade: "C" },
              { min: 0, grade: "D" },
            ],
          },
        },
      ],
    });

    await user.click(screen.getByTitle("转换工厂"));
    await user.click(await screen.findByText(/高级转换/));
    const threshold = await screen.findByLabelText("分级阈值-1");
    fireEvent.change(threshold, { target: { value: "95" } });

    expect(onUpdate).toHaveBeenLastCalledWith(
      "mapping-1",
      [
        {
          type: "SCORE_GRADE",
          params: {
            rules: [
              { min: 95, grade: "A" },
              { min: 80, grade: "B" },
              { min: 60, grade: "C" },
              { min: 0, grade: "D" },
            ],
          },
        },
      ],
      false,
    );
  });

  it("应支持编辑证件脱敏保留位数", async () => {
    const user = userEvent.setup();
    const { onUpdate } = renderSortableItem({
      ...baseNode,
      steps: [{ type: "ID_MASK", params: { keepStart: 6, keepEnd: 4 } }],
    });

    await user.click(screen.getByTitle("转换工厂"));
    await user.click(await screen.findByText(/高级转换/));
    const keepStart = await screen.findByLabelText("身份证前段保留位数");
    const keepEnd = await screen.findByLabelText("身份证后段保留位数");
    await user.clear(keepStart);
    await user.type(keepStart, "4");
    await user.clear(keepEnd);
    await user.type(keepEnd, "2");

    expect(onUpdate).toHaveBeenLastCalledWith(
      "mapping-1",
      [{ type: "ID_MASK", params: { keepStart: 4, keepEnd: 2 } }],
      false,
    );
  });
});
