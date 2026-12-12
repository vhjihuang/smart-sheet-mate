import { act, fireEvent, render, screen, waitFor } from "@testing-library/react";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { ChatPanel } from "@/components/ChatPanel";

let eventHandler: ((event: unknown) => void) | undefined;

beforeEach(() => {
  let seq = 0;
  Object.defineProperty(globalThis.crypto, "randomUUID", {
    configurable: true,
    value: () => `test-id-${++seq}`,
  });
  eventHandler = undefined;
  Object.defineProperty(window, "electronAPI", {
    configurable: true,
    value: {
      Chat_OnEvent: vi.fn((callback: (event: unknown) => void) => {
        eventHandler = callback;
        return vi.fn();
      }),
      Chat_Send: vi.fn().mockResolvedValue({ Status: 1, taskId: "task-1" }),
      Chat_Cancel: vi.fn().mockResolvedValue({ ok: true }),
      Chat_Reset: vi.fn().mockResolvedValue({ Status: 1 }),
    },
  });
});

describe("ChatPanel", () => {
  it("收到 error 事件后解除发送中状态", async () => {
    render(<ChatPanel />);
    const textarea = screen.getByPlaceholderText("描述要做的事，Enter 发送，Shift+Enter 换行");

    fireEvent.change(textarea, { target: { value: "整理学生名单" } });
    fireEvent.keyDown(textarea, { key: "Enter" });
    await waitFor(() => {
      expect(window.electronAPI?.Chat_Send).toHaveBeenCalledTimes(1);
    });

    act(() => eventHandler?.({ type: "error", message: "模型连接中断" }));
    expect(await screen.findByText("模型连接中断")).toBeTruthy();

    fireEvent.change(textarea, { target: { value: "再试一次" } });
    fireEvent.keyDown(textarea, { key: "Enter" });
    await waitFor(() => {
      expect(window.electronAPI?.Chat_Send).toHaveBeenCalledTimes(2);
    });
  });

  it("生成中可以停止本轮请求", async () => {
    render(<ChatPanel />);
    const textarea = screen.getByPlaceholderText("描述要做的事，Enter 发送，Shift+Enter 换行");

    fireEvent.change(textarea, { target: { value: "整理学生名单" } });
    fireEvent.keyDown(textarea, { key: "Enter" });

    fireEvent.click(await screen.findByRole("button", { name: "停止生成" }));
    await waitFor(() => {
      expect(window.electronAPI?.Chat_Cancel).toHaveBeenCalledWith({ sessionId: expect.any(String) });
    });
  });

  it("失败消息可以重试同一句话", async () => {
    render(<ChatPanel />);
    const textarea = screen.getByPlaceholderText("描述要做的事，Enter 发送，Shift+Enter 换行");

    fireEvent.change(textarea, { target: { value: "整理学生名单" } });
    fireEvent.keyDown(textarea, { key: "Enter" });
    await waitFor(() => {
      expect(window.electronAPI?.Chat_Send).toHaveBeenCalledTimes(1);
    });

    act(() => eventHandler?.({ type: "error", message: "模型连接中断" }));
    fireEvent.click(await screen.findByRole("button", { name: /重试/ }));

    await waitFor(() => {
      expect(window.electronAPI?.Chat_Send).toHaveBeenCalledTimes(2);
    });
    expect(window.electronAPI?.Chat_Send).toHaveBeenLastCalledWith(
      expect.objectContaining({ text: "整理学生名单" }),
    );
    expect(screen.queryByText("模型连接中断")).toBeNull();
  });

  it("清空对话需要确认", async () => {
    render(<ChatPanel />);

    fireEvent.click(screen.getByRole("button", { name: "清空对话" }));
    expect(await screen.findByText("清空当前对话？")).toBeTruthy();
    fireEvent.click(screen.getByRole("button", { name: "清空" }));

    await waitFor(() => {
      expect(window.electronAPI?.Chat_Reset).toHaveBeenCalledWith({ sessionId: expect.any(String) });
    });
  });

  it("忽略其他 sessionId 的 chat:event，不串流也不提前解除 busy", async () => {
    render(<ChatPanel />);
    const textarea = screen.getByPlaceholderText("描述要做的事，Enter 发送，Shift+Enter 换行");

    fireEvent.change(textarea, { target: { value: "整理学生名单" } });
    fireEvent.keyDown(textarea, { key: "Enter" });
    await waitFor(() => {
      expect(window.electronAPI?.Chat_Send).toHaveBeenCalledTimes(1);
    });

    act(() => eventHandler?.({ sessionId: "other-session", type: "text-delta", text: "串流内容" }));
    act(() => eventHandler?.({ sessionId: "other-session", type: "done" }));

    expect(screen.queryByText("串流内容")).toBeNull();
    expect(screen.getByRole("button", { name: "停止生成" })).toBeTruthy();
  });
});
