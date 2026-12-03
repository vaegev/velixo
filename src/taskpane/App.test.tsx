import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import { render, screen, waitFor } from "@testing-library/react";
import userEvent from "@testing-library/user-event";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { recalculateWorkbook } from "../office/recalculation";
import { saveOrientation } from "../office/workbookSettings";
import { settingsStore } from "../settings/settingsStore";
import { App } from "./App";

vi.mock("../office/workbookSettings", () => ({
  loadOrientation: vi.fn(),
  saveOrientation: vi.fn(),
}));
vi.mock("../office/recalculation", () => ({ recalculateWorkbook: vi.fn() }));

function renderApp() {
  render(
    <FluentProvider theme={webLightTheme}>
      <App />
    </FluentProvider>
  );
}

beforeEach(() => {
  settingsStore.setState({ orientation: "row" });
});

describe("task pane", () => {
  it("explains how to use the function", () => {
    renderApp();

    expect(screen.getByText("=TESTVELIXO.FACTORIALROW(5)")).toBeInTheDocument();
  });

  it("shows the current orientation", () => {
    settingsStore.setState({ orientation: "column" });

    renderApp();

    expect(screen.getByRole("radio", { name: "Column" })).toBeChecked();
    expect(screen.getByRole("radio", { name: "Row" })).not.toBeChecked();
  });

  it("applies the orientation the user selects", async () => {
    renderApp();

    await userEvent.click(screen.getByRole("radio", { name: "Column" }));

    await waitFor(() => expect(screen.getByRole("radio", { name: "Column" })).toBeChecked());
    expect(settingsStore.getState().orientation).toBe("column");
    expect(saveOrientation).toHaveBeenCalledWith("column");
    expect(recalculateWorkbook).toHaveBeenCalledOnce();
  });

  it("disables the options until the change has been applied", async () => {
    let finishSaving = () => {};
    vi.mocked(saveOrientation).mockReturnValueOnce(
      new Promise<void>((resolve) => (finishSaving = resolve))
    );
    renderApp();

    await userEvent.click(screen.getByRole("radio", { name: "Column" }));

    expect(screen.getByRole("radio", { name: "Row" })).toBeDisabled();
    expect(screen.getByText("Applying…")).toBeInTheDocument();

    finishSaving();

    await waitFor(() => expect(screen.getByRole("radio", { name: "Row" })).toBeEnabled());
    expect(screen.getByRole("radio", { name: "Column" })).toBeChecked();
  });

  it("keeps the previous orientation when the new one cannot be saved", async () => {
    vi.mocked(saveOrientation).mockRejectedValueOnce(new Error("The workbook is read-only."));
    renderApp();

    await userEvent.click(screen.getByRole("radio", { name: "Column" }));

    expect(
      await screen.findByText("The setting could not be applied: The workbook is read-only.")
    ).toBeInTheDocument();
    expect(screen.getByRole("radio", { name: "Row" })).toBeChecked();
    expect(recalculateWorkbook).not.toHaveBeenCalled();
  });

  it("shows an error when the orientation cannot be applied", async () => {
    vi.mocked(recalculateWorkbook).mockRejectedValueOnce(new Error("Excel is busy."));
    renderApp();

    await userEvent.click(screen.getByRole("radio", { name: "Column" }));

    expect(
      await screen.findByText("The setting could not be applied: Excel is busy.")
    ).toBeInTheDocument();
  });

  it("shows an error even when the failure is not an Error object", async () => {
    vi.mocked(saveOrientation).mockRejectedValueOnce("Workbook is read-only");
    renderApp();

    await userEvent.click(screen.getByRole("radio", { name: "Column" }));

    expect(
      await screen.findByText("The setting could not be applied: Workbook is read-only")
    ).toBeInTheDocument();
  });

  it("clears the previous error when the user tries again", async () => {
    vi.mocked(recalculateWorkbook).mockRejectedValueOnce(new Error("Excel is busy."));
    renderApp();
    await userEvent.click(screen.getByRole("radio", { name: "Column" }));
    await screen.findByText("The setting could not be applied: Excel is busy.");

    await userEvent.click(screen.getByRole("radio", { name: "Row" }));

    expect(screen.queryByText(/could not be applied/)).not.toBeInTheDocument();
  });
});
