import * as React from "react";
import { useState, useRef, useEffect } from "react";

export default function App() {
  const [inputValue, setInputValue] =
    useState<string>("");

  const latestInputValueRef =
    useRef<string>("");

  const isListenerAttachedRef =
    useRef<boolean>(false);

  const savedSelectionRef =
    useRef<string>("");

  const savedSheetNameRef =
    useRef<string>("");

  const ignoreNextSelectionRef =
    useRef<boolean>(false);

  const sheetInputValuesRef =
    useRef<Record<string, string>>({});

  const sheetSelectionsRef =
    useRef<Record<string, string>>({});

  const [hiddenSheets, setHiddenSheets] =
    useState<string[]>([]);

  const [showHiddenSheets, setShowHiddenSheets] =
    useState<boolean>(false);

  useEffect(() => {
    registerHandlers();

    return () => {
      Excel.run(async (context: any) => {
        try {
          context.workbook.worksheets.onSelectionChanged.remove(
            onSelectionChangedHandler
          );

          context.workbook.worksheets.onChanged.remove(
            onWorksheetChangedHandler
          );

          context.workbook.worksheets.onActivated.remove(
            onWorksheetActivatedHandler
          );

          await context.sync();
        } catch (error) {
          console.error(
            "Error removing handlers:",
            error
          );
        }
      }).catch(() => {});
    };
  }, []);

  const cleanAddress = (
    addr: string
  ): string => {
    if (!addr) {
      return "";
    }

    const withoutSheet = addr.includes("!")
      ? addr.split("!")[1]
      : addr;

    return withoutSheet
      .replace(/\$/g, "")
      .toUpperCase();
  };

  const isSingleCell = (
    address: string
  ): boolean => {
    return !address.includes(":");
  };

  const registerHandlers = async () => {
    if (isListenerAttachedRef.current) {
      return;
    }

    try {
      await Excel.run(async (context: any) => {
        context.workbook.worksheets.onSelectionChanged.add(
          onSelectionChangedHandler
        );

        context.workbook.worksheets.onChanged.add(
          onWorksheetChangedHandler
        );

        context.workbook.worksheets.onActivated.add(
          onWorksheetActivatedHandler
        );

        await context.sync();

        isListenerAttachedRef.current = true;

        console.log(
          "Excel listeners attached."
        );
      });
    } catch (error) {
      console.error(
        "Error registering handlers:",
        error
      );
    }
  };

  const loadHiddenSheets = async (
    context: any
  ) => {
    try {
      const worksheets =
        context.workbook.worksheets;

      worksheets.load(
        "items/name,items/visibility"
      );

      await context.sync();

      const hiddenNames =
        worksheets.items
          .filter(
            (sheet: any) =>
              sheet.visibility ===
              Excel.SheetVisibility.hidden
          )
          .map(
            (sheet: any) =>
              sheet.name
          );

      setHiddenSheets(
        hiddenNames
      );

      console.log(
        "Manually hidden sheets →",
        hiddenNames
      );
    } catch (error) {
      console.error(
        "Load Hidden Sheets Error:",
        error
      );
    }
  };

  const hideSelectedData = async () => {
    try {
      await Excel.run(
        async (context: any) => {
          const worksheets =
            context.workbook.worksheets;

          worksheets.load(
            "items/name,items/visibility"
          );

          await context.sync();

          const hiddenNames =
            worksheets.items
              .filter(
                (sheet: any) =>
                  sheet.visibility ===
                  Excel.SheetVisibility.hidden
              )
              .map(
                (sheet: any) =>
                  sheet.name
              );

          setHiddenSheets(
            hiddenNames
          );

          setShowHiddenSheets(
            true
          );

          console.log(
            "Hidden sheets found →",
            hiddenNames
          );
        }
      );
    } catch (error) {
      console.error(
        "Get Hidden Sheets Error:",
        error
      );
    }
  };

  const openHiddenSheet = async (
    sheetName: string
  ) => {
    try {
      await Excel.run(
        async (context: any) => {
          const sheet =
            context.workbook.worksheets.getItem(
              sheetName
            );

          sheet.load(
            "name,visibility"
          );

          await context.sync();

          console.log(
            "Opening hidden sheet →",
            sheetName
          );
          sheet.visibility =
            Excel.SheetVisibility.visible;

          await context.sync();
          sheet.activate();

          await context.sync();
          savedSheetNameRef.current =
            sheetName;

          savedSelectionRef.current =
            "";

          setInputValue("");

          latestInputValueRef.current =
            "";

          console.log(
            "Hidden sheet opened →",
            sheetName
          );

          await loadHiddenSheets(
            context
          );
        }
      );
      setShowHiddenSheets(
        true
      );
    } catch (error) {
      console.error(
        "Open Hidden Sheet Error:",
        error
      );
    }
  };

  const onWorksheetActivatedHandler =
    async () => {
      try {
        await Excel.run(
          async (context: any) => {
            const activeSheet =
              context.workbook.worksheets.getActiveWorksheet();

            activeSheet.load("name");

            await context.sync();

            const currentSheetName =
              activeSheet.name;

            console.log(
              "Sheet activated →",
              currentSheetName
            );

            if (
              savedSheetNameRef.current &&
              savedSheetNameRef.current !==
                currentSheetName
            ) {
              sheetInputValuesRef.current[
                savedSheetNameRef.current
              ] =
                latestInputValueRef.current;

              sheetSelectionsRef.current[
                savedSheetNameRef.current
              ] =
                savedSelectionRef.current;

              console.log(
                "Previous sheet input saved →",
                savedSheetNameRef.current,
                latestInputValueRef.current
              );

              console.log(
                "Previous sheet selection saved →",
                savedSheetNameRef.current,
                savedSelectionRef.current
              );
            }

            const savedInput =
              sheetInputValuesRef.current[
                currentSheetName
              ];

            const savedSelection =
              sheetSelectionsRef.current[
                currentSheetName
              ];

            if (
              savedInput !== undefined
            ) {
              setInputValue(savedInput);

              latestInputValueRef.current =
                savedInput;

              console.log(
                "Previous sheet input restored →",
                currentSheetName,
                savedInput
              );
            } else {
              setInputValue("");

              latestInputValueRef.current =
                "";

              console.log(
                "New sheet → input empty"
              );
            }

            if (
              savedSelection !== undefined
            ) {
              savedSelectionRef.current =
                savedSelection;

              console.log(
                "Previous sheet selection restored →",
                savedSelection
              );
            } else {
              savedSelectionRef.current =
                "";
            }

            savedSheetNameRef.current =
              currentSheetName;
          }
        );
      } catch (error) {
        console.error(
          "Worksheet Activated Error:",
          error
        );
      }
    };

  const onSelectionChangedHandler =
    async () => {
      try {
        if (ignoreNextSelectionRef.current) {
          ignoreNextSelectionRef.current = false;

          console.log(
            "Ignoring internal selection change."
          );

          return;
        }

        await Excel.run(
          async (context: any) => {
            const selectedRange =
              context.workbook.getSelectedRange();

            selectedRange.load(
              "values, address, rowCount, columnCount"
            );

            selectedRange.worksheet.load(
              "name"
            );

            await context.sync();

            const currentSheetName =
              selectedRange.worksheet.name;

            console.log(
              "Current selected sheet →",
              currentSheetName
            );

            if (
              savedSheetNameRef.current &&
              savedSheetNameRef.current !==
                currentSheetName
            ) {
              console.log(
                "Sheet changed → saving previous input"
              );

              sheetInputValuesRef.current[
                savedSheetNameRef.current
              ] =
                latestInputValueRef.current;

              sheetSelectionsRef.current[
                savedSheetNameRef.current
              ] =
                savedSelectionRef.current;

              savedSelectionRef.current =
                sheetSelectionsRef.current[
                  currentSheetName
                ] || "";

              const savedInput =
                sheetInputValuesRef.current[
                  currentSheetName
                ];

              if (
                savedInput !== undefined
              ) {
                setInputValue(savedInput);

                latestInputValueRef.current =
                  savedInput;

                console.log(
                  "Input restored →",
                  currentSheetName,
                  savedInput
                );
              } else {
                setInputValue("");

                latestInputValueRef.current =
                  "";

                console.log(
                  "New sheet → input empty"
                );
              }
            }

            savedSheetNameRef.current =
              currentSheetName;

            const address = cleanAddress(
              selectedRange.address
            );

            console.log(
              "Excel selection →",
              address
            );
            if (!isSingleCell(address)) {
              savedSelectionRef.current =
                address;

              sheetSelectionsRef.current[
                currentSheetName
              ] = address;

              const displayValue =
                getDisplayValue(
                  selectedRange
                );

              setInputValue(
                displayValue
              );

              latestInputValueRef.current =
                displayValue;

              sheetInputValuesRef.current[
                currentSheetName
              ] = displayValue;

              console.log(
                "Saved multi-cell selection →",
                address
              );

              console.log(
                "Saved sheet →",
                currentSheetName
              );

              console.log(
                "Input data →",
                displayValue
              );

              return;
            }

            if (savedSelectionRef.current) {
              console.log(
                "Single cell clicked →",
                address
              );

              console.log(
                "Keeping previous selection →",
                savedSelectionRef.current
              );

              return;
            }

            const displayValue =
              getDisplayValue(
                selectedRange
              );

            setInputValue(
              displayValue
            );

            latestInputValueRef.current =
              displayValue;

            sheetInputValuesRef.current[
              currentSheetName
            ] = displayValue;

            sheetSelectionsRef.current[
              currentSheetName
            ] = address;

            console.log(
              "Single cell data →",
              displayValue
            );
          }
        );
      } catch (error) {
        console.error(
          "Selection Change Error:",
          error
        );
      }
    };

  const onWorksheetChangedHandler =
    async (
      event: Excel.WorksheetChangedEventArgs
    ) => {
      try {
        const changedAddress =
          cleanAddress(
            event.address
          );

        if (!changedAddress) {
          return;
        }

        const savedAddress =
          savedSelectionRef.current;

        console.log(
          "Changed cell →",
          changedAddress
        );

        console.log(
          "Saved selection →",
          savedAddress
        );

        console.log(
          "Saved sheet →",
          savedSheetNameRef.current
        );

        if (!savedAddress) {
          return;
        }

        if (
          event.worksheetId &&
          savedSheetNameRef.current
        ) {
          await Excel.run(
            async (context: any) => {
              const changedSheet =
                context.workbook.worksheets.getItem(
                  event.worksheetId
                );

              changedSheet.load("name");

              await context.sync();

              if (
                changedSheet.name !==
                savedSheetNameRef.current
              ) {
                console.log(
                  "Changed sheet is different → ignoring"
                );

                return;
              }

              await updateChangedRange(
                context,
                changedAddress,
                savedAddress
              );
            }
          );

          return;
        }

        await Excel.run(
          async (context: any) => {
            const sheet =
              context.workbook.worksheets.getItem(
                savedSheetNameRef.current
              );

            const savedRange =
              sheet.getRange(
                savedAddress
              );

            const changedRange =
              sheet.getRange(
                changedAddress
              );

            savedRange.load(
              "values, address, rowCount, columnCount"
            );

            changedRange.load(
              "values, address, rowCount, columnCount"
            );

            await context.sync();

            const intersection =
              savedRange.getIntersection(
                changedRange
              );

            intersection.load(
              "isNullObject"
            );

            await context.sync();

            if (
              intersection.isNullObject
            ) {
              console.log(
                "Changed cell is outside selected range."
              );

              return;
            }

            savedRange.load(
              "values"
            );

            await context.sync();

            const displayValue =
              getDisplayValue(
                savedRange
              );

            setInputValue(
              displayValue
            );

            latestInputValueRef.current =
              displayValue;

            sheetInputValuesRef.current[
              savedSheetNameRef.current
            ] = displayValue;

            console.log(
              "Changed cell new value →",
              getDisplayValue(
                changedRange
              )
            );

            console.log(
              "Complete selected data updated →",
              displayValue
            );
          }
        );
      } catch (error) {
        console.error(
          "Worksheet Change Error:",
          error
        );
      }
    };

  const updateChangedRange =
    async (
      context: any,
      changedAddress: string,
      savedAddress: string
    ) => {
      const sheet =
        context.workbook.worksheets.getItem(
          savedSheetNameRef.current
        );

      const savedRange =
        sheet.getRange(
          savedAddress
        );

      const changedRange =
        sheet.getRange(
          changedAddress
        );

      savedRange.load(
        "values, address, rowCount, columnCount"
      );

      changedRange.load(
        "values, address, rowCount, columnCount"
      );

      await context.sync();

      const intersection =
        savedRange.getIntersection(
          changedRange
        );

      intersection.load(
        "isNullObject"
      );

      await context.sync();

      if (
        intersection.isNullObject
      ) {
        console.log(
          "Changed cell is outside selected range."
        );

        return;
      }

      savedRange.load(
        "values"
      );

      await context.sync();

      const displayValue =
        getDisplayValue(
          savedRange
        );

      setInputValue(
        displayValue
      );

      latestInputValueRef.current =
        displayValue;

      sheetInputValuesRef.current[
        savedSheetNameRef.current
      ] = displayValue;

      console.log(
        "Changed cell new value →",
        getDisplayValue(
          changedRange
        )
      );

      console.log(
        "Complete selected data updated →",
        displayValue
      );
    };

  const getDisplayValue = (
    range: Excel.Range
  ): string => {
    // Single cell
    if (
      range.rowCount === 1 &&
      range.columnCount === 1
    ) {
      const value =
        range.values[0][0];

      if (
        value === null ||
        value === undefined
      ) {
        return "";
      }

      return String(value);
    }

    return range.values
      .flat()
      .map((value: any) => {
        if (
          value === null ||
          value === undefined
        ) {
          return "";
        }

        return String(value);
      })
      .join(", ");
  };

  const updateSelectedRange =
    async (
      newValue: string
    ) => {
      const savedAddress =
        savedSelectionRef.current;

      if (!savedAddress) {
        console.log(
          "No saved selection found."
        );

        return;
      }

      if (!savedSheetNameRef.current) {
        console.log(
          "No saved sheet found."
        );

        return;
      }

      sheetInputValuesRef.current[
        savedSheetNameRef.current
      ] = newValue;

      latestInputValueRef.current =
        newValue;

      try {
        await Excel.run(
          async (context: any) => {
            const sheet =
              context.workbook.worksheets.getItem(
                savedSheetNameRef.current
              );

            const selectedRange =
              sheet.getRange(
                savedAddress
              );

            selectedRange.load(
              "rowCount, columnCount"
            );

            await context.sync();

            const rowCount =
              selectedRange.rowCount;

            const columnCount =
              selectedRange.columnCount;
            if (
              rowCount === 1 &&
              columnCount === 1
            ) {
              selectedRange.values = [
                [newValue],
              ];

              await context.sync();

              console.log(
                "Only selected cell changed →",
                savedSheetNameRef.current,
                savedAddress
              );

              return;
            }

            const values =
              newValue.split(",").map(
                (value) =>
                  value.trim()
              );

            const totalCells =
              rowCount *
              columnCount;

            while (
              values.length <
              totalCells
            ) {
              values.push("");
            }

            const limitedValues =
              values.slice(
                0,
                totalCells
              );

            const newValues: any[][] =
              [];

            let index = 0;

            for (
              let row = 0;
              row < rowCount;
              row++
            ) {
              const rowValues: any[] =
                [];

              for (
                let col = 0;
                col < columnCount;
                col++
              ) {
                rowValues.push(
                  limitedValues[
                    index
                  ]
                );

                index++;
              }

              newValues.push(
                rowValues
              );
            }

            selectedRange.values =
              newValues;

            await context.sync();

            console.log(
              "Only selected range changed →",
              savedSheetNameRef.current,
              savedAddress
            );

            console.log(
              "New values →",
              newValues
            );
          }
        );
      } catch (error) {
        console.error(
          "Error updating selected range:",
          error
        );
      }
    };
  const getData = async () => {
    try {
      await Excel.run(
        async (context: any) => {
          const selectedRange =
            context.workbook.getSelectedRange();

          selectedRange.load(
            "values, address, rowCount, columnCount"
          );

          selectedRange.worksheet.load(
            "name"
          );

          await context.sync();

          const sheetName =
            selectedRange.worksheet.name;

          const address =
            cleanAddress(
              selectedRange.address
            );

          const displayValue =
            getDisplayValue(
              selectedRange
            );
          savedSheetNameRef.current =
            sheetName;
          savedSelectionRef.current =
            address;
          setInputValue(
            displayValue
          );

          latestInputValueRef.current =
            displayValue;
          sheetInputValuesRef.current[
            sheetName
          ] = displayValue;
          sheetSelectionsRef.current[
            sheetName
          ] = address;

          console.log(
            "Get Data →",
            sheetName
          );

          console.log(
            "Selected Address →",
            address
          );

          console.log(
            "Selected Data →",
            displayValue
          );
        }
      );
    } catch (error) {
      console.error(
        "Get Data Error:",
        error
      );
    }
  };
  return (
    <div
      style={{
        padding: "15px",
        fontFamily: "sans-serif",
      }}
    >
      <h3>
        Excel Sheet and Selected Data
      </h3>

      <textarea
        id="myInput"
        value={inputValue}
        onChange={async (
          e: React.ChangeEvent<HTMLTextAreaElement>
        ) => {
          const newValue =
            e.target.value;

          setInputValue(newValue);

          latestInputValueRef.current =
            newValue;

          if (
            savedSheetNameRef.current
          ) {
            sheetInputValuesRef.current[
              savedSheetNameRef.current
            ] = newValue;
          }

          await updateSelectedRange(
            newValue
          );
        }}
        style={{
          padding: "6px",
          width: "70%",
          height: "150px",
          marginTop: "5px",
          resize: "none",
        }}
      />

      <div
        style={{
          marginTop: "15px",
          display: "flex",
          gap: "10px",
        }}
      >

        <button
          onClick={getData}
          style={{
            padding: "10px 20px",
            cursor: "pointer",
            backgroundColor:
              "#217346",
            color: "white",
            border: "none",
            borderRadius: "5px",
            fontSize: "14px",
          }}
        >
          Get Data
        </button>

        <button
          onClick={
            hideSelectedData
          }
          style={{
            padding: "10px 20px",
            cursor: "pointer",
            backgroundColor:
              "#666",
            color: "white",
            border: "none",
            borderRadius: "5px",
            fontSize: "14px",
          }}
        >
          Hide Select Data
        </button>
      </div>

      {showHiddenSheets && (
        <div
          style={{
            marginTop: "15px",
            width: "70%",
            padding: "10px",
            border:
              "1px solid #d0d0d0",
            borderRadius: "6px",
            backgroundColor:
              "#f8f8f8",
          }}
        >
          <div
            style={{
              fontWeight: "bold",
              fontSize: "16px",
              marginBottom: "10px",
            }}
          >
            Hidden Sheets
          </div>

          {hiddenSheets.length ===
          0 ? (
            <div
              style={{
                color: "#777",
                padding: "5px 0",
              }}
            >
              No hidden sheets.
            </div>
          ) : (
            hiddenSheets.map(
              (sheetName) => (
                <button
                  key={sheetName}
                  onClick={() =>
                    openHiddenSheet(
                      sheetName
                    )
                  }
                  style={{
                    display: "block",
                    width: "100%",
                    padding: "9px 10px",
                    marginBottom:
                      "6px",
                    textAlign:
                      "left",
                    cursor:
                      "pointer",
                    backgroundColor:
                      "white",
                    border:
                      "1px solid #ccc",
                    borderRadius:
                      "4px",
                    fontSize:
                      "14px",
                  }}
                >
                  {sheetName}
                </button>
              )
            )
          )}
        </div>
      )}
    </div>
  );
}