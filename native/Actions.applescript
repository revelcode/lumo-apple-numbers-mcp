-- Only the worker's own workbook copy is opened, saved or closed.
on processjob(jobDir, argumentsList)
    set theAction to item 1 of argumentsList
    set inputName to jobDir & "/edited.numbers"
    set docFile to POSIX file inputName
    set jobDoc to missing value
    set mayClose to false
    try
        with timeout of 65 seconds
            tell application "/Applications/Numbers.app"
                set jobDoc to open docFile
                if jobDoc is missing value then error "Numbers could not open the staged workbook."
                set actualPath to POSIX path of (file of jobDoc as alias)
                if actualPath is not inputName then error "Unexpected document identity."
                set mayClose to true
                if theAction is "pdf" or theAction is "xlsx" then
                    set outFile to POSIX file (jobDir & "/export." & theAction)
                    if theAction is "pdf" then
                        export jobDoc to outFile as PDF
                    else
                        export jobDoc to outFile as Microsoft Excel
                    end if
                else
                    set wantedSheet to item 2 of argumentsList
                    set wantedTable to item 3 of argumentsList
                    set theSheet to sheet wantedSheet of jobDoc
                    if theAction is "delete_sheet" then
                        if (count sheets of jobDoc) < 2 then error "Keep one sheet."
                        delete theSheet
                    else
                        set theTable to table wantedTable of theSheet
                        if theAction is "formulas" or theAction is "values" then
                            repeat with i from 4 to (count of argumentsList) by 3
                                set cellAddress to item i of argumentsList
                                set cellType to item (i + 1) of argumentsList
                                set cellInput to item (i + 2) of argumentsList
                                set targetCell to cell cellAddress of theTable
                                if cellType is "formula" then
                                    if cellInput does not start with "=" then error "Invalid formula."
                                    set value of targetCell to cellInput
                                    if formula of targetCell is missing value then error "Numbers did not accept a formula."
                                else if cellType is "clear" then
                                    clear targetCell
                                else if cellType is "number" then
                                    set value of targetCell to (cellInput as real)
                                else if cellType is "boolean" then
                                    set value of targetCell to (cellInput is "true")
                                else if cellType is "text" then
                                    if cellInput starts with "=" then error "Use a dedicated formula action."
                                    set value of targetCell to cellInput
                                else
                                    error "Unknown cell type."
                                end if
                            end repeat
                        else if theAction is "sort" then
                            set sortColumn to (item 4 of argumentsList) as integer
                            if item 5 of argumentsList is "descending" then
                                sort theTable by column sortColumn of theTable direction descending
                            else
                                sort theTable by column sortColumn of theTable direction ascending
                            end if
                        else if theAction is "freeze" then
                            set header rows frozen of theTable to (item 4 of argumentsList is "yes")
                            set header columns frozen of theTable to (item 5 of argumentsList is "yes")
                        else if theAction is "unmerge" then
                            set areaName to item 4 of argumentsList
                            unmerge range areaName of theTable
                        else if theAction is "transpose" then
                            transpose theTable
                        else if theAction is "delete_table" then
                            if (count tables of theSheet) < 2 then error "Keep one table on this sheet."
                            delete theTable
                        else
                            error "Unknown Numbers action."
                        end if
                    end if
                    save jobDoc
                end if
                close jobDoc saving no
                set mayClose to false
            end tell
        end timeout
        return "OK"
    on error errText number errNumber
        if mayClose then
            try
                tell application "/Applications/Numbers.app" to close jobDoc saving no
            end try
        end if
        if errNumber is -1743 then return "Allow Numbers Actions to control Numbers in System Settings > Privacy & Security > Automation."
        return "Numbers error " & errNumber & " " & errText
    end try
end processjob
