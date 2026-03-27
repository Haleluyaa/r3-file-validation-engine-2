*** Settings ***
Resource    ../resources/keywords.robot

*** Test Cases ***
Check Report Format
    ${format_types}=   Load Format Types By Excel    ${SHEET_FORMAT}    ${CURDIR}    ${FILE_NAME}
    ${data_input}=   ImportData.load_excel_input    ${SHEET_NAME}    ${CURDIR}    ${FILE_NAME}
    Validate Report File    ${format_types}    ${data_input}
