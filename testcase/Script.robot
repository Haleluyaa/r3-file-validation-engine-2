*** Settings ***
Resource    ../resources/keywords.robot

*** Test Cases ***
Check Report Format
    ${format_types}=   Load Format Types By Excel    ${SHEET_FORMAT}    ${INPUT_EXCEL}
    ${data_input}=   ImportData.load_excel_input    ${SHEET_NAME}    ${INPUT_EXCEL}
    #Validate Report File    ${format_types}    ${data_input}
    ${data_spec}=   ImportData.build_data_structure    ${SHEET_NAME}   ${INPUT_EXCEL}
    Log To Console    ${ELIMINATOR}
    ${data_extract}=   Common.extract_data    ${INPUT_FILE}    ${ENCODING}    ${data_spec}    ${ELIMINATOR}
    ${num}    Get Length    ${data_extract}
    Log to Console    ${num}
    
