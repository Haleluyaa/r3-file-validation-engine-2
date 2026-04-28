*** Settings ***
Resource    ../resources/keywords.robot

*** Test Cases ***
Check Report Format
    ${data_spec}=      ImportData.build_data_structure    ${SHEET_NAME}    ${INPUT_EXCEL}
    ${data_extract}=   Common.extract_data    ${INPUT_FILE}    ${ENCODING}    ${data_spec}    ${ELIMINATOR}
    Validate extract data following spec sheet    ${data_extract}