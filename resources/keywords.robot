*** Settings ***
Resource    ../resources/Libraries.resource

*** Keywords ***
Load Format Types By Excel
    [Arguments]    ${sheet_name}    ${file}
    ${data}=   ImportData.load_excel_input    ${sheet_name}    ${file}
    ${format_dict}=   Create Dictionary
    FOR    ${element}    IN    @{data}
        ${field}=   Create Dictionary    pattern=${element['Pattern']}    fail_message=${element['Fail message']}
        Set To Dictionary    ${format_dict}    ${element['Excel']}    ${field}
    END
    RETURN    ${format_dict}

Validate Decimal Point
    [Arguments]    ${decimal_rule}    ${value}    ${pattern}    ${status}
    ${rule}=   Convert To String    ${decimal_rule}
    IF    '${rule}' == 'N/A' or '${rule}' == '0'
        RETURN    ${status}
    END
    ${rc}    ${_}=    Run Keyword And Ignore Error    Should Match Regexp    ${value}    ${pattern}
    IF    '${rc}' == 'FAIL'
        Set To Dictionary    ${status}    result=FAIL
    END
    RETURN    ${status}

Validate Mandatory
    [Arguments]    ${mandatory}    ${value}    ${status}
    IF   '${mandatory}' == 'Y' and '${value}' == ''
        ${rc}    ${_}=   Run Keyword And Ignore Error   Should Not Be Empty   ${value}
        IF   '${rc}' == 'FAIL'
            Set To Dictionary   ${status}    result=FAIL
        END
    ELSE IF   '${mandatory}' == 'N' and '${value}' != ''
        Set To Dictionary   ${status}   result=PASS
    END
    RETURN    ${status}

Validate Allow Null
    [Arguments]    ${allow_null}    ${value}    ${status}
    IF   '${allow_null}' == 'N' and '${value}' == ''
        ${rc}    ${_}=   Run Keyword And Ignore Error   Should Not Be Empty   ${value}
        IF   '${rc}' == 'FAIL'
            Set To Dictionary   ${status}    result=FAIL
        END
    ELSE IF   '${allow_null}' == 'Y' and '${value}' != $null
        Set To Dictionary   ${status}   result=PASS
    END
    RETURN    ${status}

Validate Min
    [Arguments]    ${min}    ${value}    ${status}
    IF   '${min}' != '' and '${value}' != '' and '${min}' != 'N/A' and '${min}' != 'None'
        ${val_num}=   Convert To Number   ${value}
        ${min_num}=   Convert To Number   ${min}
        ${rc}    ${_}=   Run Keyword And Ignore Error   Should Be True   ${val_num} > ${min_num}
        IF   '${rc}' == 'FAIL'
            Set To Dictionary   ${status}    result=FAIL
        END
    END
    RETURN    ${status}

Validate Max
    [Arguments]    ${max}    ${value}    ${status}
    IF   '${max}' != '' and '${value}' != '' and '${max}' != 'N/A' and '${max}' != 'None'
        ${val_num}=   Convert To Number   ${value}
        ${max_num}=   Convert To Number   ${max}
        ${rc}    ${_}=   Run Keyword And Ignore Error   Should Be True   ${val_num} < ${max_num}
        IF   '${rc}' == 'FAIL'
            Set To Dictionary   ${status}    result=FAIL
        END
    END
    RETURN    ${status}

Validate Pattern
    [Arguments]    ${pattern}    ${value}    ${status}
    ${ws_pattern}=    Set Variable    [\\s*]
    ${value}=         Set Variable If    $pattern != $ws_pattern    ${value.strip()}    ${value}
    ${rc}   ${message}=    Run Keyword And Ignore Error   Should Match Regexp    ${value}    ${pattern}
    IF    '${rc}' == 'FAIL'
        Set To Dictionary    ${status}    result=FAIL
    END
    RETURN    ${status}
    
Validate Report file
    [Arguments]    ${format_dict}    ${data_input}
    ${text}=   Get File    ${REPORT_FILE}
    @{lines}=   Split To Lines    ${text}   
    ${results}=  Create List
    FOR  ${line}    IN   @{lines}
        ${line_results}=   Validate Line    ${line}    ${format_dict}    ${data_input}
        Append To List   ${results}   ${line_results}
    END
    ${table_data}=   Prepare Export Data   ${results}
    Export To Excel   ${table_data}    ${OUTPUT_EXCEL}

Validate Line
    [Arguments]  ${line}  ${format_dict}  ${data_input}
    ${report}=  Create List
    Run Keyword If  '${line[0]}' == 'H'  Should Match Regexp  ${line}  ^H.*$
    Run Keyword If  '${line[0]}' == 'D'  Should Match Regexp  ${line}  ^D.*$
    FOR  ${row}  IN  @{data_input}k
        ${section}=  Set Variable  ${row}[Section]
        IF  '${section}' != '${line[0]}'
            Continue For Loop
        END
        ${start}=  Evaluate  int(float(${row}[Start Position]))
        ${length}=  Evaluate  int(float(${row}[Length]))
        ${s_length}=  Evaluate  ${start - 1} + ${length}
        ${type}=  Convert To String  ${row}[Type]
        ${decimal_point}=  Set Variable  ${row}[Decimal Point]
        ${min}=  Set Variable  ${row}[Min]
        ${max}=  Set Variable  ${row}[Max]
        ${mandatory}=  Set Variable  ${row}[Mandatory]
        ${allow_null}=  Set Variable  ${row}[Allow Null]
        ${field}=  Set Variable  ${row}[Field]
        ${value}=  Get Substring  ${line}  ${start - 1}  ${s_length}
        ${type_info}=  Get From Dictionary  ${format_dict}  ${type}
        ${pattern}=  Get From Dictionary  ${type_info}  pattern
        ${pattern}=  Set Variable  ${pattern.strip()}
        ${fail_message}=  Get From Dictionary  ${type_info}  fail_message
        ${fail_field}=  Create List  ${field}  ${fail_message}
        ### Validate
        ${status}=  Create Dictionary  field=${field}  value=${value}  result=PASS  fail_message=${fail_field}
        Validate Decimal Point  ${decimal_point}  ${value}  ${pattern}  ${status}
        Validate Min  ${min}  ${value}  ${status}
        Validate Max  ${max}  ${value}  ${status}
        Validate Mandatory  ${mandatory}  ${value}  ${status}
        Validate Allow Null  ${allow_null}  ${value}  ${status}
        Validate Pattern  ${pattern}  ${value}  ${status}
        Append To List  ${report}  ${status}
    END
    RETURN  ${report}

Prepare Export Data
    [Arguments]    ${results}
    ${table}=  Create List
    ${last_sig}=  Set Variable    None
    ${count_fail}=  Set Variable    0
    ${count_pass}=  Set Variable    0
    FOR  ${record}  IN  @{results}
        ${sig}=  Create List
        FOR  ${item}  IN  @{record}
            ${fname}=  Get From Dictionary  ${item}  field
            Append To List  ${sig}  ${fname}
        END
        ${sig_str}=  Catenate  SEPARATOR=|,   @{sig}
        IF  '${last_sig}' != '${sig_str}'
            IF  '${last_sig}' != 'NONE'
                ${blank}=  Create List
                Append To List  ${table}  ${blank}
            END
            ${header}=  Copy List  ${sig}
            Append To List  ${header}  Result
            Append To List  ${header}  Fail Message
            Append To List  ${table}  ${header}
            ${last_sig}=  Set Variable    ${sig_str}
        END
        ${row}=  Create List
        ${row_result}=  Set Variable  PASS
        ${col_message}=  Create List
        FOR  ${item}  IN  @{record}
            ${value}=  Get From Dictionary  ${item}  value
            ${mess}=   Get From Dictionary  ${item}  fail_message
            ${res}=    Get From Dictionary  ${item}  result
            ${cell}=   Create Dictionary    value=${value}    result=${res}
            Append To List  ${row}  ${cell}
            IF    '${res}' == 'FAIL'
                ${row_result}=    Set Variable    FAIL
            END
            Run Keyword If  '${res}' == 'FAIL'  Append To List  ${col_message}  ${mess}
        END
        FOR  ${head}  IN  @{record}
            ${rec_type}=  Get From Dictionary  ${head}  value
            IF  '${rec_type}' == 'D'
                ${count_fail}=  Run Keyword If  '${row_result}' == 'FAIL'
                ...    Evaluate  int('${count_fail}') + 1
                ...    ELSE  Set Variable  ${count_fail}
                ${count_pass}=  Run Keyword If  '${row_result}' == 'PASS'
                ...    Evaluate  int('${count_pass}') + 1
                ...    ELSE  Set Variable  ${count_pass}
            END
        END
        Append To List  ${row}  ${row_result}
        Append To List  ${row}  ${col_message}
        Append To List  ${table}  ${row}
    END
    ${total_fail_row}=  Create List  Total  FAILED  ${count_fail}
    ${total_pass_row}=  Create List  Total  PASSED  ${count_pass}
    Append To List  ${table}  ${total_fail_row}
    Append To List  ${table}  ${total_pass_row}
    RETURN  ${table}

Export To Excel
    [Arguments]    ${test_result}    ${file_name}
    Export Excel  ${test_result}  ${file_name}

Normalize Value
    [Arguments]    ${value}    ${encoding}=utf-8
    # return early for empty
    Run Keyword If    '${value}' == ''    RETURN    ${value}
    # if it's bytes -> decode with encoding (replace errors)
    ${is_bytes}=    Evaluate    isinstance(${value}, bytes)
    IF    '${is_bytes}' == 'True'
        ${value}=    Evaluate    ${value}.decode('${encoding}', 'replace')
    ELSE
        # if it contains escaped sequences like \x.. or \u.... un-escape them
        ${has_esc}=    Evaluate    ('\\\\x' in ${value}) or ('\\\\u' in ${value})
        IF    '${has_esc}' == 'True'
            ${value}=    Evaluate    ${value}.encode('utf-8').decode('unicode_escape')
        END
    END
    # remove stray CR/LF escape sequences and trim
    ${value}=    Replace String    ${value}    \\r    ${EMPTY}
    ${value}=    Replace String    ${value}    \\n    ${EMPTY}
    ${value}=    Strip String    ${value}
    RETURN    ${value}

Validate extract data following spec sheet
    [Arguments]    ${extract_data}
    ${results}=    Create List
    FOR    ${line_data}    IN    @{extract_data}
        ${report}=    Create List
        FOR    ${field}    IN    @{line_data}
            ${mandatory_flag}=    Set Variable If    ${field.Mandatory}    Y    N
            ${allow_null_flag}=   Set Variable If    ${field.allow_empty}    Y    N
            ${fail_field}=        Create List    ${field.name}
            ${status}=    Create Dictionary
            ...    field=${field.name}
            ...    value=${field.value}
            ...    result=PASS
            ...    fail_message=${fail_field}
            Validate Decimal Point    ${field.decimal_point}    ${field.value}    ${field.pattern}    ${status}
            Validate Min              ${field.min_value}        ${field.value}    ${status}
            Validate Max              ${field.max_value}        ${field.value}    ${status}
            Validate Mandatory        ${mandatory_flag}         ${field.value}    ${status}
            Validate Allow Null       ${allow_null_flag}        ${field.value}    ${status}
            Validate Pattern          ${field.pattern}          ${field.value}    ${status}
            Append To List    ${report}    ${status}
        END
        Append To List    ${results}    ${report}
    END
    ${table_data}=    Prepare Export Data    ${results}
    Export To Excel    ${table_data}    ${OUTPUT_EXCEL}

    
