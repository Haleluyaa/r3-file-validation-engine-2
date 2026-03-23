*** Settings ***
Resource    ../resources/keywords.robot

*** Test Cases ***
Test Load Format Types By Excel
    ${data}=    Load Format Types By Excel    Sheet1    .    test.xlsx
    Log    ${data}
