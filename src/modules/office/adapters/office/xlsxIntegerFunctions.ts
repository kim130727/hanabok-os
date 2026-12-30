import type {XlsxAsyncEditorApi,XlsxPluginSelection} from "@betteroffice/xlsx-react";

export const integerFunctions=[
  {id:"xlsx.401",name:"SUMSQ",description:"각 숫자를 제곱한 뒤 더합니다.",arity:"many",example:"3, 4"},
  {id:"xlsx.402",name:"SUMX2MY2",description:"두 범위에서 각 쌍의 제곱 차를 더합니다.",arity:"pair",example:"A2:A4, B2:B4"},
  {id:"xlsx.403",name:"SUMX2PY2",description:"두 범위에서 각 쌍의 제곱 합을 더합니다.",arity:"pair",example:"A2:A4, B2:B4"},
  {id:"xlsx.404",name:"SUMXMY2",description:"두 범위에서 각 쌍의 차를 제곱해 더합니다.",arity:"pair",example:"A2:A4, B2:B4"},
  {id:"xlsx.405",name:"GCD",description:"음이 아닌 숫자의 소수 부분을 버리고 최대공약수를 구합니다.",arity:"many",example:"12, 18"},
  {id:"xlsx.406",name:"LCM",description:"음이 아닌 숫자의 소수 부분을 버리고 최소공배수를 구합니다.",arity:"many",example:"4, 6"},
  {id:"xlsx.407",name:"QUOTIENT",description:"분자를 분모로 나누고 몫의 소수 부분을 버립니다.",arity:"two",example:"-7, 3"},
  {id:"xlsx.408",name:"SIGN",description:"양수는 1, 음수는 -1, 0은 0을 반환합니다.",arity:"one",example:"-2"},
  {id:"xlsx.409",name:"EVEN",description:"0에서 멀어지는 방향으로 짝수까지 올림합니다.",arity:"one",example:"-3"},
  {id:"xlsx.410",name:"ODD",description:"0에서 멀어지는 방향으로 홀수까지 올림합니다.",arity:"one",example:"2.1"},
] as const;
export const roundingFunctions=[
  {id:"xlsx.411",name:"CEILING",description:"지정한 배수로 올림합니다. 두 인수가 모두 음수면 0에서 멀어집니다.",arity:"multiple",example:"4.3, 2"},
  {id:"xlsx.412",name:"FLOOR",description:"지정한 배수로 내림합니다. 두 인수가 모두 음수면 0에 가까워집니다.",arity:"multiple",example:"-4.3, 2"},
  {id:"xlsx.413",name:"CEILING.PRECISE",description:"배수의 부호와 관계없이 큰 쪽으로 올림합니다.",arity:"optional",example:"-4.3, -2"},
  {id:"xlsx.414",name:"FLOOR.PRECISE",description:"배수의 부호와 관계없이 작은 쪽으로 내림합니다.",arity:"optional",example:"-4.3"},
  {id:"xlsx.415",name:"ISO.CEILING",description:"배수의 절댓값을 기준으로 큰 쪽으로 올림합니다.",arity:"optional",example:"-4.3, 2"},
  {id:"xlsx.416",name:"MULTINOMIAL",description:"합의 계승을 각 수의 계승의 곱으로 나눕니다.",arity:"many",example:"2, 3, 4"},
  {id:"xlsx.417",name:"FACT",description:"소수 부분을 버린 뒤 계승을 구합니다.",arity:"one",example:"5"},
  {id:"xlsx.418",name:"FACTDOUBLE",description:"2씩 줄여 가며 곱한 이중 계승을 구합니다.",arity:"one",example:"7"},
  {id:"xlsx.419",name:"COMBIN",description:"중복 없이 고르는 조합의 수를 구합니다.",arity:"choice",example:"5, 2"},
  {id:"xlsx.420",name:"COMBINA",description:"중복을 허용해 고르는 조합의 수를 구합니다.",arity:"choice",example:"3, 4"},
] as const;
export const trigFunctions=[
  {id:"xlsx.421",name:"LOG10",description:"양수의 상용로그(밑 10)를 구합니다.",arity:"positive",example:"1000"},
  {id:"xlsx.422",name:"ACOS",description:"−1부터 1까지의 값에 대한 아크코사인을 라디안으로 구합니다.",arity:"unit",example:"0.5"},
  {id:"xlsx.423",name:"ASIN",description:"−1부터 1까지의 값에 대한 아크사인을 라디안으로 구합니다.",arity:"unit",example:"-0.5"},
  {id:"xlsx.424",name:"ATAN",description:"아크탄젠트를 라디안으로 구합니다.",arity:"one",example:"1"},
  {id:"xlsx.425",name:"ATAN2",description:"원점에서 점 (x, y)로 향하는 각도를 라디안으로 구합니다.",arity:"coordinates",example:"3, 4"},
  {id:"xlsx.426",name:"COT",description:"라디안으로 입력한 각도의 코탄젠트를 구합니다.",arity:"radians",example:"1"},
  {id:"xlsx.427",name:"ACOT",description:"아크코탄젠트를 라디안으로 구합니다.",arity:"one",example:"-1"},
  {id:"xlsx.428",name:"SEC",description:"라디안으로 입력한 각도의 시컨트를 구합니다.",arity:"radians",example:"1"},
  {id:"xlsx.429",name:"CSC",description:"라디안으로 입력한 각도의 코시컨트를 구합니다.",arity:"radians",example:"1"},
  {id:"xlsx.430",name:"COTH",description:"쌍곡코탄젠트를 구합니다.",arity:"one",example:"1"},
] as const;
export const hyperbolicFunctions=[
  {id:"xlsx.431",name:"SINH",description:"쌍곡사인을 구합니다.",arity:"one",example:"1"},
  {id:"xlsx.432",name:"COSH",description:"쌍곡코사인을 구합니다.",arity:"one",example:"1"},
  {id:"xlsx.433",name:"TANH",description:"쌍곡탄젠트를 구합니다.",arity:"one",example:"1"},
  {id:"xlsx.434",name:"ASINH",description:"역쌍곡사인을 구합니다.",arity:"one",example:"2"},
  {id:"xlsx.435",name:"ACOSH",description:"1 이상인 수의 역쌍곡코사인을 구합니다.",arity:"one",example:"2"},
  {id:"xlsx.436",name:"ATANH",description:"역쌍곡탄젠트를 구합니다.",arity:"one",example:"0.5"},
  {id:"xlsx.437",name:"ACOTH",description:"절댓값이 1보다 큰 수의 역쌍곡코탄젠트를 구합니다.",arity:"one",example:"2"},
  {id:"xlsx.438",name:"SECH",description:"쌍곡코사인의 역수를 구합니다.",arity:"one",example:"1"},
  {id:"xlsx.439",name:"CSCH",description:"쌍곡사인의 역수를 구합니다. 0이면 #DIV/0!을 반환합니다.",arity:"one",example:"1"},
] as const;
export const matrixFunctions=[
  {id:"xlsx.441",name:"RAND",description:"0 이상 1 미만의 난수를 구합니다. 다시 계산하면 값이 바뀔 수 있습니다.",arity:"none",example:""},
  {id:"xlsx.442",name:"RANDBETWEEN",description:"두 경곗값을 포함한 범위에서 정수 난수를 구합니다.",arity:"bounds",example:"1, 6"},
  {id:"xlsx.443",name:"ROMAN",description:"0부터 3999까지의 수를 로마 숫자로 변환합니다.",arity:"roman",example:"499, 0"},
  {id:"xlsx.444",name:"ARABIC",description:"로마 숫자를 아라비아 숫자로 변환합니다.",arity:"text",example:'"XIV"'},
  {id:"xlsx.445",name:"BASE",description:"숫자를 지정한 진법의 문자열로 바꿉니다.",arity:"base",example:"255, 16, 4"},
  {id:"xlsx.446",name:"DECIMAL",description:"지정한 진법의 수를 십진수로 바꿉니다.",arity:"radix",example:'"FF", 16'},
  {id:"xlsx.447",name:"MDETERM",description:"정사각행렬의 행렬식을 구합니다.",arity:"square",example:"A2:B3"},
  {id:"xlsx.448",name:"MINVERSE",description:"정사각행렬의 역행렬을 구합니다.",arity:"square",example:"A2:B3"},
  {id:"xlsx.449",name:"MMULT",description:"첫 행렬의 열 수와 둘째 행렬의 행 수가 같아야 합니다.",arity:"product",example:"A2:B3, A2:B3"},
  {id:"xlsx.450",name:"MUNIT",description:"대각선이 1이고 나머지는 0인 단위행렬을 만듭니다.",arity:"dimension",example:"3"},
] as const;
export const textFunctions=[
  {id:"xlsx.451",name:"CHAR",description:"한국어 Windows 코드에 해당하는 문자를 구합니다.",arity:"one",example:"65"},
  {id:"xlsx.452",name:"CODE",description:"첫 문자의 Windows 문자 코드를 구합니다.",arity:"text",example:'"가"'},
  {id:"xlsx.453",name:"UNICHAR",description:"유니코드 번호를 문자로 바꿉니다.",arity:"one",example:"128512"},
  {id:"xlsx.454",name:"UNICODE",description:"첫 문자의 유니코드 번호를 구합니다.",arity:"text",example:'"한글"'},
  {id:"xlsx.455",name:"T",description:"텍스트만 반환합니다. 숫자나 논리값은 빈 문자열이 됩니다.",arity:"value",example:'"하나복"'},
  {id:"xlsx.456",name:"NUMBERVALUE",description:"지정한 구분자에 맞춰 문자열을 숫자로 바꿉니다.",arity:"numberText",example:'"1.234,56", ",", "."'},
  {id:"xlsx.457",name:"DOLLAR",description:"한국어 Excel 기준의 원화 금액 문자열로 바꿉니다.",arity:"currency",example:"1234.56"},
  {id:"xlsx.458",name:"FIXED",description:"소수 자릿수와 천 단위 구분을 지정해 숫자를 문자열로 바꿉니다.",arity:"fixed",example:"1234.567, 2, FALSE"},
  {id:"xlsx.459",name:"BAHTTEXT",description:"태국 바트 금액을 태국어로 적습니다.",arity:"one",example:"1234.56"},
  {id:"xlsx.460",name:"PHONETIC",description:"셀이나 범위의 발음 정보를 읽습니다.",arity:"reference",example:"A2"},
] as const;
export const splitFunctions=[
  {id:"xlsx.461",name:"TEXTBEFORE",description:"지정한 구분자 앞의 텍스트를 가져옵니다.",arity:"side",example:'"서울,부산,제주", ",", -1'},
  {id:"xlsx.462",name:"TEXTAFTER",description:"지정한 구분자 뒤의 텍스트를 가져옵니다.",arity:"side",example:'"서울,부산,제주", ","'},
  {id:"xlsx.463",name:"TEXTSPLIT",description:"구분자에 따라 텍스트를 여러 열과 행으로 나눕니다.",arity:"split",example:'"가,나;다,라", ",", ";"'},
  {id:"xlsx.464",name:"ARRAYTOTEXT",description:"범위를 한 문자열로 바꿉니다. 형식 1은 행과 열을 구분합니다.",arity:"arrayText",example:"A2:B3, 1"},
  {id:"xlsx.465",name:"VALUETOTEXT",description:"값을 텍스트로 변환합니다. 형식 1은 문자열에 큰따옴표를 붙입니다.",arity:"valueText",example:'"하나복", 1'},
  {id:"xlsx.466",name:"ASC",description:"전각 문자를 반각 문자로 바꿉니다.",arity:"text",example:'"ＡＢＣ　１２３"'},
  {id:"xlsx.467",name:"DBCS",description:"반각 문자를 전각 문자로 바꿉니다.",arity:"text",example:'"ABC 123"'},
  {id:"xlsx.468",name:"UPPER",description:"문자열을 대문자로 변환합니다.",arity:"text",example:'"서울 Office"'},
  {id:"xlsx.468",name:"LOWER",description:"문자열을 소문자로 변환합니다.",arity:"text",example:'"서울 Office"'},
  {id:"xlsx.469",name:"JIS",description:"JIS 호환 이름으로 전각 변환을 요청합니다. DBCS로 저장합니다.",arity:"text",example:'"ABC 123"'},
  {id:"xlsx.470",name:"FINDB",description:"첫 일치 위치를 바이트 단위로 구합니다. 첫 위치는 1입니다.",arity:"findBytes",example:'"글", "한글"'},
] as const;

export const legacyFunctions=[
  {id:"xlsx.471",name:"LEFTB",description:"왼쪽부터 지정한 바이트만큼 가져옵니다.",arity:"byteSide",example:'"서울역", 4'},
  {id:"xlsx.472",name:"RIGHTB",description:"오른쪽부터 지정한 바이트만큼 가져옵니다.",arity:"byteSide",example:'"서울역", 2'},
  {id:"xlsx.473",name:"MIDB",description:"지정한 바이트 위치부터 텍스트를 가져옵니다.",arity:"byteMid",example:'"A한글B", 2, 4'},
  {id:"xlsx.474",name:"LENB",description:"텍스트의 길이를 바이트로 구합니다.",arity:"text",example:'"서울 ABC"'},
  {id:"xlsx.475",name:"REPLACEB",description:"바이트로 지정한 부분을 다른 텍스트로 바꿉니다.",arity:"byteReplace",example:'"서울역", 1, 4, "부산"'},
  {id:"xlsx.476",name:"SEARCHB",description:"대소문자를 구분하지 않고 일치하는 시작 바이트를 찾습니다.",arity:"findBytes",example:'"abc", "서울ABC"'},
  {id:"xlsx.477",name:"REGEXTEST",description:"패턴과 일치하는 부분이 있으면 TRUE를 반환합니다.",arity:"regexTest",example:'"주문 123", "[0-9]+"'},
  {id:"xlsx.478",name:"REGEXEXTRACT",description:"처음 일치한 값, 전체 일치 또는 캡처 그룹을 추출합니다.",arity:"regexExtract",example:'"A12 B34", "[0-9]+", 1'},
  {id:"xlsx.479",name:"REGEXREPLACE",description:"패턴에 맞는 부분을 바꿉니다. 음수 순번은 뒤에서 셉니다.",arity:"regexReplace",example:'"서울 123", "[0-9]+", "***"'},
  {id:"xlsx.480",name:"DETECTLANGUAGE",description:"외부 전송 없이 문자와 단어로 언어 코드를 추정합니다.",arity:"language",example:'"안녕하세요"'},
] as const;
export const calendarFunctions=[
  {id:"xlsx.481",name:"DATEVALUE",description:"날짜로 쓴 문자열을 Excel 날짜 일련번호로 바꿉니다.",arity:"dateText",example:'"2024-02-29"'},
  {id:"xlsx.482",name:"TIMEVALUE",description:"시각을 하루에 대한 비율로 바꿉니다. 정오는 0.5입니다.",arity:"timeText",example:'"12:00"'},
  {id:"xlsx.483",name:"DAYS360",description:"한 달을 30일로 보고 날짜 차이를 계산합니다.",arity:"days360",example:"45351, 45382, TRUE"},
  {id:"xlsx.484",name:"WORKDAY.INTL",description:"주말과 휴일을 건너뛰어 지정한 근무일 뒤의 날짜를 구합니다.",arity:"workday",example:'"2024-01-01", 5, "0000011"'},
  {id:"xlsx.485",name:"NETWORKDAYS.INTL",description:"시작일과 종료일을 포함해 근무일 수를 셉니다.",arity:"networkDays",example:'45292, 45298, "0000011"'},
  {id:"xlsx.486",name:"ISOWEEKNUM",description:"목요일이 속한 해를 기준으로 ISO 주차를 구합니다.",arity:"isoWeek",example:'"2021-01-01"'},
  {id:"xlsx.487",name:"EDATE",description:"월을 이동합니다. 같은 날짜가 없으면 그달 말일을 사용합니다.",arity:"months",example:'"2024-01-31", 1'},
  {id:"xlsx.488",name:"EOMONTH",description:"윤년을 반영해 지정한 달의 마지막 날짜를 구합니다.",arity:"months",example:'"2024-01-31", 1'},
  {id:"xlsx.489",name:"WEEKNUM",description:"주의 시작 요일과 계산 방식에 따라 주차를 구합니다.",arity:"week",example:'"2021-01-01", 21'},
  {id:"xlsx.490",name:"YEARFRAC",description:"두 날짜 사이의 기간을 연 단위로 환산합니다.",arity:"yearBasis",example:"45292, 45658, 1"},
] as const;
export const referenceFunctions=[
  {id:"xlsx.491",name:"ADDRESS",description:"행과 열 번호로 셀 주소를 만듭니다.",arity:"address",example:"3, 2, 1, TRUE"},
  {id:"xlsx.492",name:"AREAS",description:"쉼표로 구분한 참조 영역의 개수를 셉니다.",arity:"areas",example:"A1:B3, D1:D3"},
  {id:"xlsx.493",name:"COLUMN",description:"참조의 첫 열 번호를 구합니다. 비우면 현재 열을 사용합니다.",arity:"position",example:""},
  {id:"xlsx.494",name:"COLUMNS",description:"참조 범위의 열 개수를 셉니다.",arity:"extent",example:"A1:C4"},
  {id:"xlsx.495",name:"ROW",description:"참조의 첫 행 번호를 구합니다. 비우면 현재 행을 사용합니다.",arity:"position",example:""},
  {id:"xlsx.496",name:"ROWS",description:"참조 범위의 행 개수를 셉니다.",arity:"extent",example:"A1:C4"},
  {id:"xlsx.497",name:"SHEET",description:"시트 순서를 구합니다. 비우면 현재 시트를 사용합니다.",arity:"sheet",example:""},
  {id:"xlsx.498",name:"SHEETS",description:"시트 수를 셉니다. 비우면 통합 문서 전체를 셉니다.",arity:"sheets",example:""},
  {id:"xlsx.499",name:"FORMULATEXT",description:"첫 셀의 수식을 등호와 함께 표시합니다. 수식이 없으면 #N/A입니다.",arity:"formulaText",example:"A1"},
  {id:"xlsx.500",name:"HYPERLINK",description:"웹 주소나 통합 문서 안의 위치에 표시할 링크를 만듭니다.",arity:"hyperlink",example:'"#A1", "첫 셀로 이동"'},
] as const;
export const quantileFunctions=[
  {id:"xlsx.541",name:"PERCENTILE.EXC",description:"양 끝점을 제외한 백분위수의 값을 구합니다.",arity:"percentile",example:"A2:B4, 25%"},
  {id:"xlsx.542",name:"PERCENTRANK.INC",description:"최솟값과 최댓값을 포함한 상대 순위를 구합니다.",arity:"percentRank",example:"A2:B4, 3, 3"},
  {id:"xlsx.543",name:"PERCENTRANK.EXC",description:"양 끝점을 제외한 상대 순위를 구합니다.",arity:"percentRank",example:"A2:B4, 3, 3"},
  {id:"xlsx.544",name:"QUARTILE.INC",description:"최솟값과 최댓값을 포함해 사분위수를 구합니다.",arity:"quartile",example:"A2:B4, 1"},
  {id:"xlsx.545",name:"QUARTILE.EXC",description:"양 끝점을 제외하고 사분위수를 구합니다.",arity:"quartile",example:"A2:B4, 1"},
  {id:"xlsx.546",name:"RANK.AVG",description:"같은 값은 해당 순위의 평균으로 표시합니다.",arity:"rankAvg",example:"3, A2:B4, 0"},
  {id:"xlsx.547",name:"MODE.MULT",description:"가장 자주 나타나는 값을 한 열에 모두 표시합니다.",arity:"modes",example:"A2:B4"},
  {id:"xlsx.548",name:"STDEVA",description:"논리값과 텍스트를 포함해 표본 표준편차를 구합니다.",arity:"many",example:"A2:B4"},
  {id:"xlsx.549",name:"STDEVPA",description:"논리값과 텍스트를 포함해 모집단 표준편차를 구합니다.",arity:"many",example:"A2:B4"},
  {id:"xlsx.550",name:"VARA",description:"논리값과 텍스트를 포함해 표본 분산을 구합니다.",arity:"many",example:"A2:B4"},
] as const;

export const statisticsFunctions=[
  {id:"xlsx.531",name:"AVEDEV",description:"평균에서 각 값까지의 거리의 평균을 구합니다.",arity:"many",example:"A2:A4"},
  {id:"xlsx.532",name:"AVERAGEA",description:"참조 범위의 논리값과 텍스트도 포함해 평균을 구합니다.",arity:"many",example:"A2:B4"},
  {id:"xlsx.533",name:"DEVSQ",description:"각 값에서 평균을 뺀 차이를 제곱해 모두 더합니다.",arity:"many",example:"A2:A4"},
  {id:"xlsx.534",name:"GEOMEAN",description:"양수의 기하평균을 구합니다.",arity:"many",example:"A2:A4"},
  {id:"xlsx.535",name:"HARMEAN",description:"양수의 조화평균을 구합니다.",arity:"many",example:"A2:A4"},
  {id:"xlsx.536",name:"TRIMMEAN",description:"작은 값과 큰 값을 같은 개수만큼 제외하고 평균을 구합니다.",arity:"trimMean",example:"A2:B4, 50%"},
  {id:"xlsx.537",name:"KURT",description:"정규분포를 기준으로 표본의 초과 첨도를 구합니다.",arity:"many",example:"A2:B4"},
  {id:"xlsx.538",name:"SKEW",description:"표본의 왜도를 구합니다.",arity:"many",example:"1, 2, 3, 9"},
  {id:"xlsx.539",name:"SKEW.P",description:"모집단 전체의 왜도를 구합니다.",arity:"many",example:"1, 2, 3, 9"},
  {id:"xlsx.540",name:"STANDARDIZE",description:"평균에서 표준편차의 몇 배만큼 떨어져 있는지 구합니다.",arity:"standardize",example:"A2, 4, 2"},
] as const;

export const informationFunctions=[
  {id:"xlsx.521",name:"CELL",description:"참조 범위 첫 셀의 주소, 내용 또는 서식 정보를 구합니다.",arity:"cellInfo",example:'"address", A2'},
  {id:"xlsx.522",name:"INFO",description:"현재 계산 환경이나 열려 있는 시트 정보를 구합니다.",arity:"environment",example:'"recalc"'},
  {id:"xlsx.523",name:"ERROR.TYPE",description:"오류 종류를 숫자로 표시합니다. 오류가 없으면 #N/A입니다.",arity:"errorType",example:"#DIV/0!"},
  {id:"xlsx.524",name:"ISFORMULA",description:"참조한 셀에 수식이 있는지 확인합니다.",arity:"formulaCheck",example:"A2"},
  {id:"xlsx.525",name:"ISREF",description:"입력이 실제 셀 또는 범위 참조인지 확인합니다.",arity:"refCheck",example:"A2:B4"},
  {id:"xlsx.526",name:"ISEVEN",description:"소수 부분을 버린 값이 짝수인지 확인합니다.",arity:"parity",example:"A2"},
  {id:"xlsx.527",name:"ISODD",description:"소수 부분을 버린 값이 홀수인지 확인합니다.",arity:"parity",example:"A2"},
  {id:"xlsx.528",name:"ISNONTEXT",description:"빈 셀과 오류를 포함해 텍스트가 아닌 값인지 확인합니다.",arity:"typeCheck",example:"A2"},
  {id:"xlsx.529",name:"ISLOGICAL",description:"참조한 값이 TRUE 또는 FALSE 논리값인지 확인합니다.",arity:"typeCheck",example:"A2"},
  {id:"xlsx.530",name:"ISNUMBER",description:"숫자인지 확인합니다. 오류와 숫자 모양의 텍스트는 FALSE입니다.",arity:"typeCheck",example:"A2"},
] as const;

export const lambdaFunctions=[
  {id:"xlsx.511",name:"HSTACK",description:"범위를 왼쪽부터 가로로 이어 붙입니다.",arity:"stack",example:"A2:A4, B2:B3"},
  {id:"xlsx.512",name:"MAP",description:"각 위치의 값에 같은 계산을 적용합니다.",arity:"map",example:"A2:A4, B2:B4, LAMBDA(x,y,x+y)"},
  {id:"xlsx.513",name:"REDUCE",description:"행 순서로 계산한 마지막 누적값을 구합니다.",arity:"fold",example:"0, A2:A4, LAMBDA(acc,x,acc+x)"},
  {id:"xlsx.514",name:"SCAN",description:"각 위치까지의 누적값을 원래 모양으로 표시합니다.",arity:"fold",example:"0, A2:A4, LAMBDA(acc,x,acc+x)"},
  {id:"xlsx.515",name:"BYROW",description:"행마다 한 개의 결과를 구합니다.",arity:"axis",example:"A2:B4, LAMBDA(x,SUM(x))"},
  {id:"xlsx.516",name:"BYCOL",description:"열마다 한 개의 결과를 구합니다.",arity:"axis",example:"A2:B4, LAMBDA(x,MAX(x))"},
  {id:"xlsx.517",name:"MAKEARRAY",description:"1부터 시작하는 행과 열 번호로 값을 만듭니다.",arity:"make",example:"3, 2, LAMBDA(i,j,i*j)"},
  {id:"xlsx.518",name:"ISOMITTED",description:"람다의 두 번째 인수를 생략했는지 확인합니다.",arity:"omitted",example:"A2,"},
  {id:"xlsx.519",name:"LAMBDA",description:"재귀 호출로 팩토리얼 또는 1부터의 합을 구합니다.",arity:"recursion",example:"5, *"},
  {id:"xlsx.520",name:"LET",description:"안쪽에서 같은 이름을 다시 정의하고 바깥 값을 더합니다.",arity:"shadow",example:"x, A2, x+1, x*2"},
] as const;

export const arrayFunctions=[
  {id:"xlsx.501",name:"TAKE",description:"지정한 수만큼 행과 열을 가져옵니다.",arity:"slice",example:"A2:B4, 2"},
  {id:"xlsx.502",name:"DROP",description:"지정한 행과 열을 제외한 나머지를 가져옵니다.",arity:"slice",example:"A2:B4, 1"},
  {id:"xlsx.503",name:"CHOOSECOLS",description:"범위에서 원하는 열을 지정한 순서로 선택합니다.",arity:"chooseAxis",example:"A2:B4, 2, 1"},
  {id:"xlsx.504",name:"CHOOSEROWS",description:"범위에서 원하는 행을 지정한 순서로 선택합니다.",arity:"chooseAxis",example:"A2:B4, 1, -1"},
  {id:"xlsx.505",name:"TOROW",description:"범위를 한 행으로 펼칩니다.",arity:"flatten",example:"A2:B4, 0, FALSE"},
  {id:"xlsx.506",name:"TOCOL",description:"범위를 한 열로 펼칩니다.",arity:"flatten",example:"A2:B4, 0, TRUE"},
  {id:"xlsx.507",name:"WRAPROWS",description:"한 줄의 값을 왼쪽부터 채우고 다음 행으로 넘깁니다.",arity:"wrap",example:'A2:A4, 2, "-"'},
  {id:"xlsx.508",name:"WRAPCOLS",description:"한 줄의 값을 위에서부터 채우고 다음 열로 넘깁니다.",arity:"wrap",example:'A2:A4, 2, "-"'},
  {id:"xlsx.509",name:"EXPAND",description:"원본을 왼쪽 위에 두고 지정한 크기까지 빈자리를 채웁니다.",arity:"expand",example:'A2:B3, 3, 3, "-"'},
  {id:"xlsx.510",name:"VSTACK",description:"여러 범위를 위에서 아래로 이어 붙입니다.",arity:"stack",example:"A2:B3, A4:B4"},
] as const;
const functions=[...quantileFunctions,...statisticsFunctions,...informationFunctions,...lambdaFunctions,...arrayFunctions,...referenceFunctions,...calendarFunctions,...legacyFunctions,...splitFunctions,...textFunctions,...matrixFunctions,...integerFunctions,...roundingFunctions,...trigFunctions,...hyperbolicFunctions];

// XLSX-440 shares the ATANH control. Cell references are evaluated by the workbook.
export function atanhBoundary(raw:string) {
  const x=Number(raw.trim());
  if (Number.isFinite(x)&&Math.abs(x)>=1)
    return "이 값은 계산 범위를 벗어나 #NUM!을 반환합니다.";
  return "−1보다 크고 1보다 작은 수를 입력하세요. 양 끝값은 제외합니다.";
}
export type Entry=typeof functions[number];
export const argumentHelp={
  percentile:"범위, 비율",percentRank:"범위, 값, 자릿수(선택)",quartile:"범위, 사분위 번호",
  rankAvg:"값, 범위, 정렬 방향(선택)",modes:"숫자 또는 범위 1~255개",
  trimMean:"범위, 양쪽에서 제외할 전체 비율",standardize:"값, 평균, 표준편차",
  cellInfo:"정보 종류, 셀 또는 범위",environment:"정보 종류(큰따옴표로 입력)",
  errorType:"오류, 값 또는 셀 1개",formulaCheck:"수식을 검사할 셀 1개",refCheck:"셀, 범위 또는 값",
  parity:"숫자 또는 셀 1개",typeCheck:"셀 또는 값 1개",
  map:"같은 크기의 범위 1~8개, LAMBDA(매개변수…, 계산식)",
  fold:"초깃값, 범위, LAMBDA(누적값, 값, 계산식)",
  axis:"범위, LAMBDA(이름, 집계 함수(이름))",
  make:"행 수, 열 수, LAMBDA(행, 열, 계산식)",
  omitted:"첫 값, 두 번째 값(선택)",recursion:"정수 또는 셀, 연산자(* 또는 +)",
  shadow:"이름, 바깥 값, 안쪽 값 식, 안쪽 계산식",
  slice:"범위, 행 수, 열 수(선택)",chooseAxis:"범위, 번호 1~32개",
  flatten:"범위, 제외 옵션(0~3), 열 우선 여부(선택)",
  wrap:"한 행 또는 한 열, 줄 길이, 채울 값(선택)",expand:"범위, 행 수, 열 수(선택), 채울 값(선택)",
  stack:"범위 1~32개",
  address:"행, 열, 고정 방식, A1 방식 여부, 시트 이름",
  areas:"셀 또는 범위 1~32개",position:"셀 또는 범위(선택)",extent:"셀 또는 범위",
  sheet:"시트 이름 또는 참조(선택)",sheets:"셀, 범위 또는 시트 간 참조(선택)",
  formulaText:"수식이 있는 셀 또는 범위",hyperlink:"링크 주소, 표시할 값(선택)",
  dateText:"날짜 문자열 또는 셀",timeText:"시각 문자열 또는 셀",
  days360:"시작일, 종료일, 유럽식 여부(기본 FALSE)",
  workday:"시작일, 근무일 수, 주말(선택), 휴일 범위(선택)",
  networkDays:"시작일, 종료일, 주말(선택), 휴일 범위(선택)",
  isoWeek:"날짜 또는 셀",months:"시작일, 이동할 개월 수",
  week:"날짜, 주차 방식(1, 2, 11~17, 21)",yearBasis:"시작일, 종료일, 기준(0~4)",
  byteSide:"텍스트, 바이트 수(기본 1)",byteMid:"텍스트, 시작 위치, 바이트 수",
  byteReplace:"텍스트, 시작 위치, 바이트 수, 바꿀 문자열",language:"문자열 또는 텍스트 셀",
  regexTest:"텍스트, 패턴, 대소문자 옵션",regexExtract:"텍스트, 패턴, 추출 모드, 대소문자 옵션",
  regexReplace:"텍스트, 패턴, 바꿀 문자열, 순번, 대소문자 옵션",
  side:"텍스트, 구분자, 순번, 일치 모드, 끝 일치, 못 찾을 때 값",
  split:"텍스트, 열 구분자, 행 구분자, 빈값 무시, 일치 모드, 채울 값",
  arrayText:"범위, 형식(0 또는 1)",valueText:"값, 형식(0 또는 1)",findBytes:"찾을 텍스트, 대상, 시작 바이트(선택)",
  value:"값 또는 셀 1개",reference:"셀 또는 범위 1개",numberText:"문자열, 소수점(선택), 천 단위 구분자(선택)",
  currency:"금액, 소수 자릿수(기본 0)",fixed:"숫자, 자릿수(선택), 쉼표 생략 여부(선택)",
  none:"인수 없음",bounds:"하한, 상한",roman:"숫자와 선택 형식(0~4)",text:"큰따옴표로 묶은 문자열 또는 셀",
  base:"숫자, 진법(2~36), 최소 자릿수(선택)",radix:"문자열 또는 셀, 진법(2~36)",
  square:"정사각행렬 범위",product:"첫 행렬 범위, 둘째 행렬 범위",dimension:"크기(1~32 정수)",
  positive:"양수 또는 셀 1개",unit:"−1 이상 1 이하의 수 또는 셀 1개",
  coordinates:"x 좌표, y 좌표 순서",radians:"라디안 또는 셀 1개 (절댓값 2²⁷ 미만)",
  multiple:"숫자와 배수",optional:"숫자와 선택 사항인 배수(기본값 1)",choice:"전체 개수와 고를 개수",many:"숫자 또는 범위 1~255개",pair:"크기가 같은 두 범위",two:"분자와 분모",one:"숫자 또는 셀 1개"};

function point(ref:string) {
  const match=/^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/.exec(ref);
  if (!match) throw Error("같은 시트의 셀 주소 또는 숫자를 입력하세요.");
  const col=Array.from(match[1]).reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
  const row=Number(match[2]);
  if (col>16384||row>1048576) throw Error("시트 범위를 벗어난 주소입니다.");
  return {col,row};
}

export function selectedCell(selection:XlsxPluginSelection) {
  if (!selection?.cells||selection.chartId) throw Error("수식을 넣을 셀을 먼저 선택하세요.");
  const {row,col}=selection.cells.anchor;
  return {sheetId:selection.sheetId,range:{kind:"a1" as const,a1:column(col+1)+(row+1)}};
}

function column(n:number) {
  let letters="";
  for (;n>0;n=Math.floor((n-1)/26)) letters=String.fromCharCode(65+(n-1)%26)+letters;
  return letters;
}

// Keep row and column anchoring when splitting MMULT into row-by-column products.
function matrixRange(input:string) {
  const parts=input.split(":");
  if (parts.length>2) throw Error("같은 시트의 행렬 범위를 입력하세요.");
  const first=parts[0],last=parts[1]??first;
  const a=point(first),b=point(last);
  if (a.col>b.col||a.row>b.row) throw Error("행렬은 왼쪽 위 셀부터 오른쪽 아래 셀까지 입력하세요.");
  const at=(ref:string,r:number,c:number)=>
    (ref.startsWith("$")?"$":"")+column(c)+(/\$\d+$/.test(ref)?"$":"")+r;
  return {a,b,rows:b.row-a.row+1,cols:b.col-a.col+1,
    cell:(r:number,c:number)=>at(first,a.row+r,a.col+c),
    row:(i:number)=>at(first,a.row+i,a.col)+":"+at(last,a.row+i,b.col),
    col:(i:number)=>at(first,a.row,a.col+i)+":"+at(last,b.row,a.col+i)};
}

function matrixPlan(name:"MDETERM"|"MINVERSE"|"MMULT"|"MUNIT",args:string[],address:string) {
  const source=name+"("+args.join(",")+")";
  let rows=1,cols=1;
  let element=(r:number,c:number)=>`INDEX(${source},${r+1},${c+1})`;
  const inputs=[];
  if (name==="MUNIT") {
    const n=Number(args[0]);
    if (!/^\d+$/.test(args[0])||n<1||n>32) throw Error("단위행렬 크기는 1~32 사이의 정수를 입력하세요.");
    rows=cols=n;
  } else {
    const left=matrixRange(args[0]);
    inputs.push(left);
    if (name==="MMULT") {
      const right=matrixRange(args[1]);
      inputs.push(right);
      if (left.cols!==right.rows) throw Error("첫 행렬의 열 수와 둘째 행렬의 행 수가 다릅니다.");
      if (left.cols>256) throw Error("곱하는 행과 열의 길이는 256개까지 지원합니다.");
      rows=left.rows;cols=right.cols;
      element=(r,c)=>`MMULT(${left.row(r)},${right.col(c)})`;
    } else {
      if (left.rows!==left.cols) throw Error("행과 열의 수가 같은 정사각행렬을 입력하세요.");
      if (name==="MINVERSE") {
        if (left.rows>16) throw Error("역행렬은 16×16까지 지원합니다.");
        rows=cols=left.rows;
      } else if (left.rows>52) throw Error("행렬식은 52×52까지 지원합니다.");
    }
  }
  return gridPlan(source,address,rows,cols,inputs,element,true);
}

function gridPlan(source:string,address:string,rows:number,cols:number,inputs:ReturnType<typeof matrixRange>[],
    element:(r:number,c:number)=>string,matrix=false) {
  const start=point(address);
  // The pinned engine only returns the top-left element of array formulas.
  // Bound work before allocating the grid, then submit all cells as one edit.
  if (matrix&&(rows>32||cols>32)) throw Error("결과 범위는 32×32까지 지원합니다.");
  if (rows>256||cols>256||rows*cols>1024) throw Error("결과는 최대 256행, 256열 이내에서 1,024셀까지 지원합니다.");
  const bottom=start.row+rows-1,right=start.col+cols-1;
  if (bottom>1048576||right>16384) throw Error("결과 범위가 시트를 벗어납니다.");
  if (inputs.some(({a,b})=>a.row<=bottom&&b.row>=start.row&&a.col<=right&&b.col>=start.col))
    throw Error(matrix?"결과 범위가 입력 행렬과 겹쳐 순환 참조가 발생합니다.":"결과 범위가 입력 셀과 겹쳐 순환 참조가 발생합니다.");
  if (matrix&&rows===1&&cols===1) return scalarPlan(source,address);
  const range=rows===1&&cols===1?address:address+":"+column(right)+bottom;
  const formulas=Array.from({length:rows},(_,r)=>Array.from({length:cols},(_,c)=>element(r,c)));
  return {formula:source,range,formulas};
}


// Shape parameters must be known before we check the entire write range.
// Only the source and optional padding references remain live in the sheet.
type ArrayEntry=typeof arrayFunctions[number]|typeof lambdaFunctions[0];
type CellKinds=readonly (readonly string[])[];
function arrayInput(token:string) {
  const ref=token.toUpperCase();
  const rect=matrixRange(ref);
  if (rect.rows*rect.cols>1024) throw Error("입력 범위는 1,024셀까지 지원합니다.");
  return {...rect,ref};
}

function integerArg(token:string) {
  if (!/^[+-]?\d{1,15}$/.test(token))
    throw Error("크기와 번호는 정수로 입력하세요.");
  return Number(token);
}

function arrayPadding(token:string|undefined,inputs:ReturnType<typeof arrayInput>[]) {
  if (token===undefined) return "NA()";
  if (/^"(?:[^"\p{Cc}\p{Cs}\uFFFE\uFFFF]|""){0,255}"$/u.test(token)) return token;
  if (/^(TRUE|FALSE)$/i.test(token)) return token.toUpperCase();
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(token)&&token.replace(/\D/g,"").length<=15) return token;
  const ref=token.toUpperCase();
  point(ref);
  inputs.push(arrayInput(ref));
  return ref;
}

export function arrayReadRange(entry:Entry,raw:string) {
  if (entry.arity!=="flatten") return null;
  try {
    const [ref,ignore]=splitArguments(raw);
    return /^\+?0*[123]$/.test(ignore)?arrayInput(ref).ref.replaceAll("$",""):null;
  } catch {return null;}
}

export async function readArrayKinds(api:Api,dest:Destination,a1:string) {
  const input=arrayInput(a1);
  const read=await api.readCells({ranges:[{...dest.target,range:{kind:"a1",a1}}]});
  if (!read.ok||read.version!==dest.version) throw Error("통합 문서가 변경되었습니다. 셀을 다시 선택하세요.");
  const cells=read.ranges[0].cells;
  if (cells.length!==input.rows||cells.some(row=>row.length!==input.cols))
    throw Error("입력 범위 전체를 확인할 수 없습니다.");
  return cells.map(row=>row.map(cell=>cell.value.kind));
}

// AGGREGATE selects the nth retained position, not the nth value. Division
// masks excluded positions without suppressing errors that must be retained.
function filteredIndex(ref:string,rows:number,cols:number,ignore:number,byCol:boolean,n:number) {
  const order=byCol?"TRANSPOSE(SEQUENCE("+cols+","+rows+"))":"SEQUENCE("+rows+","+cols+")";
  const mask=(ignore&1?"/(1-ISBLANK(_src))":"")+(ignore&2?"/(1-ISERROR(_src))":"");
  const stride=byCol?rows:cols;
  const major="INT((_pos-1)/"+stride+")+1",minor="MOD(_pos-1,"+stride+")+1";
  return "LET(_src,"+ref+",_pos,IFERROR(AGGREGATE(15,6,"+order+mask+","+n+"),0),"+
    "IF(_pos=0,NA(),INDEX(_src,"+(byCol?minor+","+major:major+","+minor)+")))";
}

function arrayPlan(entry:ArrayEntry,args:string[],address:string,kinds?:CellKinds) {
  const {arity,name}=entry;
  const min=arity==="flatten"||arity==="stack"?1:2;
  const max=arity==="chooseAxis"?33:arity==="stack"?32:arity==="expand"?4:3;
  if (args.length<min||args.length>max||args.some((s,i)=>!s&&
      !(i===1&&args[2]&&(arity==="slice"||arity==="expand"||arity==="flatten"))&&
      !(i===2&&args[3]&&arity==="expand"))) throw Error(argumentHelp[arity]+"를 확인하세요.");
  const first=arrayInput(args[0]);
  const inputs=[first];
  args[0]=first.ref;
  const {rows:h,cols:w}=first;
  let rows=h,cols=w;
  const at=(r:number,c:number,ref=first.ref)=>"INDEX("+ref+","+(r+1)+","+(c+1)+")";
  let value=(r:number,c:number)=>at(r,c);
  if (arity==="slice") {
    function axis(size:number,token?:string) {
      if (!token) return {count:size,offset:0};
      const n=integerArg(token),magnitude=Math.min(size,Math.abs(n));
      const count=name==="TAKE"?magnitude:size-magnitude;
      if (!count) throw Error("결과 배열이 비어 있습니다. #CALC!이 발생하는 크기입니다.");
      return {count,offset:name==="TAKE"?(n<0?size-count:0):(n>0?magnitude:0)};
    }
    if (name==="DROP"&&args.slice(1).every(s=>s===""||/^[+-]?0+$/.test(s)))
      throw Error("제외할 행 또는 열 수를 입력하세요. #CALC!이 발생하는 크기입니다.");
    const vertical=axis(h,args[1]),horizontal=axis(w,args[2]);
    rows=vertical.count;cols=horizontal.count;
    value=(r,c)=>at(vertical.offset+r,horizontal.offset+c);
  } else if (arity==="chooseAxis") {
    const vertical=name==="CHOOSEROWS",size=vertical?h:w;
    const indices=args.slice(1).map(token=>{
      const n=integerArg(token);
      if (n===0||Math.abs(n)>size) throw Error("범위 안의 0이 아닌 번호를 입력하세요. 범위 밖은 #VALUE!입니다.");
      return n>0?n-1:size+n;
    });
    if (vertical) rows=indices.length;
    else cols=indices.length;
    value=(r,c)=>vertical?at(indices[r],c):at(r,indices[c]);
  } else if (arity==="flatten") {
    if (args[1]==="") args[1]="0";
    if (args[2]) args[2]=args[2].toUpperCase();
    const ignore=integerArg(args[1]??"0"),byCol=flag(args[2]);
    if (ignore<0||ignore>3) throw Error("제외 옵션은 0~3입니다.");
    let count=h*w;
    if (ignore) {
      if (!kinds||kinds.length!==h||kinds.some(row=>row.length!==w)) throw Error("빈 셀과 오류를 확인하고 있습니다.");
      count=kinds.flat().filter(k=>!((ignore&1)&&k==="empty"||(ignore&2)&&k==="error")).length;
      if (!count) throw Error("제외 후 값이 없습니다. #CALC!이 발생하는 범위입니다.");
    }
    rows=name==="TOROW"?1:count;cols=name==="TOROW"?count:1;
    value=(r,c)=>{
      const i=r+c;
      if (ignore) return filteredIndex(first.ref,h,w,ignore,byCol,i+1);
      return byCol?at(i%h,Math.floor(i/h)):at(Math.floor(i/w),i%w);
    };
  } else if (arity==="stack") {
    const horizontal=name==="HSTACK";
    for (let i=1;i<args.length;i++) {
      const next=arrayInput(args[i]);
      args[i]=next.ref;inputs.push(next);
      if (horizontal) {cols+=next.cols;rows=Math.max(rows,next.rows);}
      else {rows+=next.rows;cols=Math.max(cols,next.cols);}
    }
    value=(r,c)=>{
      for (const part of inputs) {
        if (horizontal?c<part.cols:r<part.rows) return r<part.rows&&c<part.cols?at(r,c,part.ref):"NA()";
        if (horizontal) c-=part.cols;
        else r-=part.rows;
      }
      return "NA()";
    };
  } else {
    const padIndex=arity==="wrap"?2:3;
    const pad=arrayPadding(args[padIndex],inputs);
    if (args[padIndex]) args[padIndex]=pad;
    if (arity==="wrap") {
      if (h!==1&&w!==1) throw Error("한 행 또는 한 열을 선택하세요. 여러 행과 열은 #VALUE!입니다.");
      const length=Math.min(integerArg(args[1]),h*w);
      if (length<1) throw Error("줄 길이는 1 이상이어야 합니다. 0 이하는 #NUM!입니다.");
      const lines=Math.ceil(h*w/length);
      rows=name==="WRAPROWS"?lines:length;cols=name==="WRAPROWS"?length:lines;
      value=(r,c)=>{
        const i=name==="WRAPROWS"?r*cols+c:c*rows+r;
        return i>=h*w?pad:h===1?at(0,i):at(i,0);
      };
    } else {
      rows=args[1]?integerArg(args[1]):h;
      cols=args[2]?integerArg(args[2]):w;
      if (rows<h||cols<w) throw Error("원본보다 작게 확장하면 #VALUE!이 발생합니다.");
      value=(r,c)=>r<h&&c<w?at(r,c):pad;
    }
  }
  const source=name+"("+args.join(",")+")";
  return gridPlan(source,address,rows,cols,inputs,(r,c)=>
    "IFERROR(INDEX("+source+","+(r+1)+","+(c+1)+"),"+value(r,c)+")");
}

// Parse a small scalar language. Only declared parameters, decimal numbers
// and these scalar functions can reach the callback. Cell references belong
// in the outer arguments so gridPlan can check all inputs before writing.
function lambdaName(raw:string) {
  const name=raw.trim().toLowerCase();
  if (!/^[a-z]{1,24}$/.test(name)||/^(r|c|true|false)$/.test(name))
    throw Error("이름은 R과 C를 제외한 영문 이름으로 입력하세요.");
  return name;
}

function lambdaBody(raw:string,names:string[]) {
  const tokens=raw.match(/\d+(?:\.\d+)?|[a-zA-Z]+|<>|<=|>=|\S/g)??[];
  if (tokens.length>64) throw Error("람다 계산식을 줄이세요.");
  const functions=new Map([["ABS",1],["INT",1],["ROUND",2],["MOD",2],["IF",3],["MIN",2],["MAX",2]]);
  let pos=0;
  const invalid=()=>Error("매개변수, 연산자와 함수의 인수 개수를 확인하세요.");
  function take(token:string) {
    if (tokens[pos++]!==token) throw invalid();
  }
  function expression(depth:number) {
    if (depth>8) throw invalid();
    for (;;) {
      if (tokens[pos]==="-"||tokens[pos]==="+") pos++;
      const start=pos,token=tokens[pos++];
      if (!token) throw invalid();
      if (token==="(") {
        expression(depth+1);
        take(")");
      } else if (tokens[pos]==="(") {
        const fn=token.toUpperCase(),count=functions.get(fn);
        if (!count) throw invalid();
        tokens[start]=fn;
        take("(");
        for (let i=0;i<count;i++) {
          if (i) take(",");
          expression(depth+1);
        }
        take(")");
      } else if (names.includes(token.toLowerCase())) tokens[start]=token.toLowerCase();
      else if (!/^\d+(?:\.\d+)?$/.test(token)||token.replace(".","").length>15) throw invalid();
      if (!/^(?:[+*/^=<>-]|<>|<=|>=)$/.test(tokens[pos])) return;
      pos++;
    }
  }
  expression(0);
  if (pos!==tokens.length) throw invalid();
  return tokens.join("");
}

type LambdaEntry=Exclude<typeof lambdaFunctions[number],{arity:"stack"}>;
function lambdaPlan(entry:LambdaEntry,raw:string,address:string) {
  const {arity,name}=entry;
  const inputs:ReturnType<typeof arrayInput>[]=[];
  const invalid=()=>Error(argumentHelp[arity]+" 순서로 입력하세요.");
  const scalar=(token:string)=>arrayPadding(token,inputs);
  const plan=(source:string,rows:number,cols:number,fallback?:(r:number,c:number)=>string)=>
    gridPlan(source,address,rows,cols,inputs,(r,c)=>{
      const original=rows===1&&cols===1?source:"INDEX("+source+","+(r+1)+","+(c+1)+")";
      const saved=fallback?"IFERROR("+original+","+fallback(r,c)+")":original;
      if (saved.length>8191) throw Error("수식이 너무 깁니다. 범위나 계산식을 줄이세요.");
      return saved;
    });
  if (arity==="omitted"||arity==="recursion"||arity==="shadow") {
    const parts=splitArguments(raw,arity==="shadow");
    if (arity==="omitted") {
      if (parts.length>2||!parts[0]) throw invalid();
      const second=parts[1]?scalar(parts[1]):"";
      const source="LET(fn,LAMBDA(x,y,ISOMITTED(y)),fn("+scalar(parts[0])+","+second+"))";
      return plan(source,1,1,()=>second?"FALSE":"TRUE");
    }
    if (arity==="recursion") {
      if (parts.length!==2||!["*","+"].includes(parts[1])) throw invalid();
      const n=parts[0].toUpperCase(),product=parts[1]==="*";
      if (/^\d+$/.test(n)) {
        if (integerArg(n)>32) throw Error("재귀 입력은 0~32 정수입니다.");
      } else {point(n);inputs.push(arrayInput(n));}
      const body="IF(n=0,"+(product?"1":"0")+",n"+parts[1]+"self(self,n-1))";
      // Guard the argument, not the lambda definition. With a conditional
      // definition the engine can retain #N/A after an invalid cell is fixed.
      const valid="IFERROR(AND(ISNUMBER("+n+"),"+n+">=0,"+n+"<=32,INT("+n+")="+n+"),FALSE)";
      const bounded="IF("+valid+","+n+",NA())";
      const source="LET(fn,LAMBDA(self,n,"+body+"),fn(fn,"+bounded+"))";
      return plan(source,1,1,()=>"IF("+valid+","+(product?"FACT("+n+")":n+"*("+n+"+1)/2")+",NA())");
    }
    if (parts.length!==4) throw invalid();
    const x=lambdaName(parts[0]),outer=scalar(parts[1]);
    const inner=lambdaBody(parts[2],[x]),body=lambdaBody(parts[3],[x]);
    return plan("LET("+x+","+outer+",LET("+x+","+inner+","+body+")+"+x+")",1,1);
  }

  const match=/^([^()]+),\s*LAMBDA\s*\((.*)\)$/i.exec(raw.trim());
  if (!match) throw invalid();
  const args=splitArguments(match[1]),params=match[2].split(",");
  const count=arity==="map"?args.length:arity==="axis"?1:2;
  if (args.length>8||params.length<=count) throw invalid();
  const names=params.splice(0,count).map(lambdaName);
  if (new Set(names).size!==count) throw Error("람다 매개변수 이름은 서로 달라야 합니다.");
  const expression=params.join(",").trim();
  let body:string;
  if (arity==="axis") {
    const agg=/^(SUM|MAX|MIN|AVERAGE|COUNT|COUNTA|PRODUCT|SUMSQ)\s*\(\s*([a-z]+)\s*\)$/i.exec(expression);
    if (!agg||agg[2].toLowerCase()!==names[0]) throw invalid();
    body=agg[1].toUpperCase()+"("+names[0]+")";
  } else body=lambdaBody(expression,names);
  const source=()=>name+"("+args.join(",")+",LAMBDA("+names.join(",")+","+body+"))";
  const bind=(...values:string[])=>"LET("+names.map((key,i)=>key+","+values[i]).join(",")+","+body+")";
  if (arity==="make") {
    if (args.length!==2) throw invalid();
    const [rows,cols]=args.map(integerArg);
    if (rows<1||cols<1) throw Error("행과 열은 1 이상이어야 합니다.");
    return plan(source(),rows,cols,(r,c)=>bind(String(r+1),String(c+1)));
  }
  if ((arity==="fold"&&args.length!==2)||(arity==="axis"&&args.length!==1)) throw invalid();
  const ranges=args.slice(arity==="fold"?1:0).map(arrayInput);
  inputs.push(...ranges);
  ranges.forEach((range,i)=>{args[arity==="fold"?i+1:i]=range.ref;});
  const first=ranges[0],{rows,cols}=first;
  const at=(ref:string,r:number,c:number)=>"INDEX("+ref+","+(r+1)+","+(c+1)+")";
  if (arity==="map") {
    if (ranges.some(a=>a.rows!==rows||a.cols!==cols)) throw Error("MAP 입력 범위의 크기가 같아야 합니다.");
    return plan(source(),rows,cols,(r,c)=>bind(...ranges.map(a=>at(a.ref,r,c))));
  }
  if (arity==="axis") {
    const vertical=name==="BYROW";
    return plan(source(),vertical?rows:1,vertical?1:cols,(r,c)=>
      body.slice(0,body.indexOf("(")+1)+(vertical?first.row(r):first.col(c))+")");
  }
  args[0]=scalar(args[0]);
  if (rows*cols>64) throw Error("누적 계산은 64셀까지 지원합니다.");
  // Bind each intermediate result once. This avoids exponential expansion
  // when the callback uses the accumulator more than once.
  const steps:string[]=[];
  for (let i=0;i<rows*cols;i++) {
    const value=at(first.ref,Math.floor(i/cols),i%cols);
    steps.push("_step"+(i+1)+","+bind(i?"_step"+i:args[0],value));
  }
  const reduce=name==="REDUCE";
  return plan(source(),reduce?1:rows,reduce?1:cols,(r,c)=>{
    const end=reduce?steps.length:r*cols+c+1;
    return "LET("+steps.slice(0,end).join(",")+",_step"+end+")";
  });
}

// MODE.MULT needs the current frequency distribution to reserve exactly
// the output cells. Keep the formula itself live and let the engine order ties.
function modeInputs(raw:string) {
  const args=splitArguments(raw);
  if (!args.length||args.length>255) throw Error("숫자와 범위는 최대 255개까지 입력하세요.");
  const refs:ReturnType<typeof arrayInput>[]=[],numbers:number[]=[];
  let size=0;
  const tokens=args.map(s=>{
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)$/.test(s)) {
      if (s.replace(/\D/g,"").length>15) throw Error("숫자는 15자리까지 입력하세요.");
      numbers.push(Number(s));
      return s;
    }
    const input=arrayInput(s);
    size+=input.rows*input.cols;
    refs.push(input);
    return input.ref;
  });
  if (size+numbers.length>1024) throw Error("최빈값 입력은 합계 1,024개까지 지원합니다.");
  return {refs,numbers,source:"MODE.MULT("+tokens.join(",")+")"};
}

function modeCount(numbers:number[]) {
  const counts=new Map<number,number>();
  for (const n of numbers) counts.set(n,(counts.get(n)??0)+1);
  const max=Math.max(0,...counts.values());
  // A dataset without repetitions produces one #N/A cell.
  return max<2?1:[...counts.values()].filter(n=>n===max).length;
}

export async function readModeCount(api:Api,dest:Destination,raw:string) {
  const {refs,numbers}=modeInputs(raw);
  if (refs.length) {
    const ranges=refs.map(input=>({...dest.target,range:{kind:"a1" as const,a1:input.ref.replaceAll("$","")}}));
    const read=await api.readCells({ranges});
    if (!read.ok||read.version!==dest.version) throw Error("통합 문서가 변경되었습니다. 셀을 다시 선택하세요.");
    for (const [i,input] of refs.entries()) {
      const grid=read.ranges[i]?.cells;
      if (!grid||grid.length!==input.rows||grid.some(row=>row.length!==input.cols))
        throw Error("입력 범위 전체를 확인할 수 없습니다.");
      for (const row of grid) for (const {value} of row) {
        if (value.kind==="error") return 1;
        if (value.kind==="number") numbers.push(value.value);
      }
    }
  }
  return modeCount(numbers);
}

function modePlan(raw:string,address:string,count?:number) {
  const {refs,numbers,source}=modeInputs(raw);
  const rows=refs.length?count:modeCount(numbers);
  if (!rows||rows<1||!Number.isInteger(rows)) throw Error("최빈값 개수를 확인하고 있습니다.");
  return gridPlan(source,address,rows,1,refs,r=>"INDEX("+source+","+(r+1)+",1)");
}

function scalarPlan(formula:string,address:string) {
  return {formula,range:address,formulas:[[formula]]};
}

export function mathFormula(entry:Entry,raw:string,address:string) {
  return mathPlan(entry,raw,address).formula;
}

// Restrict the gallery to local references and scalar literals. The native formula
// bar remains available for expressions, named ranges and cross-sheet references.
export function mathPlan(entry:Entry,raw:string,address:string,phonetics?:Phonetics,sourceText?:string,context?:ReferenceContext,preview?:CellKinds|number) {
  const dest=point(address);
  const arity=entry.arity;
  if (!functions.includes(entry)||raw.length>8190) throw Error("함수와 입력 길이를 확인하세요.");
  if (arity==="cellInfo"||arity==="environment"||arity==="errorType"||arity==="formulaCheck"||
      arity==="refCheck"||arity==="parity"||arity==="typeCheck") {
    const formula=informationFormula(entry,raw.trim(),address,context);
    if (formula.length>8191) throw Error("수식이 너무 깁니다.");
    return scalarPlan(formula,address);
  }
  if (["areas","position","extent","sheet","sheets","formulaText"].includes(arity)) {
    const formula=referenceFormula(entry.name,raw.trim(),address,context);
    if (formula.length>8191) throw Error("수식이 너무 깁니다.");
    return scalarPlan(formula,address);
  }
  if (arity==="map"||arity==="fold"||arity==="axis"||arity==="make"||arity==="omitted"||arity==="recursion"||arity==="shadow")
    return lambdaPlan(entry,raw,address);
  if (arity==="modes") return modePlan(raw,address,typeof preview==="number"?preview:undefined);
  const parts=splitArguments(raw);
  if (arity==="slice"||arity==="chooseAxis"||arity==="flatten"||arity==="wrap"||arity==="expand"||arity==="stack")
    return arrayPlan(entry,parts,address,typeof preview==="number"?undefined:preview);
  if (arity==="none") {
    if (raw.trim()) throw Error("RAND에는 인수가 없습니다.");
    return scalarPlan("RAND()",address);
  }
  const businessDays=arity==="workday"||arity==="networkDays";
  const [min,max]=arity==="many"?[1,255]:
    arity==="percentRank"||arity==="rankAvg"?[2,3]:arity==="standardize"?[3,3]:arity==="address"?[2,5]:arity==="hyperlink"?[1,2]:
    businessDays?[2,4]:arity==="days360"||arity==="yearBasis"?[2,3]:arity==="week"?[1,2]:
    arity==="dateText"||arity==="timeText"||arity==="isoWeek"?[1,1]:
    arity==="byteSide"?[1,2]:arity==="byteMid"?[3,3]:arity==="byteReplace"?[4,4]:
    arity==="regexTest"?[2,3]:arity==="regexExtract"?[2,4]:arity==="regexReplace"?[3,5]:arity==="language"?[1,1]:
    arity==="side"||arity==="split"?[2,6]:arity==="findBytes"?[2,3]:
    arity==="arrayText"||arity==="valueText"?[1,2]:
    arity==="numberText"||arity==="fixed"?[1,3]:
    arity==="optional"||arity==="roman"||arity==="currency"?[1,2]:arity==="base"?[2,3]:
    ["one","positive","unit","radians","square","dimension","text","value","reference"].includes(arity)?[1,1]:[2,2];
  if (parts.some((s,i)=>!s&&!(arity==="address"&&i>=2&&i<parts.length-1||businessDays&&i===2&&parts.length===4||arity==="side"&&i>=2||arity==="split"&&i>=1||arity==="regexExtract"&&i>=2||arity==="regexReplace"&&i>=3))||parts.length<min||parts.length>max)
    throw Error(argumentHelp[arity]+"를 확인하세요.");
  if (arity==="square"||arity==="product"||arity==="dimension")
    return matrixPlan(entry.name,parts.map(s=>s.toUpperCase()),address);
  const dataIndex=arity==="rankAvg"?1:["percentile","percentRank","quartile","trimMean"].includes(arity)?0:-1;
  const args=parts.map((part,i)=>{
    if (!part) return businessDays?"1":"";
    if (i===dataIndex&&!/^\$?[a-z]/i.test(part))
      throw Error((i+1)+"번째 인수는 셀 또는 범위로 입력하세요.");
    if (arity==="reference"&&!/^\$?[a-z]/i.test(part)) throw Error("PHONETIC에는 셀이나 범위를 입력하세요.");
    if (/^"(?:[^"\p{Cc}\p{Cs}\uFFFE\uFFFF]|""){0,255}"$/u.test(part)) return part;
    const token=part.toUpperCase();
    if (arity!=="reference"&&i!==dataIndex&&/^(TRUE|FALSE)$/.test(token)) return token;
    const numeric=(arity==="trimMean"||arity==="percentile")&&i===1&&token.endsWith("%")?token.slice(0,-1):token;
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?$/.test(numeric)) {
      if (!Number.isFinite(Number(numeric))||numeric.split("E")[0].replace(/\D/g,"").replace(/^0+/,"").length>15)
        throw Error("숫자는 Excel의 정밀도 범위 안에서 유효 숫자 15자리까지 입력하세요.");
      return token;
    }
    const refs=token.split(":");
    if (refs.length>2||(refs.length===2&&arity!=="many"&&arity!=="pair"&&arity!=="reference"&&!(arity==="arrayText"&&i===0)&&i!==dataIndex&&!(businessDays&&i===3)))
      throw Error("이 함수에는 범위 대신 개별 셀을 입력하세요.");
    const a=point(refs[0]),b=point(refs[1]??refs[0]);
    if (businessDays&&i===3&&(Math.abs(a.row-b.row)+1)*(Math.abs(a.col-b.col)+1)>4096)
      throw Error("휴일 범위는 4096셀까지 지원합니다.");
    if (dest.row>=Math.min(a.row,b.row)&&dest.row<=Math.max(a.row,b.row)&&
        dest.col>=Math.min(a.col,b.col)&&dest.col<=Math.max(a.col,b.col))
      throw Error("결과 셀이 인수에 포함되어 순환 참조가 발생합니다.");
    return token;
  });
  if (arity==="hyperlink") checkLink(args[0],context);
  if (arity==="language"||arity==="regexTest"||arity==="regexReplace"||arity==="regexExtract")
    return patternPlan(entry.name,args,address,sourceText);
  if (arity==="split") return splitPlan(args,address,sourceText);
  const formula=entry.name==="PHONETIC"&&phonetics?.size
    ?phoneticFormula(args[0],phonetics):compatibleFormula(entry.name,args);
  if (formula.length>8191) throw Error("수식이 너무 깁니다.");
  return scalarPlan(formula,address);
}

export type Phonetics=ReadonlyMap<string,{joined:string;reading:string}>;

function phoneticFormula(ref:string,cells:Phonetics) {
  const rect=matrixRange(ref);
  const parts:string[]=[];
  let annotated=false;
  const quote=(s:string)=>{
    if (s.length>255||/\p{Cc}/u.test(s)) throw Error("발음 정보가 수식 문자열 범위를 벗어납니다.");
    return '"'+s.replaceAll('"','""')+'"';
  };
  if (rect.rows*rect.cols>128) throw Error("발음 정보가 있는 시트에서는 128셀 이하의 범위를 선택하세요.");
  for (let r=0;r<rect.rows;r++) for (let c=0;c<rect.cols;c++) {
    const addr=column(rect.a.col+c)+(rect.a.row+r);
    const item=cells.get(addr);
    const token=ref.includes(":")?rect.cell(r,c):ref;
    const direct=`PHONETIC(${token})`;
    if (!item) parts.push(direct);
    else {
      annotated=true;
      // Check the flattened value before using the reading. Excel sees the base text
      // and uses its native branch, as does the engine after a change to the cell.
      parts.push(`IF(EXACT(${token},${quote(item.joined)}),${quote(item.reading)},${direct})`);
    }
  }
  return annotated?parts.join("&"):`PHONETIC(${ref})`;
}

// Excel doubles a quote inside a string. A separator can itself be a comma.
function splitArguments(raw:string,nested=false) {
  const parts:string[]=[];
  let start=0,quoted=false,depth=0;
  for (let i=0;i<raw.length;i++) {
    if (raw[i]==='"') {
      if (quoted&&raw[i+1]==='"') i++;
      else quoted=!quoted;
    } else if (nested&&!quoted&&raw[i]==="(") depth++;
    else if (nested&&!quoted&&raw[i]===")") depth--;
    else if (!quoted&&!depth&&raw[i]===",") {
      parts.push(raw.slice(start,i).trim());
      start=i+1;
    }
  }
  if (depth) throw Error("괄호를 확인하세요.");
  if (quoted) throw Error("문자열의 큰따옴표를 닫으세요.");
  parts.push(raw.slice(start).trim());
  return parts;
}

// Browsers expose the Korean Windows decoder but no corresponding TextEncoder.
// Build a reverse lookup only for non-ASCII CODE literals, one lead byte at a time.
let koreanCodes:Map<string,number>|undefined;
function koreanCode(ch:string) {
  const cp=ch.codePointAt(0)!;
  if (cp<=128||cp===255) return cp;
  if (!koreanCodes) {
    const decoder=new TextDecoder("euc-kr");
    koreanCodes=new Map([["€",0xa2e6],["®",0xa2e7]]);
    const bytes=new Uint8Array(190*3);
    for (let high=0x81;high<=0xfe;high++) {
      for (let i=0;i<190;i++) {
        bytes[i*3]=high;
        bytes[i*3+1]=0x41+i;
      }
      decoder.decode(bytes).split("\0").forEach((s,i)=>{
        if (s.length===1&&s!=="\ufffd"&&!koreanCodes!.has(s))
          koreanCodes!.set(s,high*256+0x41+i);
      });
    }
  }
  return koreanCodes.get(ch)??63;
}

function koreanChar(code:number) {
  if (code===128) return 128;
  if (code>=129&&code<=254) return 32;
  if (code===0xffff) return 0xf8f7;
  if (code===0xa2e6) return 0x20ac;
  if (code===0xa2e7) return 0xae;
  if (code<0x8100||code>0xfeff) return;
  const text=new TextDecoder("euc-kr").decode(Uint8Array.of(code>>8,code&255));
  return text.length===1&&text!=="\ufffd"?text.charCodeAt(0):63;
}

function numberValueFormula(args:string[]) {
  const [text,decimal='"."']=args;
  const group=args[2]??(decimal==='","'?'"."':decimal.startsWith('"')?'","':`IF(${decimal}=",",".",",")`);
  const number=`NUMBERVALUE(${text},${decimal},${group})`;
  const misplaced=`IFERROR(FIND(${group},${text},FIND(${decimal},${text})+1),0)>0`;
  return `IF(OR(${decimal}=${group},${misplaced}),VALUE("invalid"),IF(LEN(${text})=0,0,${number}))`;
}

// Keep references live when working around differences measured in BetterOffice 0.6.1.
// Do not rewrite pre-existing formulas or expressions entered in the formula bar.
function compatibleFormula(name:Entry["name"],args:string[]) {
  const direct=name+"("+args.join(",")+")";
  const [n,k]=args;
  const x=Number(n),y=Number(k);
  // Use Korean Windows examples as the reference profile. Retain the native
  // branch in Excel and never replace a live cell reference with a literal.
  // Excel coerces scalar arguments before inspecting the reference. A
  // singleton has rank 1 in both variants, while no numbers means #N/A.
  if (name==="PERCENTRANK.INC"||name==="PERCENTRANK.EXC") {
    const value=k+"+0",digits=(args[2]??"3")+"+0";
    const out="OR(COUNT("+n+")=0,"+value+"<MIN("+n+"),"+value+">MAX("+n+"))";
    const rank="IF("+out+",NA(),IF(COUNT("+n+")=1,1,"+direct+"))";
    return "IF(ISERROR("+value+"),"+value+",IF(ISERROR("+digits+"),"+digits+","+rank+"))";
  }
  if (name==="QUARTILE.INC") return "IF("+k+"+0<0,#NUM!,"+direct+")";
  // RANK.AVG in the pinned engine skips errors in the input range.
  if (name==="RANK.AVG")
    return "IF(ISERROR("+n+"+0),"+n+"+0,IF(ISERROR(MIN("+k+")),MIN("+k+"),"+direct+"))";
  // With reference-only inputs Excel returns #N/A for no numbers. The
  // engine returns #NUM! for that case as well as for nonpositive numbers.
  // SUM propagates input errors so the guard does not mask them.
  if (name==="HARMEAN"&&args.every(arg=>/^\$?[A-Z]/.test(arg)&&arg!=="TRUE"&&arg!=="FALSE")) {
    const refs=args.join(",");
    return "IF(IFERROR(AND(COUNT("+refs+")=0,SUM("+refs+")=0),FALSE),NA(),"+direct+")";
  }
  if (name==="ADDRESS") return addressFormula(args);
  if (calendarFunctions.some(e=>e.name===name)) return calendarFormula(name,args);
  if (name==="TEXTBEFORE"||name==="TEXTAFTER") return sideFormula(name==="TEXTBEFORE",args,direct);
  if (["LEFTB","RIGHTB","MIDB","LENB","REPLACEB","SEARCHB"].includes(name)) return koreanBytes(name,args,direct);
  if (name==="FINDB") return byteFormula(args,direct);
  if (name==="JIS") return "DBCS("+n+")";
  if (n.startsWith('"')) {
    const s=literal(n);
    if (name==="UPPER"&&s.includes("ß")) return 'IF(LENB("가")=2,'+direct+','+quoted(s.split("ß").map(t=>t.toUpperCase()).join("ß"))+')';
    if (name==="LOWER"&&/[ẞİ]/.test(s)) return 'IF(LENB("가")=2,'+direct+','+quoted(s.replaceAll("İ","i").split("ẞ").map(t=>t.toLowerCase()).join("ẞ"))+')';
    if ((name==="ASC"&&/[ァ-ヿ]/.test(s))||(name==="DBCS"&&/[｡-ﾟ]/.test(s))) {
      const mapped=name==="ASC"?s.replace(/[！-～]/g,ch=>String.fromCharCode(ch.charCodeAt(0)-65248)).replaceAll("　"," "):
        s.replace(/[!-~]/g,ch=>String.fromCharCode(ch.charCodeAt(0)+65248)).replaceAll(" ","　");
      return 'IF(LENB("가")=2,'+direct+','+quoted(mapped)+')';
    }
  }
  if (name==="CODE"&&n.startsWith('"')) {
    const ch=Array.from(n.slice(1,-1).replaceAll('""','"'))[0];
    if (ch&&ch.codePointAt(0)!>=128)
      return `IF(CODE("가")=45217,${direct},${koreanCode(ch)})`;
  }
  if (name==="CHAR") {
    if (Number.isFinite(x)) {
      const cp=koreanChar(Math.trunc(x));
      if (cp!==undefined) return `IF(CODE("가")=45217,${direct},UNICHAR(${cp}))`;
    } else if (!n.startsWith('"')) {
      return `IF(INT(${n})=128,UNICHAR(128),IF(AND(INT(${n})>=129,INT(${n})<=254)," ",${direct}))`;
    }
  }
  if (name==="UNICHAR"&&!(x>=0&&x<64976)) {
    const i=`INT(${n})`;
    return `IF(AND(${i}>=0,${i}<=1114111,OR(AND(${i}>=64976,${i}<=65007),MOD(${i},65536)>=65534)),NA(),${direct})`;
  }
  if (name==="NUMBERVALUE") return numberValueFormula(args);
  if (name==="DOLLAR")
    return `IF(LEFT(DOLLAR(0,0),1)="₩",${direct},IF(${n}+0<0,"-₩","₩")&FIXED(ABS(${n}),${k??"0"}))`;
  // Keep the original call for ordinary literals. References must follow later edits.
  // Excel overflows exp(|x|) for SINH/COSH and x² for ASINH/ACOSH.
  const magnitude=Math.abs(x);
  if ((name==="SINH"||name==="COSH")&&!(magnitude<=709.782712893384))
    return `IF(ABS(${n})>709.782712893384,SQRT(-1),${direct})`;
  if ((name==="SECH"||name==="CSCH")&&!(magnitude<2**27))
    return `IF(ABS(${n})>=134217728,0,${direct})`;
  // Reproduce Excel's logarithmic forms near zero and one, where cancellation
  // changes the last digits. The normal branch still uses the native function.
  if (name==="ASINH"&&!(magnitude>=0.001&&magnitude<=1e154))
    return `IF(OR(ABS(${n})<0.001,ABS(${n})>1E+154),SIGN(${n})*LN(ABS(${n})+SQRT(${n}*${n}+1)),${direct})`;
  if (name==="ACOSH"&&!(x<1||(x>=1.001&&x<=1e154)))
    return `IF(AND(${n}+0>=1,OR(${n}+0<1.001,${n}+0>1E+154)),LN(${n}+SQRT(${n}*${n}-1)),${direct})`;
  // Use odd symmetry to avoid loss of precision near -1.
  if (name==="ATANH"&&!(x>=0))
    return `IF(${n}+0<0,-ATANH(ABS(${n})),${direct})`;
  // Excel 16.0.20729 returns ±1 where the engine rejects |x| >= 2^27.
  // At this magnitude coth(x) rounds to sign(x) in double precision.
  if (name==="COTH"&&!(Math.abs(x)<2**27))
    return `IF(ABS(${n})>=134217728,SIGN(${n}),${direct})`;
  if (name==="FLOOR") {
    if (Number.isInteger(x)&&Number.isInteger(y)&&y!==0) return direct;
    if (y>0) return `FLOOR.PRECISE(${n},${k})`;
    return `IF(${k}+0=0,IF(${n}+0=0,0,1/0),IF(${k}+0>0,FLOOR.PRECISE(${n},${k}),IF(${n}+0<0,CEILING.PRECISE(${n},${k}),${direct})))`;
  }
  if (name==="FACTDOUBLE"&&!(x>=0))
    return `IF(AND(${n}+0>=-1,${n}+0<0),1,${direct})`;
  if (name==="COMBINA"&&!(x>=y||x<1)) {
    const a=`TRUNC(${n})`,b=`TRUNC(${k})`;
    return `IF(AND(${a}>0,${b}>${a}),COMBIN(${a}+${b}-1,${b}),${direct})`;
  }
  return direct;
}


const literal=(token:string)=>token.slice(1,-1).replaceAll('""','"');
const quoted=(value:string)=>'"'+value.replaceAll('"','""')+'"';

function flag(value:string) {
  if (!value||value==="FALSE"||value==="0") return false;
  if (value==="TRUE"||value==="1") return true;
  throw Error("모드에는 0 또는 1, FALSE 또는 TRUE를 입력하세요.");
}

// The reference Excel build supports LET but not TEXTBEFORE / TEXTAFTER.
// Keep references live, including a cell supplied as the missing-value argument.
function sideFormula(before:boolean,args:string[],direct:string) {
  const [text,sep,instance,mode,end,missing]=args;
  const fold=flag(mode);
  const edge=before?'IF(_n>0,_txt,"")':'IF(_n>0,"",_txt)';
  const absent=missing||"NA()";
  const fallback=flag(end)?'IF(ABS(_n)=_count+1,'+edge+','+absent+')':absent;
  const found=before?"LEFT(_txt,_pos-1)":"MID(_txt,_pos+LEN(_del),LEN(_txt))";
  const legacy='LET(_scan,'+(fold?"UPPER(_txt)":"_txt")+',_del,'+(fold?"UPPER(_sep)":"_sep")+
    ',_count,(LEN(_scan)-LEN(SUBSTITUTE(_scan,_del,"")))/LEN(_del),'+
    '_nth,IF(_n>0,_n,_count+1+_n),_pos,IFERROR(FIND(CHAR(1),SUBSTITUTE(_scan,_del,CHAR(1),_nth)),0),'+
    'IF(_pos>0,IFERROR('+direct+','+found+'),'+fallback+'))';
  return 'LET(_txt,'+text+'&"",_sep,'+sep+'&"",_n,TRUNC('+(instance||1)+'),'+
    'IF(_n=0,VALUE("invalid"),IF(_txt="","",IF(ABS(_n)>LEN(_txt),VALUE("invalid"),'+
    'IF(_sep="",'+(before?'IF(_n>0,"",_txt)':'IF(_n>0,_txt,"")')+','+legacy+')))))';
}

// Match spans in the normalized text, extract from the original. Mark the end of
// each delimiter with CHAR(2) to keep positions stable for multi-character splits.
function legacyToken(text:string,sep:string,index:number,ignore:boolean,fold:boolean) {
  if (!sep) return text;
  const scan=fold?"UPPER(_str)":"_str",del=fold?"UPPER(_sep)":"_sep";
  return 'LET(_str,'+text+',_sep,'+sep+',_mark,CHAR(1)&REPT(CHAR(2),LEN(_sep)-1),'+
    '_scan,SUBSTITUTE('+scan+','+del+',_mark),_p,SEQUENCE(LEN(_str)+1),'+
    '_starts,FILTER(_p,(MID(_mark&_scan,_p,1)=CHAR(1))'+
    (ignore?'*(_p<=LEN(_str))*(MID(_scan,_p,1)<>CHAR(1))':'')+'),'+
    '_begin,INDEX(_starts,'+index+'),MID(_str,_begin,FIND(CHAR(1),_scan&CHAR(1),_begin)-_begin))';
}

function splitPlan(args:string[],address:string,sourceText?:string) {
  const [input,col,row,ignoreArg,mode,padding]=args;
  const ignore=flag(ignoreArg),fold=flag(mode);
  const start=point(address);
  const constant=input.startsWith('"');
  if (!constant) point(input);
  const text=constant?literal(input):sourceText;
  if (text===undefined) throw Error("분리할 텍스트 셀을 확인하세요.");
  if (text.length>4096||/[\x01\x02]/.test(text)) throw Error("제어 문자 없이 4096자까지 분리할 수 있습니다.");
  if (!row&&!col) throw Error("열 또는 행 구분자가 필요합니다.");
  function delimiter(token:string) {
    if (!token) return;
    if (!token.startsWith('"')||token==='""') throw Error("구분자는 큰따옴표로 묶은 문자열을 입력하세요.");
    return new RegExp(literal(token).replace(/[.*+?^${}()|[\]\\]/g,"\\$&"),fold?"iu":"u");
  }
  const columns=delimiter(col),rows=delimiter(row);
  const pieces=(s:string,re?:RegExp)=>{
    const parts=re?s.split(re):[s];
    return ignore?parts.filter(Boolean):parts;
  };
  const grid=pieces(text,rows).map(s=>pieces(s,columns));
  const width=Math.max(0,...grid.map(r=>r.length));
  if (!width) throw Error("분리할 값이 없습니다. 빈값 무시 옵션을 확인하세요.");
  if (width>32||grid.length>32) throw Error("결과 범위는 32×32까지 지원합니다.");
  const right=start.col+width-1,bottom=start.row+grid.length-1;
  if (right>16384||bottom>1048576) throw Error("결과 범위가 시트를 벗어납니다.");
  for (const token of [input,padding]) {
    if (!token||!(/^\$?[A-Z]+\$?\d+$/.test(token))) continue;
    const p=point(token);
    if (p.col>=start.col&&p.col<=right&&p.row>=start.row&&p.row<=bottom)
      throw Error("결과 범위가 입력 셀과 겹쳐 순환 참조가 발생합니다.");
  }
  const range=grid.length*width===1?address:address+":"+column(right)+bottom;
  const formula="TEXTSPLIT("+args.join(",")+")";
  const pad=padding||"NA()";
  const formulas=grid.map((line,r)=>Array.from({length:width},(_,c)=>{
    const token=legacyToken(legacyToken(input,row,r+1,ignore,fold),col,c+1,ignore,fold);
    const fallback=constant?(line[c]===undefined?pad:quoted(line[c])):"IFERROR("+token+","+pad+")";
    return "IFERROR(INDEX("+formula+","+(r+1)+","+(c+1)+"),"+fallback+")";
  }));
  return {formula,range,formulas};
}

export function splitSource(raw:string) {
  try {
    const ref=splitArguments(raw)[0].toUpperCase();
    point(ref);
    return ref.replaceAll("$","");
  } catch {return null;}
}

export async function readSplitSource(api:Api,dest:Destination,a1:string) {
  const result=await api.readCells({ranges:[{...dest.target,range:{kind:"a1",a1}}]});
  if (!result.ok||result.version!==dest.version) throw Error("통합 문서가 변경되었습니다. 셀을 다시 선택하세요.");
  const value=result.ranges[0].cells[0][0].value;
  if (!("value" in value)||typeof value.value!=="string"||value.kind==="error") throw Error("텍스트가 있는 셀을 입력하세요.");
  return value.value;
}

// FINDB uses double-byte positions in Korean Excel. Count the prefix in the
// engine's single-byte mode, without copying referenced text into the formula.
function byteFormula(args:string[],direct:string) {
  const [needle,text,start]=args;
  if (text.startsWith('"')&&!/[^\x00-\x7f]/.test(text)) return direct;
  let result:string;
  if (text.startsWith('"')&&needle.startsWith('"')&&(!start||Number.isFinite(Number(start)))) {
    const chars=Array.from(literal(text));
    const offset=Math.trunc(Number(start??1));
    let bytes=1;
    result='VALUE("invalid")';
    for (let i=0;offset>0&&i<=chars.length;i++) {
      if (bytes>=offset&&chars.slice(i).join("").startsWith(literal(needle))) {result=String(bytes);break;}
      if (i<chars.length) bytes+=chars[i].codePointAt(0)!>127?2:1;
    }
  } else {
    const length='IF(LEN(_prefix)=0,0,SUMPRODUCT(IF(UNICODE(MID(_prefix,SEQUENCE(LEN(_prefix)),1))>127,2,1)))';
    // Map byte positions back to character positions. A second byte cannot
    // start a match, so the next character is the first eligible candidate.
    const offset=start?
      'LET(_map,TEXTJOIN("",TRUE,IF(UNICODE(MID('+text+',SEQUENCE(LEN('+text+')),1))>127,"a_","a")),'+
      'IF('+start+'>LEN(_map)+1,VALUE("invalid"),LEN(SUBSTITUTE(LEFT(_map,'+start+'-1),"_",""))+1))':"1";
    result='LET(_prefix,LEFT('+text+',FIND('+needle+','+text+','+offset+')-1),1+'+length+')';
  }
  return 'IF(LENB("가")=2,'+direct+','+result+')';
}




// Split unions only outside quoted sheet names. A doubled apostrophe is
// part of a name, not the end of the qualifier.
function areaTokens(raw:string) {
  const text=raw.startsWith("(")&&raw.endsWith(")")?raw.slice(1,-1):raw;
  let start=0,inName=false;
  const refs:string[]=[];
  for (let i=0;i<text.length;i++) {
    if (text[i]==="'") {
      if (inName&&text[i+1]==="'") i++;
      else inName=!inName;
    } else if (!inName&&text[i]===",") {
      refs.push(text.slice(start,i).trim());
      start=i+1;
    }
  }
  refs.push(text.slice(start).trim());
  if (inName||refs.length>32||refs.some(s=>!s)) throw Error("참조 영역 1~32개를 쉼표로 구분하세요.");
  return refs;
}

type ReferenceContext={name:string;sheetNames:readonly string[]};

function workbookRef(raw:string,context?:ReferenceContext,span=false) {
  const separator=raw.lastIndexOf("!");
  const names:string[]=[];
  if (separator>=0) {
    let prefix=raw.slice(0,separator);
    if (/^'(?:[^']|'')+'$/.test(prefix)) prefix=prefix.slice(1,-1).replaceAll("''","'");
    else if (!/^[\p{L}_][\p{L}\p{N}_.]*(?::[\p{L}_][\p{L}\p{N}_.]*)?$/u.test(prefix))
      throw Error("공백이 있는 시트 이름은 작은따옴표로 묶으세요.");
    names.push(...prefix.split(":"));
    if (names.length>(span?2:1)) throw Error("시트 간 범위는 SHEETS에서만 사용할 수 있습니다.");
    for (const sheet of names) {
      if (!sheet||sheet.length>31||/[\p{Cc}\p{Cs}\[\]\\/?*"]|^'|'$/u.test(sheet))
        throw Error("현재 통합 문서의 시트 이름을 입력하세요.");
      if (context&&!context.sheetNames.some(n=>n.toUpperCase()===sheet.toUpperCase()))
        throw Error("통합 문서에서 시트를 찾을 수 없습니다.");
    }
  }
  const range=raw.slice(separator+1).toUpperCase();
  const rect=matrixRange(range);
  const ref=raw.slice(0,separator+1)+range;
  return {names,ref,range,rect};
}

function checkReferenceTarget(ref:ReturnType<typeof workbookRef>,dest:ReturnType<typeof point>,context?:ReferenceContext) {
  const {names,rect:{a,b}}=ref;
  const sameSheet=!names.length||names[0].toUpperCase()===context?.name.toUpperCase();
  if (sameSheet&&dest.row>=a.row&&dest.row<=b.row&&dest.col>=a.col&&dest.col<=b.col)
    throw Error("결과 셀이 참조 범위에 포함됩니다. 다른 셀을 선택하세요.");
}

type InformationEntry=typeof informationFunctions[number];
function informationFormula(entry:InformationEntry,raw:string,address:string,context?:ReferenceContext) {
  const {name,arity}=entry;
  if (!raw) throw Error(argumentHelp[arity]+"를 입력하세요.");
  if (arity==="environment") {
    // Do not insert path or host identifiers into a shared workbook.
    if (!/^"(recalc|numfile|origin)"$/i.test(raw))
      throw Error('INFO는 "recalc", "numfile", "origin"을 지원합니다.');
    return "INFO("+raw.toLowerCase()+")";
  }
  let token=raw,kind="";
  if (arity==="cellInfo") {
    // Split only after the selector. A quoted sheet name can contain commas.
    const match=/^"(address|col|row|contents|type|format|color|parentheses|prefix|protect)"\s*,\s*(.+)$/i.exec(raw);
    if (!match) throw Error('지원하는 정보 종류와 참조를 입력하세요. 예시 "address", A2');
    kind='"'+match[1].toLowerCase()+'",';
    token=match[2];
  }
  let arg:string;
  const referenceOnly=arity==="cellInfo"||arity==="formulaCheck";
  const error=/^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)$/i.test(token);
  const logical=/^(TRUE|FALSE)$/i.test(token);
  const literal=logical||token.startsWith('"')||/^[+\d.-]/.test(token);
  if (!referenceOnly&&error) arg=token.toUpperCase();
  else if (!referenceOnly&&literal) arg=arrayPadding(token,[]);
  else {
    const ref=workbookRef(token,context);
    if (arity!=="cellInfo"&&arity!=="refCheck"&&ref.range.includes(":"))
      throw Error("검사할 셀 한 개를 입력하세요.");
    checkReferenceTarget(ref,point(address),context);
    arg=ref.ref;
  }
  const formula=name+"("+kind+arg+")";
  // Unlike Excel the engine coerces booleans to 1 and 0. Check live cell
  // values too, as a numeric input may become a boolean after insertion.
  if (arity==="parity"&&(logical||!literal&&!error))
    return "IF(ISLOGICAL("+arg+"),#VALUE!,"+formula+")";
  return formula;
}

function referenceFormula(name:string,raw:string,address:string,context?:ReferenceContext) {
  if (!raw&&["COLUMN","ROW","SHEET","SHEETS"].includes(name)) return name+"()";
  if (name==="SHEET"&&/^"(?:[^"\p{Cc}\p{Cs}]|""){1,31}"$/u.test(raw)) return "SHEET("+raw+")";
  const tokens=name==="AREAS"?areaTokens(raw):[raw];
  const dest=point(address);
  const refs=tokens.map(token=>workbookRef(token,context,name==="SHEETS"));
  const first=refs[0];
  if (first.names.length===2) {
    // The pinned WASM parser cannot evaluate a 3-D reference. Derive the
    // inclusive span from live sheet positions rather than saving a count.
    const index=(sheet:string)=>"SHEET('"+sheet.replaceAll("'","''")+"'!"+first.range+")";
    return "ABS("+index(first.names[1])+"-"+index(first.names[0])+")+1";
  }
  for (const ref of refs) checkReferenceTarget(ref,dest,context);
  const list=refs.map(item=>item.ref).join(",");
  return name+"("+(refs.length===1?list:"("+list+")")+")";
}

function addressFormula(args:string[]) {
  const direct="ADDRESS("+args.join(",")+")";
  const sheet=args[4];
  if (!sheet?.startsWith('"')) return direct;
  const name=literal(sheet);
  // Excel quotes names that could be read as A1 or R1C1 coordinates.
  const letters=/^([A-Z]{1,3})(\d+)$/i.exec(name);
  const rc=/^R(\d*)C(\d*)$/i.exec(name);
  let ambiguous=/^[RC]$/i.test(name)||!!rc&&Number(rc[1])<=1048576&&Number(rc[2])<=16384;
  if (letters&&Number(letters[2])>0) {
    try {point(letters[1].toUpperCase()+Number(letters[2]));ambiguous=true;}
    catch { /* Names outside the grid are ordinary labels. */ }
  }
  if (name&&!ambiguous) return direct;
  return quoted(name?"'"+name+"'!":"!")+"&ADDRESS("+args.slice(0,4).join(",")+")";
}

function checkLink(token:string,context?:ReferenceContext) {
  if (!token.startsWith('"')) throw Error("링크 주소를 큰따옴표로 묶어 입력하세요.");
  const url=literal(token);
  if (url.startsWith("#")) {
    workbookRef(url.slice(1),context);
    return;
  }
  if (!/^https:\/\/[^/\\\s?#]+/i.test(url)||/[\s\\"]/.test(url))
    throw Error("HTTPS 주소 또는 #A1 같은 문서 내부 위치만 입력하세요.");
  let parsed:URL;
  try {parsed=new URL(url);}
  catch {throw Error("올바른 HTTPS 주소를 입력하세요.");}
  if (parsed.username||parsed.password||url.split("/")[2].includes("@"))
    throw Error("사용자 정보가 포함된 링크는 입력할 수 없습니다.");
}

// Korean Windows Excel accepts spaced year/month/day labels, but not
// dot-separated dates. Keep cell references live when normalizing text.
function dateTextFormula(input:string) {
  const direct="DATEVALUE("+input+")";
  if (input.startsWith('"')) {
    const text=literal(input).trim();
    const korean=/^(\d{4})년\s+(\d{1,2})월\s+(\d{1,2})일$/.exec(text);
    if (korean) return "DATEVALUE("+quoted(korean.slice(1).join("-"))+")";
    if (/^\d{4}\.\s*\d{1,2}\./.test(text)) return 'VALUE("invalid")';
    return direct;
  }
  const normalized='SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(_txt,"년 ","-"),"월 ","-"),"일","")';
  return 'LET(_txt,TRIM('+input+'),IF(MID(_txt,5,1)=".",VALUE("invalid"),'+
    'IF(RIGHT(_txt,1)="일",DATEVALUE('+normalized+'),'+direct+')))';
}

function timeTextFormula(input:string) {
  const direct="TIMEVALUE("+input+")";
  if (input.startsWith('"')) {
    const text=literal(input).trim();
    if (/^오[전후]/.test(text)) return 'VALUE("invalid")';
    if (/^\d{4}[-/년]/.test(text)) {
      if (!text.includes(":")) return "0*"+dateTextFormula(input);
      // Preserve Excel's rounding when the fraction is part of a date serial.
      return "MOD(DATEVALUE("+input+")+"+direct+",1)";
    }
    const clock=/^(\d{1,2}):(\d{2,3})(?::(\d{2,3}))?$/.exec(text);
    if (clock) {
      const hour=Number(clock[1]),minute=Number(clock[2]),second=Number(clock[3]??0);
      if (hour<24&&(minute>=60)!==(second>=60))
        return "IFERROR("+direct+",TIME("+hour+","+minute+","+second+"))";
    }
    return direct;
  }
  return 'IF(OR(LEFT('+input+',2)="오전",LEFT('+input+',2)="오후"),VALUE("invalid"),'+
    'IFERROR('+direct+',IF(ISNUMBER('+dateTextFormula(input)+'),0,'+direct+')))';
}

// US 30/360 uses a different end-day adjustment when the earlier date
// is the last day of February. Compute from day 30 to avoid adjusting day
// 31 twice. Serial zero precedes the first day of the 1900 date system.
function yearFraction(args:string[],direct:string) {
  const [from,to,basis="0"]=args;
  if (Number.isFinite(Number(basis))&&Math.trunc(Number(basis))!==0) return direct;
  return 'LET(_early,INT(MIN('+from+','+to+')),_late,INT(MAX('+from+','+to+')),'+
    'IF(OR(TRUNC('+basis+')<>0,_early<0,_late>2958465,_early=_late),'+direct+','+
    'IF(_early=0,YEARFRAC(1,_late,0)+1/360,'+
    'IF(AND(MONTH(_early)=2,_early=EOMONTH(_early,0),DAY(_late)=31),'+
    'YEARFRAC(_early,_late-1,0)+1/360,'+direct+'))))';
}

function calendarFormula(name:string,args:string[]) {
  if (name==="DATEVALUE") return dateTextFormula(args[0]);
  if (name==="TIMEVALUE") return timeTextFormula(args[0]);
  const pair=name==="DAYS360"||name==="NETWORKDAYS.INTL"||name==="YEARFRAC";
  const values=args.map((s,i)=>s.startsWith('"')&&(i===0||i===1&&pair)?dateTextFormula(s):s);
  const [date,option,weekend]=values;
  const direct=name+"("+values.join(",")+")";
  if (name==="YEARFRAC") return yearFraction(values,direct);
  if (name==="EOMONTH"&&!(Number(option)>=0)) return 'IF('+direct+'=0,SQRT(-1),'+direct+')';
  if (name==="WEEKNUM"&&option&&Number.isFinite(Number(option))&&
      ![1,2,11,12,13,14,15,16,17,21].includes(Number(option)))
    throw Error("주차 방식은 1, 2, 11~17 또는 21을 입력하세요.");
  if (name==="ISOWEEKNUM"||name==="WEEKNUM"&&option) {
    const iso=name==="ISOWEEKNUM"?"":option+"=21,";
    if (!(Number(date)>=2))
      return 'IF(AND('+iso+date+'>=0,'+date+'<2),52,'+direct+')';
  }
  if (name==="WORKDAY.INTL") {
    if (weekend==='"1111111"') throw Error("근무일을 하루 이상 지정하세요.");
    // Guard unreasonable iteration counts before the worker evaluates them.
    const invalid='ABS('+option+')>2958465'+(weekend?',('+weekend+'&"")="1111111"':'');
    const start='INT('+date+')';
    return 'IF(OR('+start+'<0,'+start+'>2958465),SQRT(-1),IF(TRUNC('+option+')=0,'+start+
      ',IF(OR('+invalid+'),SQRT(-1),'+direct+')))';
  }
  return direct;
}

// In Korean Excel a slice ending halfway through a two-byte character
// contributes a space. Build a byte map in single-byte engines only.
// "A가B" maps to "aa_a". An underscore is the second byte of a character.
function koreanBytes(name:string,args:string[],direct:string) {
  const search=name==="SEARCHB",text=search?args[1]:args[0];
  const source='_txt,'+text+'&"",_codes,UNICODE(MID(_txt,SEQUENCE(MAX(1,LEN(_txt))),1)),';
  const chars=(count:string)=>'LEN(SUBSTITUTE(LEFT(_map,'+count+'),"_",""))';
  const split=(offset:string)=>'MID(_map,'+offset+'+1,1)="_"';
  const side=name==="LEFTB"||name==="RIGHTB";
  const wide=side?"(_codes>127)*(_codes<=65535)":"_codes>127";
  const map=source+'_map,IF(_txt="","",TEXTJOIN("",TRUE,IF('+wide+',"a_","a"))),_size,LEN(_map),';
  const fallback=(expr:string)=>'IF(LENB("가")=2,'+direct+',LET('+expr+'))';
  const invalid='VALUE("invalid")';
  if (name==="LENB")
    return fallback(source+'IF(_txt="",0,SUMPRODUCT(IF((_codes>255)*((_codes<65377)+(_codes>65439)),2,1)))');
  if (search) {
    const start=args[2]??"1";
    if (args[0].startsWith('"')&&/[?*~]/.test(args[0])) {
      if (!text.startsWith('"')||!Number.isInteger(Number(start))) throw Error("와일드카드는 텍스트 상수와 정수 시작 위치를 사용하세요.");
      const pos=wildcardPosition(literal(args[0]),literal(text),Number(start));
      return 'IF(LENB("가")=2,'+direct+','+(pos??invalid)+')';
    }
    return fallback(map+'_skip,TRUNC('+start+')-1,_first,'+chars('_skip')+'+1,'+
      '_pos,SEARCH('+args[0]+',_txt,_first),_prefix,LEFT(_txt,_pos-1),'+
      'IF(OR(_skip<0,_skip>=_size),'+invalid+',IF(_pos=1,1,1+SUMPRODUCT(IF(UNICODE(MID(_prefix,SEQUENCE(LEN(_prefix)),1))>127,2,1))))');
  }
  const count=side?args[1]??"1":args[2];
  const offset=side?(name==="LEFTB"?"0":"MAX(0,_size-_len)"):'TRUNC('+args[1]+')-1';
  const left='IF('+split('_lo')+'," ","")',right='IF('+split('_hi')+'," ","")';
  const result=name==="REPLACEB"?
    'LEFT(_txt,_from-IF('+split('_lo')+',1,0))&'+left+'&'+args[3]+
    '&IF(AND(_len=0,'+split('_lo')+'),"",'+right+'&MID(_txt,_to+1,LEN(_txt)))':
    left+'&MID(_txt,_from+1,MAX(0,_to-_from-IF('+split('_hi')+',1,0)))&IF(_len=0,"",'+right+')';
  return fallback(map+'_len,TRUNC('+count+'),_lo,'+offset+',_hi,_lo+_len,'+
    'IF(OR(_lo<0,_len<0),'+invalid+',LET(_from,'+chars('_lo')+',_to,'+chars('_hi')+','+result+'))');
}

// Excel SEARCHB wildcards count bytes. Only begin a match at a character
// boundary and never interpret user text as an executable regular expression.
function wildcardPosition(pattern:string,text:string,start:number) {
  const bytes=(s:string)=>Array.from(s.toUpperCase()).flatMap(ch=>ch.codePointAt(0)!>127?[ch,""]: [ch]);
  const input=bytes(text),tokens=bytes(pattern);
  let matches=Array<boolean>(input.length+1).fill(true);
  for (let i=tokens.length-1;i>=0;i--) {
    const token=tokens[i],escaped=i>0&&tokens[i-1]==="~"&&["?","*","~"].includes(token);
    if (escaped) i--;
    const next=Array<boolean>(input.length+1).fill(false);
    let count=token==="?"&&!escaped?1:0;
    while (count&&tokens[i-1]==="?"&&tokens[i-2]!=="~") {count++;i--;}
    for (let j=input.length;j>=0;j--) {
      if (!escaped&&token==="*") next[j]=matches[j]||!!next[j+1];
      else if (count) next[j]=!!matches[j+count]&&input[j+count]!=="";
      else next[j]=!!matches[j+1]&&token===input[j];
    }
    matches=next;
  }
  for (let j=start-1;j>=0&&j<input.length;j++) if (input[j]!==""&&matches[j]) return j+1;
}

// Only a bounded common subset of Excel PCRE2 and ECMAScript is evaluated
// locally. Reject quantified groups, backreferences and excessive branching
// before constructing the expression, including in the live preview.
function galleryPattern(pattern:string,fold:boolean) {
  const unsupported=()=>{throw Error("지원하지 않는 패턴입니다. 그룹 반복과 역참조 없이 간단한 패턴을 입력하세요.");};
  if (pattern.length>128) unsupported();
  let variable=0,group=false;
  for (let i=0;i<pattern.length;i++) {
    const c=pattern[i];
    if (c==="\\") {
      if (/[a-z0-9]/i.test(pattern[++i])&&!/[bBdDsSwWnrt]/.test(pattern[i])) unsupported();
    } else if (c==="[") {
      while (++i<pattern.length&&pattern[i]!=="]") if (pattern[i]==="\\") i++;
    } else if (c==="(") {
      if (group||pattern[i+1]==="?") unsupported();
      group=true;
    } else if (c===")") group=false;
    else if (c==="|"&&group) unsupported();
    else if ("*+?{".includes(c)) {
      if (pattern[i-1]===")") unsupported();
      if (c==="{") {
        const range=/^\{(\d+)(?:,(\d*))?\}/.exec(pattern.slice(i));
        if (!range||Number(range[1])>255||Number(range[2])>255) return unsupported();
        if (range[2]!==undefined) variable++;
        i+=range[0].length-1;
      } else variable++;
      if (variable>2) unsupported();
    }
  }
  try {return new RegExp(pattern,fold?"giu":"gu");}
  catch {throw Error("정규식의 괄호와 문자 범위를 확인하세요.");}
}

function savedText(value:string) {
  if (value.length>255||/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(value))
    throw Error("호환 수식은 제어 문자 없이 255자까지 저장할 수 있습니다.");
  return quoted(value);
}

// Do not insert a connected-service formula into a user's workbook.
function languageCode(text:string) {
  if (/\p{Script=Hangul}/u.test(text)) return "ko";
  if (/[\p{Script=Hiragana}\p{Script=Katakana}]/u.test(text)) return "ja";
  if (/\p{Script=Han}/u.test(text)) return "zh-Hans";
  if (/\b(hello|world|the|this|is|are|and|you|thank|office|english)\b/i.test(text)) return "en";
  return null;
}

function patternPlan(name:string,args:string[],address:string,sourceText?:string) {
  const [input,pattern,replacement]=args;
  const fixed=input.startsWith('"');
  if (!fixed) point(input);
  const text=fixed?literal(input):sourceText;
  if (text===undefined) throw Error("입력할 텍스트 셀을 확인하세요.");
  const snapshot=savedText(text);
  // Unsupported engines must never silently display the previous answer
  // after the referenced text has changed.
  const guard=(result:string)=>fixed?result:'IF(EXACT('+input+','+snapshot+'),'+result+',NA())';
  if (name==="DETECTLANGUAGE") {
    const code=languageCode(text);
    return scalarPlan(guard(code?quoted(code):"NA()"),address);
  }
  if (!pattern.startsWith('"')) throw Error("패턴을 큰따옴표로 묶어 입력하세요.");
  const extract=name==="REGEXEXTRACT",replace=name==="REGEXREPLACE";
  const fold=args[replace?4:extract?3:2]||"0";
  if (!/^[01]$/.test(fold)) throw Error("대소문자 옵션은 0 또는 1입니다.");
  const mode=extract?args[2]||"0":"0";
  if (!/^[012]$/.test(mode)) throw Error("추출 모드는 0, 1, 2 중 하나입니다.");
  const regex=galleryPattern(literal(pattern),fold==="1");
  const matches=Array.from(text.matchAll(regex));
  let values:string[];
  if (replace) {
    if (!replacement.startsWith('"')||!/^[-+]?\d+$/.test(args[3]||"0"))
      throw Error("바꿀 문자열은 큰따옴표로 묶고 순번은 정수로 입력하세요.");
    const nth=Number(args[3]||0);
    const index=nth<0?matches.length+nth:nth-1;
    let result="",offset=0;
    matches.forEach((match,i)=>{
      if (nth&&i!==index) return;
      const start=match.index!;
      result+=text.slice(offset,start)+literal(replacement).replace(/\$(\$|\d{1,2})/g,(_,k)=>k==="$"?"$":match[Number(k)]??"");
      offset=start+match[0].length;
    });
    values=[savedText(result+text.slice(offset))];
  } else if (extract) {
    const found=mode==="2"?matches[0]?.slice(1)??[]:mode==="1"?matches.map(m=>m[0]):matches.slice(0,1).map(m=>m[0]);
    values=found.length?found.map(s=>savedText(s??"")):["NA()"];
  } else values=[matches.length?"TRUE":"FALSE"];
  const start=point(address),right=start.col+values.length-1;
  if (values.length>32||right>16384) throw Error("추출 결과는 시트 안에서 최대 32열까지 지원합니다.");
  if (!fixed) {
    const cell=point(input);
    if (cell.row===start.row&&cell.col>=start.col&&cell.col<=right) throw Error("추출 범위와 입력 셀이 겹쳐 순환 참조가 발생합니다.");
  }
  const formula=name+"("+args.map(s=>s||"0").join(",")+")";
  const formulas=[values.map((value,i)=>{
    const native=mode==="0"?formula:"INDEX("+formula+",1,"+(i+1)+")";
    return "IFERROR("+native+","+guard(value)+")";
  })];
  const range=values.length===1?address:address+":"+column(right)+start.row;
  return {formula,range,formulas};
}

export function needsTextCell(entry:Entry) {
  return entry.arity==="split"||entry.arity==="language"||entry.arity.startsWith("regex");
}

export type Api=Pick<XlsxAsyncEditorApi,"readCells"|"applyEdits">;
export async function readDestination(api:Api,selection:XlsxPluginSelection) {
  const target=selectedCell(selection);
  const read=await api.readCells({ranges:[target]});
  if (!read.ok) throw Error("셀을 읽을 수 없습니다. 시트와 선택 영역을 확인하세요.");
  const sheet=read.sheets.find(s=>s.sheetId===target.sheetId);
  if (!sheet||sheet.visibility==="hidden"||sheet.visibility==="veryHidden") throw Error("표시된 시트에서 셀을 선택하세요.");
  const cell=read.ranges[0].cells[0][0];
  return {target,name:sheet.name,sheetNames:read.sheets.map(s=>s.name),version:read.version,cell,occupied:cell.formula!==null||cell.value.kind!=="empty"};
}
export type Destination=Awaited<ReturnType<typeof readDestination>>;

export async function insertMath(api:Api,dest:Destination,entry:Entry,raw:string,replace:boolean,phonetics?:Phonetics) {
  const {target,version,cell}=dest;
  if (dest.occupied&&!replace) throw Error("기존 셀 내용을 바꿀지 확인하세요.");
  const ref=needsTextCell(entry)?splitSource(raw):null;
  const source=ref?await readSplitSource(api,dest,ref):undefined;
  const rangeRef=arrayReadRange(entry,raw);
  const preview=entry.arity==="modes"?await readModeCount(api,dest,raw):rangeRef?await readArrayKinds(api,dest,rangeRef):undefined;
  const {range,formulas}=mathPlan(entry,raw,target.range.a1,phonetics,source,dest,preview);
  const output={...target,range:{...target.range,a1:range}};
  let cells=[[{value:cell.value,formula:cell.formula}]];
  if (range!==target.range.a1) {
    const read=await api.readCells({ranges:[output]});
    if (!read.ok) throw Error("결과 범위를 읽을 수 없습니다.");
    const grid=read.ranges[0].cells;
    if (grid.length!==formulas.length||grid.some(row=>row.length!==formulas[0].length))
      throw Error("결과 범위 전체를 확인할 수 없습니다.");
    cells=grid.map((row,r)=>row.map(({value,formula},c)=>{
      if (!r&&!c) return {value:cell.value,formula:cell.formula};
      if (value.kind!=="empty"||formula!==null)
        throw Error("결과 범위 "+range+"에 기존 내용이 있습니다. 빈 범위를 선택하세요.");
      return {value,formula};
    }));
  }
  const result=await api.applyEdits({expectVersion:version,steps:[{op:"setFormulas",target:output,formulas,
    expect:{cells}}]});
  if (!result.ok) {
    switch (result.failure.code) {
      case "stale-version": case "content-mismatch":throw Error("통합 문서가 변경되었습니다. 셀을 다시 선택하세요.");
      case "read-only":case "locked-target":throw Error("읽기 전용 또는 잠긴 셀에는 수식을 입력할 수 없습니다.");
      default:throw Error("수식을 넣을 수 없습니다. 대상 셀과 인수를 확인하세요.");
    }
  }
  if (result.calculation.cycleCells.length) return "입력 완료 · 순환 참조를 확인하세요.";
  if (result.calculation.limitedCells.length) return "입력 완료 · 일부 계산이 제한되었습니다.";
  return "수식 입력 완료";
}
