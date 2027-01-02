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
export const versionFunctions=[
  {id:"xlsx.781",name:"ENCODEURL",description:"문자열을 URL에 사용할 수 있게 인코딩합니다.",arity:"encode",help:"문자열 또는 셀",example:"\"한글 문서~\""},
  {id:"xlsx.782",name:"STOCKHISTORY",description:"주식의 과거 시세를 조회합니다.",arity:"external",help:"종목, 시작일, [종료일], [간격], [머리글], [속성…]",example:""},
  {id:"xlsx.783",name:"IMAGE",description:"외부 이미지를 셀에 표시합니다.",arity:"external",help:"원본, [대체 텍스트], [크기], [높이], [너비]",example:""},
  {id:"xlsx.784",name:"TRANSLATE",description:"온라인 서비스로 텍스트를 번역합니다.",arity:"external",help:"텍스트, [원본 언어], [대상 언어]",example:""},
  {id:"xlsx.785",name:"GROUPBY",description:"같은 행 키를 가진 값을 집계합니다.",arity:"summaryGrid",help:"행 키, 값, 집계 함수, 0, 0",example:"A2:A4, B2:B4, SUM, 0, 0"},
  {id:"xlsx.786",name:"PIVOTBY",description:"행과 열의 조합별로 값을 집계합니다.",arity:"summaryGrid",help:"행 키, 열 키, 값, 집계 함수, 0, 0, , 0",example:"A2:A4, C2:C4, B2:B4, SUM, 0, 0, , 0"},
  {id:"xlsx.787",name:"TRIMRANGE",description:"범위 가장자리의 빈 행과 열을 제외합니다.",arity:"trimGrid",help:"범위, [행 정리], [열 정리]",example:"A2:C5, 3, 3"},
  {id:"xlsx.788",name:"GETPIVOTDATA",description:"피벗 테이블에서 집계값을 조회합니다.",arity:"external",help:"데이터 필드, 피벗 테이블, [필드, 항목…]",example:""},
  {id:"xlsx.789",name:"FIELDVALUE",description:"연결된 데이터 형식에서 필드 값을 가져옵니다.",arity:"external",help:"값, 필드 이름",example:""},
  {id:"xlsx.790",name:"ISERROR",description:"셀에 저장된 외부 연결 오류를 포함해 오류 여부를 확인합니다.",arity:"connectionError",help:"오류를 확인할 셀",example:"A2"},
] as const;

export const externalFunctions=[
  {id:"xlsx.771",name:"CUBEMEMBER",description:"큐브의 구성원이나 튜플을 조회합니다.",arity:"external",help:"연결, 구성원 식, [표시 이름]",example:""},
  {id:"xlsx.772",name:"CUBEVALUE",description:"큐브에서 지정한 항목의 집계값을 조회합니다.",arity:"external",help:"연결, [구성원 식], …",example:""},
  {id:"xlsx.773",name:"CUBESET",description:"큐브의 항목으로 집합을 정의합니다.",arity:"external",help:"연결, 집합 식, [표시 이름], [정렬 순서], [정렬 기준]",example:""},
  {id:"xlsx.774",name:"CUBESETCOUNT",description:"큐브 집합의 항목 수를 구합니다.",arity:"external",help:"집합",example:""},
  {id:"xlsx.775",name:"CUBERANKEDMEMBER",description:"집합에서 지정한 순위의 항목을 조회합니다.",arity:"external",help:"연결, 집합 식, 순위, [표시 이름]",example:""},
  {id:"xlsx.776",name:"CUBEMEMBERPROPERTY",description:"큐브 구성원의 속성을 조회합니다.",arity:"external",help:"연결, 구성원 식, 속성",example:""},
  {id:"xlsx.777",name:"CUBEKPIMEMBER",description:"큐브의 핵심 성과 지표(KPI) 속성을 조회합니다.",arity:"external",help:"연결, KPI 이름, KPI 속성, [표시 이름]",example:""},
  {id:"xlsx.778",name:"RTD",description:"등록된 실시간 데이터 서버의 값을 가져옵니다.",arity:"external",help:"프로그램 ID, 서버, 항목 1, [항목 2], …",example:""},
  {id:"xlsx.779",name:"WEBSERVICE",description:"웹 서비스에서 응답을 가져옵니다.",arity:"external",help:"URL",example:""},
  {id:"xlsx.780",name:"FILTERXML",description:"XML에서 XPath에 해당하는 값을 찾습니다.",arity:"external",help:"XML, XPath",example:""},
] as const;

export const historicalFunctions=[
  {id:"xlsx.761",name:"NORMINV",modern:"NORM.INV",hint:"확률은 0 초과 1 미만입니다. 표준편차는 양수입니다.",description:"누적확률에 해당하는 정규분포의 값을 구합니다.",arity:"distribution",required:3,help:"확률, 평균, 표준편차",example:"50%, 10, 2"},
  {id:"xlsx.762",name:"NORMSDIST",modern:"NORM.S.DIST",hint:"누적확률만 계산합니다. 표준화 값 0의 결과는 0.5입니다.",description:"표준정규분포의 왼쪽 누적확률을 구합니다.",arity:"distribution",required:1,help:"표준화 값",example:"0"},
  {id:"xlsx.763",name:"NORMSINV",modern:"NORM.S.INV",hint:"확률은 0.975 또는 97.5%처럼 입력하세요.",description:"누적확률에 해당하는 표준화 값을 구합니다.",arity:"distribution",required:1,help:"확률",example:"97.5%"},
  {id:"xlsx.764",name:"POISSON",modern:"POISSON.DIST",hint:"TRUE는 누적확률, FALSE는 정확히 해당 횟수만큼 발생할 확률입니다.",description:"사건 발생 횟수의 포아송 확률을 구합니다.",arity:"discrete",required:3,help:"발생 횟수, 평균, 누적",example:"2, 3, TRUE"},
  {id:"xlsx.765",name:"TDIST",modern:"T.DIST.RT / T.DIST.2T",hint:"값은 0 이상입니다. 꼬리 수는 1이면 오른쪽, 2이면 양쪽입니다.",description:"t분포의 오른쪽 또는 양쪽 꼬리 확률을 구합니다.",arity:"inference",required:3,ranges:0,help:"값, 자유도, 꼬리 수",example:"2, 10, 2"},
  {id:"xlsx.766",name:"TINV",modern:"T.INV.2T",hint:"95% 신뢰구간에는 양측 확률 5%를 입력하세요.",description:"양쪽 꼬리 확률에 해당하는 t값을 구합니다.",arity:"inference",required:2,ranges:0,help:"양측 확률, 자유도",example:"5%, 10"},
  {id:"xlsx.767",name:"TTEST",modern:"T.TEST",hint:"꼬리 수는 1 단측 · 2 양측입니다. 유형은 1 대응표본 · 2 등분산 · 3 이분산입니다.",description:"두 표본의 평균을 비교하는 t검정의 p값을 구합니다.",arity:"inference",required:4,ranges:2,help:"첫째 표본 범위, 둘째 표본 범위, 꼬리 수, 검정 유형",example:"A2:A4, B2:B4, 2, 3"},
  {id:"xlsx.768",name:"WEIBULL",modern:"WEIBULL.DIST",hint:"형상과 척도는 양수입니다. TRUE는 누적확률, FALSE는 확률밀도입니다.",description:"와이블 분포의 누적확률 또는 확률밀도를 구합니다.",arity:"distribution",required:4,help:"값, 형상 α, 척도 β, 누적",example:"1, 2, 3, TRUE"},
  {id:"xlsx.769",name:"ZTEST",modern:"Z.TEST",hint:"모집단 표준편차를 생략하면 표본 표준편차로 계산합니다.",description:"가설 평균에 대한 단측 z검정의 p값을 구합니다.",arity:"inference",required:2,ranges:1,help:"표본 범위, 가설 평균, [모집단 표준편차]",example:"A2:A4, 4"},
  {id:"xlsx.770",name:"CEILING",modern:"CEILING.MATH",hint:"음수에 양수 배수를 쓰면 0에 가까워지고 음수 배수를 쓰면 0에서 멀어집니다.",description:"배수의 부호에 따라 음수를 올림합니다.",arity:"multiple",required:2,help:"숫자, 배수",example:"-4.3, -2"},
] as const;

export const compatFunctions=[
  {id:"xlsx.751",name:"FDIST",modern:"F.DIST.RT",hint:"값은 0 이상입니다. 분자와 분모 자유도의 소수 부분은 버립니다.",description:"F분포의 오른쪽 꼬리 확률을 구합니다.",arity:"discrete",required:3,help:"값, 분자 자유도, 분모 자유도",example:"1, 5, 5"},
  {id:"xlsx.752",name:"FINV",modern:"F.INV.RT",hint:"오른쪽 꼬리 확률을 0.05 또는 5%처럼 입력하세요.",description:"오른쪽 꼬리 확률에 해당하는 F분포의 값을 구합니다.",arity:"inference",required:3,ranges:0,help:"오른쪽 꼬리 확률, 분자 자유도, 분모 자유도",example:"5%, 5, 10"},
  {id:"xlsx.753",name:"FTEST",modern:"F.TEST",hint:"각 표본에 서로 다른 숫자가 두 개 이상 필요합니다.",description:"두 표본의 분산을 비교하는 양측 F검정의 p값을 구합니다.",arity:"inference",required:2,ranges:2,help:"첫째 표본 범위, 둘째 표본 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.754",name:"GAMMADIST",modern:"GAMMA.DIST",hint:"형상과 척도는 양수입니다. TRUE는 누적확률, FALSE는 확률밀도입니다.",description:"감마분포의 누적확률 또는 확률밀도를 구합니다.",arity:"distribution",required:4,help:"값, 형상 α, 척도 β, 누적",example:"2, 3, 1, TRUE"},
  {id:"xlsx.755",name:"GAMMAINV",modern:"GAMMA.INV",hint:"확률은 0 이상 1 미만입니다. 형상과 척도는 양수입니다.",description:"감마분포에서 누적확률에 해당하는 값을 구합니다.",arity:"distribution",required:3,help:"확률, 형상 α, 척도 β",example:"50%, 3, 1"},
  {id:"xlsx.756",name:"HYPGEOMDIST",modern:"HYPGEOM.DIST",hint:"표본과 모집단 순서로 입력하세요. 누적 인수는 생략합니다.",description:"복원 없이 표본을 뽑을 때 지정한 횟수만큼 성공할 확률을 구합니다.",arity:"discrete",required:4,help:"표본 성공 수, 표본 크기, 모집단 성공 수, 모집단 크기",example:"1, 4, 5, 10"},
  {id:"xlsx.757",name:"LOGINV",modern:"LOGNORM.INV",hint:"확률은 0 초과 1 미만입니다. 자연로그를 취한 값의 평균과 표준편차를 입력하세요.",description:"로그정규분포에서 누적확률에 해당하는 값을 구합니다.",arity:"distribution",required:3,help:"확률, 로그 평균, 로그 표준편차",example:"50%, 0, 1"},
  {id:"xlsx.758",name:"LOGNORMDIST",modern:"LOGNORM.DIST",hint:"값과 로그 표준편차는 양수입니다. 누적확률만 계산합니다.",description:"로그정규분포의 누적확률을 구합니다.",arity:"distribution",required:3,help:"값, 로그 평균, 로그 표준편차",example:"1, 0, 1"},
  {id:"xlsx.759",name:"NEGBINOMDIST",modern:"NEGBINOM.DIST",hint:"실패 횟수를 먼저 입력하세요. 누적 인수는 생략합니다.",description:"목표 성공 횟수에 도달하기 전까지 지정한 횟수만큼 실패할 확률을 구합니다.",arity:"discrete",required:3,help:"실패 횟수, 목표 성공 횟수, 성공 확률",example:"2, 3, 50%"},
  {id:"xlsx.760",name:"NORMDIST",modern:"NORM.DIST",hint:"표준편차는 양수입니다. TRUE는 누적확률, FALSE는 확률밀도입니다.",description:"정규분포의 누적확률 또는 확률밀도를 구합니다.",arity:"distribution",required:4,help:"값, 평균, 표준편차, 누적",example:"0, 0, 1, TRUE"},
] as const;

export const classicFunctions=[
  {id:"xlsx.741",name:"BETADIST",modern:"BETA.DIST",hint:"누적확률만 계산합니다. 기본 구간은 0~1이며 상한만 지정할 때는 하한을 비우세요.",description:"지정한 구간에서 베타분포의 누적확률을 구합니다.",arity:"distribution",required:3,help:"값, α, β, [하한], [상한]",example:"0.5, 2, 3"},
  {id:"xlsx.742",name:"BETAINV",modern:"BETA.INV",hint:"확률은 0보다 크고 1보다 작아야 합니다. 기본 구간은 0~1입니다.",description:"베타분포에서 누적확률에 해당하는 값을 구합니다.",arity:"distribution",required:3,help:"확률, α, β, [하한], [상한]",example:"50%, 2, 3"},
  {id:"xlsx.743",name:"BINOMDIST",modern:"BINOM.DIST",hint:"TRUE는 누적확률, FALSE는 정확히 해당 횟수만큼 성공할 확률입니다.",description:"성공 횟수의 이항확률 또는 누적확률을 구합니다.",arity:"discrete",required:4,help:"성공 횟수, 시행 횟수, 성공 확률, 누적",example:"2, 5, 50%, FALSE"},
  {id:"xlsx.744",name:"CHIDIST",modern:"CHISQ.DIST.RT",hint:"값은 0 이상이며 자유도의 소수 부분은 버립니다.",description:"카이제곱분포의 오른쪽 꼬리 확률을 구합니다.",arity:"distribution",required:2,help:"값, 자유도",example:"2, 2"},
  {id:"xlsx.745",name:"CHIINV",modern:"CHISQ.INV.RT",hint:"오른쪽 꼬리 확률은 0 초과 1 이하입니다. 예를 들어 5%를 입력하세요.",description:"오른쪽 꼬리 확률에 해당하는 카이제곱 값을 구합니다.",arity:"distribution",required:2,help:"오른쪽 꼬리 확률, 자유도",example:"5%, 2"},
  {id:"xlsx.746",name:"CHITEST",modern:"CHISQ.TEST",hint:"같은 크기의 관측도수와 기대도수 범위를 차례로 입력하세요.",description:"관측도수와 기대도수로 카이제곱 검정의 p값을 구합니다.",arity:"chiTest",required:2,help:"관측도수 범위, 기대도수 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.747",name:"CONFIDENCE",modern:"CONFIDENCE.NORM",hint:"95% 신뢰구간에는 유의수준 5%를 입력하세요.",description:"정규분포를 이용해 평균의 신뢰구간 반폭을 구합니다.",arity:"inference",required:3,ranges:0,help:"유의수준, 모집단 표준편차, 표본 크기",example:"5%, 2, 25"},
  {id:"xlsx.748",name:"COVAR",modern:"COVARIANCE.P",hint:"서로 대응하는 숫자 쌍을 포함한 두 범위를 입력하세요.",description:"두 변수의 모집단 공분산을 구합니다.",arity:"regression",required:2,help:"첫째 범위, 둘째 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.749",name:"CRITBINOM",modern:"BINOM.INV",hint:"두 확률은 0 초과 1 미만입니다. 누적확률과 기준이 정확히 같으면 Excel과 한 번 차이 날 수 있습니다.",description:"이항 누적확률이 기준 이상인 가장 작은 성공 횟수를 구합니다.",arity:"discrete",required:3,help:"시행 횟수, 성공 확률, 기준 확률",example:"10, 25%, 95%"},
  {id:"xlsx.750",name:"EXPONDIST",modern:"EXPON.DIST",hint:"발생률은 양수입니다. TRUE는 누적확률, FALSE는 확률밀도입니다.",description:"지수분포의 누적확률 또는 확률밀도를 구합니다.",arity:"distribution",required:3,help:"값, 발생률 λ, 누적",example:"1, 2, TRUE"},
] as const;

export const aggregateFunctions=[
  {id:"xlsx.731",name:"STDEV",modern:"STDEV.S",description:"표본의 표준편차를 구합니다.",arity:"many",help:"값 또는 범위 1~255개",example:"A2:A4"},
  {id:"xlsx.732",name:"STDEVP",modern:"STDEV.P",description:"모집단의 표준편차를 구합니다.",arity:"many",help:"값 또는 범위 1~255개",example:"A2:A4"},
  {id:"xlsx.733",name:"VAR",modern:"VAR.S",description:"표본의 분산을 구합니다.",arity:"many",help:"값 또는 범위 1~255개",example:"A2:A4"},
  {id:"xlsx.734",name:"VARP",modern:"VAR.P",description:"모집단의 분산을 구합니다.",arity:"many",help:"값 또는 범위 1~255개",example:"A2:A4"},
  {id:"xlsx.735",name:"RANK",modern:"RANK.EQ",description:"같은 값에 가장 높은 순위를 부여합니다.",arity:"rankAvg",help:"값, 범위, [정렬 방향]",example:"3, A2:A4, 0"},
  {id:"xlsx.736",name:"PERCENTILE",modern:"PERCENTILE.INC",description:"최솟값과 최댓값을 포함해 백분위수를 구합니다.",arity:"percentile",help:"범위, 비율",example:"A2:A4, 25%"},
  {id:"xlsx.737",name:"PERCENTRANK",modern:"PERCENTRANK.INC",description:"최솟값과 최댓값을 포함해 상대 순위를 구합니다.",arity:"percentRank",help:"범위, 값, [자릿수]",example:"A2:A4, 3, 3"},
  {id:"xlsx.738",name:"QUARTILE",modern:"QUARTILE.INC",description:"최솟값과 최댓값을 포함해 사분위수를 구합니다.",arity:"quartile",help:"범위, 사분위 번호",example:"A2:A4, 1"},
  {id:"xlsx.739",name:"MODE",modern:"MODE.SNGL",description:"가장 자주 나오는 숫자 하나를 구합니다.",arity:"many",help:"값 또는 범위 1~255개",example:"A2:B4"},
  {id:"xlsx.740",name:"FORECAST",modern:"FORECAST.LINEAR",description:"회귀 직선에서 새 x에 해당하는 y를 예측합니다.",arity:"regression",required:3,help:"새 x값, 관측 y 범위, 관측 x 범위",example:"4, A2:A4, B2:B4"},
] as const;

export const extendedFunctions=[
  {id:"xlsx.721",name:"DVAR",description:"조건에 맞는 숫자의 표본 분산을 구합니다.",arity:"database",help:"데이터 범위, 필드, 조건 범위",example:'A1:C6, "금액", E1:E2'},
  {id:"xlsx.722",name:"DVARP",description:"조건에 맞는 숫자의 모집단 분산을 구합니다.",arity:"database",help:"데이터 범위, 필드, 조건 범위",example:'A1:C6, 3, E1:E2'},
  {id:"xlsx.723",name:"ERF",description:"지정한 구간의 오차 함수 값을 구합니다.",arity:"erf",help:"하한, [상한]",example:'-1, 1'},
  {id:"xlsx.724",name:"ERF.PRECISE",description:"0에서 지정한 값까지의 오차 함수 값을 구합니다.",arity:"one",help:"값 x",example:'0.5'},
  {id:"xlsx.725",name:"ERFC",description:"지정한 값에서 무한대까지의 여오차 함수 값을 구합니다.",arity:"one",help:"값 x",example:'1'},
  {id:"xlsx.726",name:"ERFC.PRECISE",description:"여오차 함수 값을 구합니다.",arity:"one",help:"값 x",example:'1.5'},
  {id:"xlsx.727",name:"FISHER",description:"상관계수를 피셔 변환합니다.",arity:"one",help:"상관계수 x",example:'0.5'},
  {id:"xlsx.728",name:"FISHERINV",description:"피셔 변환값에서 원래의 상관계수를 구합니다.",arity:"one",help:"변환값 y",example:'0.55'},
  {id:"xlsx.729",name:"PHI",description:"표준 정규분포의 확률 밀도를 구합니다.",arity:"one",help:"표준화 값 x",example:'0'},
  {id:"xlsx.730",name:"VARPA",description:"논리값과 텍스트를 포함해 모집단 분산을 구합니다.",arity:"many",help:"값 또는 범위 1~255개",example:'A2:B4'},
] as const;

export const databaseFunctions=[
  {id:"xlsx.711",name:"DSUM",description:"조건에 맞는 숫자의 합계를 구합니다.",arity:"database",help:"데이터 범위, 필드, 조건 범위",example:'A1:C6, "금액", E1:E2'},
  {id:"xlsx.712",name:"DAVERAGE",description:"조건에 맞는 숫자의 평균을 구합니다.",arity:"database",help:"데이터 범위, 필드, 조건 범위",example:'A1:C6, 3, E1:E2'},
  {id:"xlsx.713",name:"DCOUNT",description:"숫자가 있는 행을 셉니다. 필드를 생략하면 일치하는 모든 행을 셉니다.",arity:"database",help:"데이터 범위, [필드], 조건 범위",example:'A1:C6, 3, E1:E2'},
  {id:"xlsx.714",name:"DCOUNTA",description:"비어 있지 않은 셀을 셉니다. 필드를 생략하면 일치하는 모든 행을 셉니다.",arity:"database",help:"데이터 범위, [필드], 조건 범위",example:'A1:C6, "품목", E1:E2'},
  {id:"xlsx.715",name:"DGET",description:"조건에 맞는 행이 하나일 때 해당 필드의 값을 가져옵니다.",arity:"database",help:"데이터 범위, 필드, 조건 범위",example:'A1:C6, C1, E1:E2'},
  {id:"xlsx.716",name:"DMAX",description:"조건에 맞는 숫자 중 최댓값을 구합니다.",arity:"database",help:"데이터 범위, 필드, 조건 범위",example:'A1:C6, 3, E1:E2'},
  {id:"xlsx.717",name:"DMIN",description:"조건에 맞는 숫자 중 최솟값을 구합니다.",arity:"database",help:"데이터 범위, 필드, 조건 범위",example:'A1:C6, 3, E1:E2'},
  {id:"xlsx.718",name:"DPRODUCT",description:"조건에 맞는 숫자를 모두 곱합니다.",arity:"database",help:"데이터 범위, 필드, 조건 범위",example:'A1:C6, "수량", E1:E2'},
  {id:"xlsx.719",name:"DSTDEV",description:"조건에 맞는 숫자의 표본 표준 편차를 구합니다.",arity:"database",help:"데이터 범위, 필드, 조건 범위",example:'A1:C6, 3, E1:E2'},
  {id:"xlsx.720",name:"DSTDEVP",description:"조건에 맞는 숫자의 모집단 표준 편차를 구합니다.",arity:"database",help:"데이터 범위, 필드, 조건 범위",example:'A1:C6, 3, E1:E2'},
] as const;

export const specialFunctions=[
  {id:"xlsx.701",name:"IMCOSH",description:"복소수의 쌍곡코사인을 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"1+i"'},
  {id:"xlsx.702",name:"IMCOT",description:"복소수의 코탄젠트를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"i"'},
  {id:"xlsx.703",name:"IMSEC",description:"복소수의 시컨트를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"1+j"'},
  {id:"xlsx.704",name:"IMCSC",description:"복소수의 코시컨트를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"i"'},
  {id:"xlsx.705",name:"IMSECH",description:"복소수의 쌍곡시컨트를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"1+i"'},
  {id:"xlsx.706",name:"IMCSCH",description:"복소수의 쌍곡코시컨트를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"1+j"'},
  {id:"xlsx.707",name:"BESSELI",description:"지정한 차수의 제1종 변형 베셀 함수 값을 구합니다.",arity:"bessel",required:2,max:2,help:"실수 x, 차수 n",example:'1.5, 1'},
  {id:"xlsx.708",name:"BESSELJ",description:"지정한 차수의 제1종 베셀 함수 값을 구합니다.",arity:"bessel",required:2,max:2,help:"실수 x, 차수 n",example:'2, 1'},
  {id:"xlsx.709",name:"BESSELK",description:"지정한 차수의 제2종 변형 베셀 함수 값을 구합니다.",arity:"bessel",required:2,max:2,help:"실수 x, 차수 n",example:'1.5, 1'},
  {id:"xlsx.710",name:"BESSELY",description:"지정한 차수의 제2종 베셀 함수 값을 구합니다.",arity:"bessel",required:2,max:2,help:"실수 x, 차수 n",example:'2, 1'},
] as const;

export const transformFunctions=[
  {id:"xlsx.691",name:"IMEXP",description:"복소수를 지수로 하는 자연상수 e의 거듭제곱을 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"1+i"'},
  {id:"xlsx.692",name:"IMLN",description:"복소수의 자연로그를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"1+i"'},
  {id:"xlsx.693",name:"IMLOG10",description:"복소수의 상용로그를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"10"'},
  {id:"xlsx.694",name:"IMLOG2",description:"밑이 2인 복소수의 로그를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"8"'},
  {id:"xlsx.695",name:"IMPOWER",description:"복소수를 실수 지수로 거듭제곱합니다.",arity:"complex",required:2,max:2,help:"복소수, 실수 지수",example:'"1+i", 2'},
  {id:"xlsx.696",name:"IMSQRT",description:"복소수의 제곱근 중 주값을 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"3+4i"'},
  {id:"xlsx.697",name:"IMSIN",description:"복소수의 사인을 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"i"'},
  {id:"xlsx.698",name:"IMCOS",description:"복소수의 코사인을 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"i"'},
  {id:"xlsx.699",name:"IMTAN",description:"복소수의 탄젠트를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"1+i"'},
  {id:"xlsx.700",name:"IMSINH",description:"복소수의 쌍곡사인을 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"1+j"'},
] as const;

export const complexFunctions=[
  {id:"xlsx.681",name:"COMPLEX",description:"실수부와 허수부로 복소수 문자열을 만듭니다.",arity:"complex",required:2,max:3,help:"실수부, 허수부, [허수 단위]",example:'3, 4, "j"'},
  {id:"xlsx.682",name:"IMABS",description:"복소수의 절댓값을 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"3+4i"'},
  {id:"xlsx.683",name:"IMAGINARY",description:"복소수의 허수부 계수를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"3-4i"'},
  {id:"xlsx.684",name:"IMREAL",description:"복소수의 실수부를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"3+4j"'},
  {id:"xlsx.685",name:"IMARGUMENT",description:"복소수의 편각을 라디안으로 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"1+i"'},
  {id:"xlsx.686",name:"IMCONJUGATE",description:"허수부의 부호를 바꾼 켤레복소수를 구합니다.",arity:"complex",required:1,max:1,help:"복소수",example:'"3+4j"'},
  {id:"xlsx.687",name:"IMSUM",description:"복소수의 합을 구합니다.",arity:"complex",required:1,max:255,help:"복소수 또는 범위, …",example:'"3+4i", "1-2i"'},
  {id:"xlsx.688",name:"IMSUB",description:"첫 번째 복소수에서 두 번째 복소수를 뺍니다.",arity:"complex",required:2,max:2,help:"첫 번째 복소수, 두 번째 복소수",example:'"3+4i", "1-2i"'},
  {id:"xlsx.689",name:"IMPRODUCT",description:"복소수의 곱을 구합니다.",arity:"complex",required:1,max:255,help:"복소수 또는 범위, …",example:'"3+4i", "1-2i"'},
  {id:"xlsx.690",name:"IMDIV",description:"첫 번째 복소수를 두 번째 복소수로 나눕니다.",arity:"complex",required:2,max:2,help:"분자, 분모",example:'"3+4i", "1-2i"'},
] as const;

export const bitwiseFunctions=[
  {id:"xlsx.671",name:"OCT2BIN",description:"8진수를 2진수 문자열로 변환합니다.",arity:"bitwise",required:1,max:2,help:"8진수, [자릿수]",example:'"17", 8'},
  {id:"xlsx.672",name:"OCT2DEC",description:"8진수를 10진수로 변환합니다.",arity:"bitwise",required:1,max:1,help:"8진수",example:'"377"'},
  {id:"xlsx.673",name:"OCT2HEX",description:"8진수를 16진수 문자열로 변환합니다.",arity:"bitwise",required:1,max:2,help:"8진수, [자릿수]",example:'"377", 4'},
  {id:"xlsx.674",name:"BITAND",description:"두 수의 같은 위치에서 두 비트가 모두 1이면 1을 남깁니다.",arity:"bitwise",required:2,max:2,help:"첫 번째 정수, 두 번째 정수",example:'12, 10'},
  {id:"xlsx.675",name:"BITOR",description:"두 수의 같은 위치에서 한 비트라도 1이면 1을 남깁니다.",arity:"bitwise",required:2,max:2,help:"첫 번째 정수, 두 번째 정수",example:'12, 10'},
  {id:"xlsx.676",name:"BITXOR",description:"두 수의 같은 위치에서 두 비트가 다르면 1을 남깁니다.",arity:"bitwise",required:2,max:2,help:"첫 번째 정수, 두 번째 정수",example:'12, 10'},
  {id:"xlsx.677",name:"BITLSHIFT",description:"지정한 비트 수만큼 왼쪽으로 이동합니다.",arity:"bitwise",required:2,max:2,help:"정수, 이동할 비트 수",example:'3, 4'},
  {id:"xlsx.678",name:"BITRSHIFT",description:"지정한 비트 수만큼 오른쪽으로 이동합니다.",arity:"bitwise",required:2,max:2,help:"정수, 이동할 비트 수",example:'13, 2'},
  {id:"xlsx.679",name:"DELTA",description:"두 수가 같으면 1, 다르면 0을 반환합니다.",arity:"bitwise",required:1,max:2,help:"숫자, [비교할 숫자]",example:'5, 5'},
  {id:"xlsx.680",name:"GESTEP",description:"숫자가 기준값 이상이면 1, 작으면 0을 반환합니다.",arity:"bitwise",required:1,max:2,help:"숫자, [기준값]",example:'7, 5'},
] as const;

export const engineeringFunctions=[
  {id:"xlsx.661",name:"CONVERT",description:"서로 호환되는 단위 사이에서 값을 변환합니다.",arity:"engineering",required:3,max:3,help:"값, 원래 단위, 변환할 단위",example:'2.5, "km", "m"'},
  {id:"xlsx.662",name:"BIN2DEC",description:"2진수를 10진수 숫자로 변환합니다.",arity:"engineering",required:1,max:1,help:"2진수",example:'"1100100"'},
  {id:"xlsx.663",name:"BIN2HEX",description:"2진수를 16진수 문자열로 변환합니다.",arity:"engineering",required:1,max:2,help:"2진수, [자릿수]",example:'"11111", 4'},
  {id:"xlsx.664",name:"BIN2OCT",description:"2진수를 8진수 문자열로 변환합니다.",arity:"engineering",required:1,max:2,help:"2진수, [자릿수]",example:'"101010", 4'},
  {id:"xlsx.665",name:"DEC2BIN",description:"10진수를 2진수 문자열로 변환합니다.",arity:"engineering",required:1,max:2,help:"10진수, [자릿수]",example:'10, 8'},
  {id:"xlsx.666",name:"DEC2HEX",description:"10진수를 16진수 문자열로 변환합니다.",arity:"engineering",required:1,max:2,help:"10진수, [자릿수]",example:'255, 4'},
  {id:"xlsx.667",name:"DEC2OCT",description:"10진수를 8진수 문자열로 변환합니다.",arity:"engineering",required:1,max:2,help:"10진수, [자릿수]",example:'64, 4'},
  {id:"xlsx.668",name:"HEX2BIN",description:"16진수를 2진수 문자열로 변환합니다.",arity:"engineering",required:1,max:2,help:"16진수, [자릿수]",example:'"2A", 8'},
  {id:"xlsx.669",name:"HEX2DEC",description:"16진수를 10진수 숫자로 변환합니다.",arity:"engineering",required:1,max:1,help:"16진수",example:'"FF"'},
  {id:"xlsx.670",name:"HEX2OCT",description:"16진수를 8진수 문자열로 변환합니다.",arity:"engineering",required:1,max:2,help:"16진수, [자릿수]",example:'"FF", 4'},
] as const;

export const advancedFunctions=[
  {id:"xlsx.651",name:"TBILLPRICE",description:"단기 국채의 액면 100당 가격을 구합니다.",arity:"advanced",required:3,max:3,dates:2,rates:[2],help:"결제일, 만기일, 할인율",example:'"2024-04-01", "2025-01-01", 5%'},
  {id:"xlsx.652",name:"TBILLYIELD",description:"단기 국채의 연 수익률을 구합니다.",arity:"advanced",required:3,max:3,dates:2,rates:[],help:"결제일, 만기일, 가격",example:'"2024-04-01", "2025-01-01", 98'},
  {id:"xlsx.653",name:"ODDFPRICE",description:"첫 이자 기간이 불규칙한 채권의 액면 100당 가격을 구합니다.",arity:"advanced",required:8,max:9,dates:4,rates:[4,5],help:"결제일, 만기일, 발행일, 첫 이자일, 이율, 수익률, 상환액, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", "2024-02-29", "2024-07-01", 5%, 4%, 100, 2, 0'},
  {id:"xlsx.654",name:"ODDFYIELD",description:"첫 이자 기간이 불규칙한 채권의 연 수익률을 구합니다.",arity:"advanced",required:8,max:9,dates:4,rates:[4],help:"결제일, 만기일, 발행일, 첫 이자일, 이율, 가격, 상환액, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", "2024-02-29", "2024-07-01", 5%, 98, 100, 2, 0'},
  {id:"xlsx.655",name:"ODDLPRICE",description:"마지막 이자 기간이 불규칙한 채권의 액면 100당 가격을 구합니다.",arity:"advanced",required:7,max:8,dates:3,rates:[3,4],help:"결제일, 만기일, 마지막 이자일, 이율, 수익률, 상환액, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2024-07-01", "2024-02-29", 5%, 4%, 100, 2, 0'},
  {id:"xlsx.656",name:"ODDLYIELD",description:"마지막 이자 기간이 불규칙한 채권의 연 수익률을 구합니다.",arity:"advanced",required:7,max:8,dates:3,rates:[3],help:"결제일, 만기일, 마지막 이자일, 이율, 가격, 상환액, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2024-07-01", "2024-02-29", 5%, 98, 100, 2, 0'},
  {id:"xlsx.657",name:"AMORDEGRC",description:"가속상각 계수를 적용해 회계 기간별 감가상각액을 구합니다.",arity:"advanced",required:6,max:7,dates:2,rates:[5],help:"취득 원가, 구입일, 첫 결산일, 잔존 가치, 기간, 상각률, [기준]",example:'1000, "2024-04-01", "2024-12-31", 100, 1, 20%, 0'},
  {id:"xlsx.658",name:"AMORLINC",description:"정액법으로 회계 기간별 감가상각액을 구합니다.",arity:"advanced",required:6,max:7,dates:2,rates:[5],help:"취득 원가, 구입일, 첫 결산일, 잔존 가치, 기간, 상각률, [기준]",example:'1000, "2024-04-01", "2024-12-31", 100, 1, 20%, 0'},
  {id:"xlsx.659",name:"DISC",description:"가격이 상환액보다 높을 때 음수인 연 할인율을 구합니다.",arity:"advanced",required:4,max:5,dates:2,rates:[],help:"결제일, 만기일, 가격, 상환액, [기준]",example:'"2024-04-01", "2025-01-01", 102, 100, 0'},
  {id:"xlsx.660",name:"IRR",description:"추정 이율을 바꿔 여러 내부수익률 중 하나를 찾습니다.",arity:"advanced",required:1,max:2,dates:0,rates:[1],help:"현금흐름 범위, [추정 이율]",example:'A2:A4, 20%'},
] as const;

export const couponFunctions=[
  {id:"xlsx.641",name:"YIELD",description:"정기 이자 지급 채권의 연 수익률을 구합니다.",arity:"coupon",required:6,max:7,dates:2,rates:[2],help:"결제일, 만기일, 이율, 가격, 상환액, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", 5%, 98, 100, 2, 0'},
  {id:"xlsx.642",name:"DURATION",description:"현금 흐름의 현재 가치로 가중한 평균 회수 기간(년)을 구합니다.",arity:"coupon",required:5,max:6,dates:2,rates:[2,3],help:"결제일, 만기일, 이율, 수익률, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", 5%, 4%, 2, 0'},
  {id:"xlsx.643",name:"MDURATION",description:"채권의 수정 듀레이션(년)을 구합니다.",arity:"coupon",required:5,max:6,dates:2,rates:[2,3],help:"결제일, 만기일, 이율, 수익률, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", 5%, 4%, 2, 0'},
  {id:"xlsx.644",name:"COUPDAYBS",description:"이자 기간 시작일부터 결제일까지의 일수를 구합니다.",arity:"coupon",required:3,max:4,dates:2,rates:[],help:"결제일, 만기일, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", 2, 0'},
  {id:"xlsx.645",name:"COUPDAYS",description:"결제일이 속한 이자 기간의 일수를 구합니다.",arity:"coupon",required:3,max:4,dates:2,rates:[],help:"결제일, 만기일, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", 2, 0'},
  {id:"xlsx.646",name:"COUPDAYSNC",description:"결제일부터 다음 이자 지급일까지의 일수를 구합니다.",arity:"coupon",required:3,max:4,dates:2,rates:[],help:"결제일, 만기일, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", 2, 0'},
  {id:"xlsx.647",name:"COUPNCD",description:"결제일 다음 이자 지급일의 일련번호를 구합니다.",arity:"coupon",required:3,max:4,dates:2,rates:[],help:"결제일, 만기일, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", 2, 0'},
  {id:"xlsx.648",name:"COUPNUM",description:"결제일 이후 만기까지 남은 이자 지급 횟수를 구합니다.",arity:"coupon",required:3,max:4,dates:2,rates:[],help:"결제일, 만기일, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", 2, 0'},
  {id:"xlsx.649",name:"COUPPCD",description:"결제일 또는 그 이전의 최근 이자 지급일을 일련번호로 구합니다.",arity:"coupon",required:3,max:4,dates:2,rates:[],help:"결제일, 만기일, 연간 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", 2, 0'},
  {id:"xlsx.650",name:"TBILLEQ",description:"단기 국채의 할인율을 채권 등가 수익률로 환산합니다.",arity:"coupon",required:3,max:3,dates:2,rates:[2],help:"결제일, 만기일, 할인율",example:'"2024-04-01", "2025-01-01", 5%'},
] as const;

export const bondFunctions=[
  {id:"xlsx.631",name:"ACCRINT",description:"정기 이자 지급 채권의 미수 이자를 구합니다.",arity:"bond",required:6,max:8,dates:3,rates:[3],help:"발행일, 첫 이자일, 결제일, 이율, 액면가, 지급 횟수, [기준, 계산 방식]",example:'"2024-01-01", "2024-07-01", "2024-04-01", 5%, 1000, 2, 0'},
  {id:"xlsx.632",name:"ACCRINTM",description:"만기 일시 지급 채권의 미수 이자를 구합니다.",arity:"bond",required:3,max:5,dates:2,rates:[2],help:"발행일, 결제일, 이율, [액면가, 기준]",example:'"2024-01-01", "2024-07-01", 5%, 1000, 0'},
  {id:"xlsx.633",name:"DISC",description:"할인 증권의 연 할인율을 구합니다.",arity:"bond",required:4,max:5,dates:2,rates:[],help:"결제일, 만기일, 가격, 상환액, [기준]",example:'"2024-01-01", "2025-01-01", 98, 100, 0'},
  {id:"xlsx.634",name:"INTRATE",description:"만기 일시 지급 증권의 연 이율을 구합니다.",arity:"bond",required:4,max:5,dates:2,rates:[],help:"결제일, 만기일, 투자액, 상환액, [기준]",example:'"2024-01-01", "2025-01-01", 98, 100, 0'},
  {id:"xlsx.635",name:"PRICEDISC",description:"할인 증권의 액면 100당 가격을 구합니다.",arity:"bond",required:4,max:5,dates:2,rates:[2],help:"결제일, 만기일, 할인율, 상환액, [기준]",example:'"2024-01-01", "2025-01-01", 5%, 100, 0'},
  {id:"xlsx.636",name:"PRICEMAT",description:"만기 이자 지급 증권의 액면 100당 가격을 구합니다.",arity:"bond",required:5,max:6,dates:3,rates:[3,4],help:"결제일, 만기일, 발행일, 이율, 수익률, [기준]",example:'"2024-04-01", "2025-01-01", "2024-01-01", 5%, 4%, 0'},
  {id:"xlsx.637",name:"RECEIVED",description:"할인 증권의 만기 수령액을 구합니다.",arity:"bond",required:4,max:5,dates:2,rates:[3],help:"결제일, 만기일, 투자액, 할인율, [기준]",example:'"2024-01-01", "2025-01-01", 950, 5%, 0'},
  {id:"xlsx.638",name:"YIELDDISC",description:"할인 증권의 연 수익률을 구합니다.",arity:"bond",required:4,max:5,dates:2,rates:[],help:"결제일, 만기일, 가격, 상환액, [기준]",example:'"2024-01-01", "2025-01-01", 98, 100, 0'},
  {id:"xlsx.639",name:"YIELDMAT",description:"만기 이자 지급 증권의 연 수익률을 구합니다.",arity:"bond",required:5,max:6,dates:3,rates:[3],help:"결제일, 만기일, 발행일, 이율, 가격, [기준]",example:'"2024-04-01", "2025-01-01", "2024-01-01", 5%, 98, 0'},
  {id:"xlsx.640",name:"PRICE",description:"정기 이자 지급 채권의 액면 100당 가격을 구합니다.",arity:"bond",required:6,max:7,dates:2,rates:[2,3],help:"결제일, 만기일, 이율, 수익률, 상환액, 지급 횟수, [기준]",example:'"2024-04-01", "2025-01-01", 5%, 4%, 100, 2, 0'},
] as const;

export const discountFunctions=[
  {id:"xlsx.621",name:"XNPV",description:"날짜별 현금흐름의 순현재가치를 구합니다.",arity:"discount",required:3,max:3,help:"할인율, 현금흐름 범위, 날짜 범위",example:"10%, A2:A4, B2:B4"},
  {id:"xlsx.622",name:"XIRR",description:"날짜별 현금흐름의 내부수익률을 구합니다.",arity:"discount",required:2,max:3,help:"현금흐름 범위, 날짜 범위, [추정 이율]",example:"A2:A4, B2:B4, 10%"},
  {id:"xlsx.623",name:"MIRR",description:"자금 조달과 재투자 이율을 반영한 수정 내부수익률을 구합니다.",arity:"discount",required:3,max:3,help:"현금흐름 범위, 조달 이율, 재투자 이율",example:"A2:A4, 8%, 10%"},
  {id:"xlsx.624",name:"SLN",description:"정액법으로 한 기간의 감가상각액을 구합니다.",arity:"discount",required:3,max:3,help:"취득 원가, 잔존 가치, 내용 연수",example:"1200, 200, 5"},
  {id:"xlsx.625",name:"SYD",description:"연수합계법으로 지정한 기간의 감가상각액을 구합니다.",arity:"discount",required:4,max:4,help:"취득 원가, 잔존 가치, 내용 연수, 기간",example:"1200, 200, 5, 1"},
  {id:"xlsx.626",name:"DB",description:"고정 정률법으로 감가상각액을 구합니다.",arity:"discount",required:4,max:5,help:"취득 원가, 잔존 가치, 내용 연수, 기간, [첫해 개월 수]",example:"1200, 200, 5, 1, 6"},
  {id:"xlsx.627",name:"DDB",description:"이중 체감법 또는 지정 배수로 감가상각액을 구합니다.",arity:"discount",required:4,max:5,help:"취득 원가, 잔존 가치, 내용 연수, 기간, [배수]",example:"1200, 200, 5, 1, 2"},
  {id:"xlsx.628",name:"VDB",description:"지정한 구간의 감가상각액을 변동 체감법으로 구합니다.",arity:"discount",required:5,max:7,help:"취득 원가, 잔존 가치, 내용 연수, 시작, 종료, [배수, 정액법 전환 금지]",example:"1200, 200, 5, 0, 2, 2, FALSE"},
  {id:"xlsx.629",name:"DOLLARDE",description:"분수로 표시한 가격을 십진수로 바꿉니다.",arity:"discount",required:2,max:2,help:"분수 표시 가격, 분모",example:"1.02, 16"},
  {id:"xlsx.630",name:"DOLLARFR",description:"십진수 가격을 분수 표시 가격으로 바꿉니다.",arity:"discount",required:2,max:2,help:"십진수 가격, 분모",example:"1.125, 16"},
] as const;

export const repaymentFunctions=[
  {id:"xlsx.611",name:"IPMT",description:"정액 상환액 중 해당 회차의 이자를 구합니다.",arity:"repayment",required:4,help:"기간 이율, 회차, 총 회차, 현재가치, [미래가치, 지급 시점]",example:"1%, 1, 12, 1200"},
  {id:"xlsx.612",name:"PPMT",description:"정액 상환액 중 해당 회차의 원금을 구합니다.",arity:"repayment",required:4,help:"기간 이율, 회차, 총 회차, 현재가치, [미래가치, 지급 시점]",example:"1%, 1, 12, 1200"},
  {id:"xlsx.613",name:"CUMIPMT",description:"지정한 회차 구간의 이자 합계를 구합니다.",arity:"repayment",required:6,help:"기간 이율, 총 회차, 현재가치, 시작 회차, 종료 회차, 지급 시점",example:"1%, 12, 1200, 1, 6, 0"},
  {id:"xlsx.614",name:"CUMPRINC",description:"지정한 회차 구간의 원금 상환 합계를 구합니다.",arity:"repayment",required:6,help:"기간 이율, 총 회차, 현재가치, 시작 회차, 종료 회차, 지급 시점",example:"1%, 12, 1200, 1, 6, 0"},
  {id:"xlsx.615",name:"ISPMT",description:"원금 균등 상환에서 해당 기간의 이자를 구합니다.",arity:"repayment",required:4,help:"기간 이율, 기간 번호, 총 기간, 현재가치",example:"1%, 0, 12, 1200"},
  {id:"xlsx.616",name:"FVSCHEDULE",description:"기간마다 다른 이율을 적용해 미래가치를 구합니다.",arity:"repayment",required:2,help:"원금, 기간별 이율 범위",example:"1000, B2:B4"},
  {id:"xlsx.617",name:"EFFECT",description:"명목 연이율에서 실효 연이율을 구합니다.",arity:"repayment",required:2,help:"명목 연이율, 연간 복리 횟수",example:"12%, 12"},
  {id:"xlsx.618",name:"NOMINAL",description:"실효 연이율에서 명목 연이율을 구합니다.",arity:"repayment",required:2,help:"실효 연이율, 연간 복리 횟수",example:"12%, 12"},
  {id:"xlsx.619",name:"PDURATION",description:"목표 금액에 도달하는 데 필요한 기간을 구합니다.",arity:"repayment",required:3,help:"기간 이율, 현재가치, 미래가치",example:"5%, 1000, 1500"},
  {id:"xlsx.620",name:"RRI",description:"현재가치와 미래가치로 기간당 복리 수익률을 구합니다.",arity:"repayment",required:3,help:"기간 수, 현재가치, 미래가치",example:"5, 1000, 1500"},
] as const;

export const forecastFunctions=[
  {id:"xlsx.601",name:"TREND",description:"선형 추세에 맞춰 y값을 예측합니다.",arity:"forecastGrid",help:"관측 y, 관측 x(선택), 새 x(선택), 절편(선택)",example:"A2:A4, B2:B4, B2:B4"},
  {id:"xlsx.602",name:"GROWTH",description:"지수 성장 곡선으로 y값을 예측합니다.",arity:"forecastGrid",help:"양수 y, 관측 x(선택), 새 x(선택), 절편(선택)",example:"A2:A4, B2:B4, 4"},
  {id:"xlsx.603",name:"LINEST",description:"선형 회귀 계수와 통계량을 구합니다.",arity:"forecastGrid",help:"관측 y, 관측 x(선택), 절편(선택), 통계(선택)",example:"A2:A4, B2:B4, TRUE, TRUE"},
  {id:"xlsx.604",name:"LOGEST",description:"지수 회귀 계수와 통계량을 구합니다.",arity:"forecastGrid",help:"양수 y, 관측 x(선택), 절편(선택), 통계(선택)",example:"A2:A4, B2:B4"},
  {id:"xlsx.605",name:"FORECAST.ETS",description:"지수 평활법으로 미래 값을 예측합니다.",arity:"ets",help:"목표 시점, 값, 시간축, [주기, 보완, 집계]",example:"4, A2:A4, B2:B4, 0"},
  {id:"xlsx.606",name:"FORECAST.ETS.CONFINT",description:"예측 신뢰구간의 반폭을 구합니다.",arity:"ets",help:"목표 시점, 값, 시간축, [신뢰수준, 주기, 보완, 집계]",example:"4, A2:A4, B2:B4, 95%, 0"},
  {id:"xlsx.607",name:"FORECAST.ETS.SEASONALITY",description:"시계열에서 반복되는 주기의 길이를 구합니다.",arity:"ets",help:"값, 시간축, [보완, 집계]",example:"A2:A9, B2:B9"},
  {id:"xlsx.608",name:"FORECAST.ETS.STAT",description:"예측 모형의 계수, 오차 또는 시간 간격을 구합니다.",arity:"ets",help:"값, 시간축, 통계 번호, [주기, 보완, 집계]",example:"A2:A4, B2:B4, 8"},
  {id:"xlsx.609",name:"FREQUENCY",description:"구간별 도수와 마지막 상한을 넘는 개수를 구합니다.",arity:"forecastGrid",help:"데이터 범위, 구간 상한 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.610",name:"GAUSS",description:"표준정규분포에서 누적확률과 0.5의 차를 구합니다.",arity:"one",help:"표준점수 z",example:"1"},
] as const;

export const regressionFunctions=[
  {id:"xlsx.591",name:"CONFIDENCE.T",description:"t분포를 이용해 평균의 신뢰구간 반폭을 구합니다.",arity:"regression",required:3,help:"유의수준, 표본 표준편차, 표본 크기",example:"5%, 2, 10"},
  {id:"xlsx.592",name:"CORREL",description:"두 범위의 선형 상관계수를 구합니다.",arity:"regression",required:2,help:"첫째 범위, 둘째 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.593",name:"PEARSON",description:"두 변수의 피어슨 상관계수를 구합니다.",arity:"regression",required:2,help:"첫째 범위, 둘째 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.594",name:"COVARIANCE.P",description:"전체 모집단의 공분산을 구합니다.",arity:"regression",required:2,help:"첫째 범위, 둘째 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.595",name:"COVARIANCE.S",description:"표본에서 두 변수의 공분산을 추정합니다.",arity:"regression",required:2,help:"첫째 범위, 둘째 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.596",name:"RSQ",description:"피어슨 상관계수의 제곱인 결정계수를 구합니다.",arity:"regression",required:2,help:"관측 y 범위, 관측 x 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.597",name:"SLOPE",description:"회귀 직선의 기울기를 구합니다.",arity:"regression",required:2,help:"관측 y 범위, 관측 x 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.598",name:"INTERCEPT",description:"회귀 직선이 y축과 만나는 절편을 구합니다.",arity:"regression",required:2,help:"관측 y 범위, 관측 x 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.599",name:"STEYX",description:"회귀 직선으로 y를 예측할 때의 표준오차를 구합니다.",arity:"regression",required:2,help:"관측 y 범위, 관측 x 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.600",name:"FORECAST.LINEAR",description:"회귀 직선에서 새로운 x에 해당하는 y를 예측합니다.",arity:"regression",required:3,help:"새 x값, 관측 y 범위, 관측 x 범위",example:"4, A2:A4, B2:B4"},
] as const;

export const inferenceFunctions=[
  {id:"xlsx.581",name:"F.INV.RT",description:"오른쪽 꼬리 확률에 해당하는 F분포의 값을 구합니다.",arity:"inference",required:3,ranges:0,help:"오른쪽 꼬리 확률, 분자 자유도, 분모 자유도",example:"5%, 5, 10"},
  {id:"xlsx.582",name:"F.TEST",description:"두 표본의 분산을 비교하는 양측 F검정의 p값을 구합니다.",arity:"inference",required:2,ranges:2,help:"첫째 표본 범위, 둘째 표본 범위",example:"A2:A4, B2:B4"},
  {id:"xlsx.583",name:"T.DIST",description:"t분포의 왼쪽 누적확률 또는 확률밀도를 구합니다.",arity:"inference",required:3,ranges:0,help:"값, 자유도, 누적",example:"1, 10, TRUE"},
  {id:"xlsx.584",name:"T.DIST.2T",description:"t분포 양쪽 꼬리의 확률을 합합니다.",arity:"inference",required:2,ranges:0,help:"값의 절댓값, 자유도",example:"2, 10"},
  {id:"xlsx.585",name:"T.DIST.RT",description:"t분포의 오른쪽 꼬리 확률을 구합니다.",arity:"inference",required:2,ranges:0,help:"값, 자유도",example:"2, 10"},
  {id:"xlsx.586",name:"T.INV",description:"왼쪽 누적확률에 해당하는 t값을 구합니다.",arity:"inference",required:2,ranges:0,help:"누적확률, 자유도",example:"95%, 10"},
  {id:"xlsx.587",name:"T.INV.2T",description:"양쪽 꼬리의 확률 합에 해당하는 양의 임계값을 구합니다.",arity:"inference",required:2,ranges:0,help:"양측 확률, 자유도",example:"5%, 10"},
  {id:"xlsx.588",name:"T.TEST",description:"두 표본의 평균을 비교하는 t검정의 p값을 구합니다.",arity:"inference",required:4,ranges:2,help:"첫째 표본 범위, 둘째 표본 범위, 꼬리 수, 검정 유형",example:"A2:A4, B2:B4, 2, 2"},
  {id:"xlsx.589",name:"Z.TEST",description:"가설 평균에 대한 단측 z검정의 p값을 구합니다.",arity:"inference",required:2,ranges:1,help:"표본 범위, 가설 평균, 모집단 표준편차(선택)",example:"A2:A4, 4"},
  {id:"xlsx.590",name:"CONFIDENCE.NORM",description:"정규분포를 이용해 평균의 신뢰구간 반폭을 구합니다.",arity:"inference",required:3,ranges:0,help:"유의수준, 모집단 표준편차, 표본 크기",example:"5%, 2, 100"},
] as const;

export const discreteFunctions=[
  {id:"xlsx.571",name:"BINOM.DIST",description:"정해진 횟수만큼 시행할 때 성공 횟수의 이항확률을 구합니다.",arity:"discrete",required:4,help:"성공 횟수, 시행 횟수, 성공 확률, 누적",example:"2, 5, 50%, FALSE"},
  {id:"xlsx.572",name:"BINOM.DIST.RANGE",description:"성공 횟수가 지정한 구간에 속할 확률을 구합니다.",arity:"discrete",required:3,help:"시행 횟수, 성공 확률, 최소 횟수, 최대 횟수(선택)",example:"5, 50%, 1, 3"},
  {id:"xlsx.573",name:"BINOM.INV",description:"누적확률이 기준 이상이 되는 가장 작은 성공 횟수를 구합니다.",arity:"discrete",required:3,help:"시행 횟수, 성공 확률, 기준 확률",example:"10, 25%, 95%"},
  {id:"xlsx.574",name:"NEGBINOM.DIST",description:"목표 횟수만큼 성공하기 전까지의 실패 횟수에 대한 확률을 구합니다.",arity:"discrete",required:4,help:"실패 횟수, 목표 성공 횟수, 성공 확률, 누적",example:"2, 3, 50%, TRUE"},
  {id:"xlsx.575",name:"HYPGEOM.DIST",description:"복원 없이 뽑은 표본의 성공 횟수에 대한 확률을 구합니다.",arity:"discrete",required:5,help:"표본 성공 수, 표본 크기, 모집단 성공 수, 모집단 크기, 누적",example:"1, 5, 6, 20, FALSE"},
  {id:"xlsx.576",name:"POISSON.DIST",description:"주어진 평균에서 사건 발생 횟수의 포아송 확률을 구합니다.",arity:"discrete",required:3,help:"발생 횟수, 평균, 누적",example:"2, 3, TRUE"},
  {id:"xlsx.577",name:"PROB",description:"지정한 값 또는 구간에 대응하는 확률을 합합니다.",arity:"discrete",required:3,help:"값 범위, 확률 범위, 하한, 상한(선택)",example:"A2:A4, B2:B4, 1, 2"},
  {id:"xlsx.578",name:"F.DIST",description:"F분포의 누적확률 또는 확률밀도를 구합니다.",arity:"discrete",required:4,help:"값, 분자 자유도, 분모 자유도, 누적",example:"1, 5, 5, TRUE"},
  {id:"xlsx.579",name:"F.DIST.RT",description:"F분포의 오른쪽 꼬리 확률을 구합니다.",arity:"discrete",required:3,help:"값, 분자 자유도, 분모 자유도",example:"1, 5, 5"},
  {id:"xlsx.580",name:"F.INV",description:"F분포에서 누적확률에 해당하는 값을 구합니다.",arity:"discrete",required:3,help:"누적확률, 분자 자유도, 분모 자유도",example:"95%, 5, 10"},
] as const;

export const gammaFunctions=[
  {id:"xlsx.561",name:"GAMMA",description:"입력값에 대한 감마 함수의 값을 구합니다.",arity:"distribution",required:1,help:"값",example:"5"},
  {id:"xlsx.562",name:"GAMMA.DIST",description:"감마분포의 누적확률 또는 확률밀도를 구합니다.",arity:"distribution",required:4,help:"값, 형상 α, 척도 β, 누적",example:"2, 3, 1, TRUE"},
  {id:"xlsx.563",name:"GAMMA.INV",description:"감마분포에서 누적확률에 해당하는 값을 구합니다.",arity:"distribution",required:3,help:"확률, 형상 α, 척도 β",example:"50%, 3, 1"},
  {id:"xlsx.564",name:"GAMMALN",description:"양수의 감마 함수 값에 자연로그를 취합니다.",arity:"distribution",required:1,help:"양수",example:"5"},
  {id:"xlsx.565",name:"GAMMALN.PRECISE",description:"감마 함수 값의 자연로그를 정밀하게 계산합니다.",arity:"distribution",required:1,help:"양수",example:"5"},
  {id:"xlsx.566",name:"CHISQ.DIST",description:"카이제곱분포의 누적확률 또는 확률밀도를 구합니다.",arity:"distribution",required:3,help:"값, 자유도, 누적",example:"2, 2, TRUE"},
  {id:"xlsx.567",name:"CHISQ.DIST.RT",description:"카이제곱분포의 오른쪽 꼬리 확률을 구합니다.",arity:"distribution",required:2,help:"값, 자유도",example:"2, 2"},
  {id:"xlsx.568",name:"CHISQ.INV",description:"카이제곱분포에서 누적확률에 해당하는 값을 구합니다.",arity:"distribution",required:2,help:"누적확률, 자유도",example:"95%, 2"},
  {id:"xlsx.569",name:"CHISQ.INV.RT",description:"카이제곱분포에서 오른쪽 꼬리 확률에 해당하는 값을 구합니다.",arity:"distribution",required:2,help:"오른쪽 꼬리 확률, 자유도",example:"5%, 2"},
  {id:"xlsx.570",name:"CHISQ.TEST",description:"관측도수와 기대도수로 카이제곱 검정의 p값을 구합니다.",arity:"chiTest",required:2,help:"관측도수 범위, 기대도수 범위",example:"A2:A4, B2:B4"},
] as const;

export const distributionFunctions=[
  {id:"xlsx.551",name:"NORM.DIST",description:"정규분포의 누적확률 또는 확률밀도를 구합니다.",arity:"distribution",required:4,help:"값, 평균, 표준편차, 누적",example:"0, 0, 1, TRUE"},
  {id:"xlsx.552",name:"NORM.INV",description:"정규분포에서 누적확률에 해당하는 값을 구합니다.",arity:"distribution",required:3,help:"확률, 평균, 표준편차",example:"50%, 10, 2"},
  {id:"xlsx.553",name:"NORM.S.DIST",description:"표준정규분포의 누적확률 또는 확률밀도를 구합니다.",arity:"distribution",required:2,help:"표준화 값, 누적",example:"0, TRUE"},
  {id:"xlsx.554",name:"NORM.S.INV",description:"표준정규분포에서 확률에 해당하는 표준화 값을 구합니다.",arity:"distribution",required:1,help:"확률",example:"97.5%"},
  {id:"xlsx.555",name:"LOGNORM.DIST",description:"자연로그가 정규분포를 따르는 값의 분포를 구합니다.",arity:"distribution",required:4,help:"값, 로그 평균, 로그 표준편차, 누적",example:"1, 0, 1, TRUE"},
  {id:"xlsx.556",name:"LOGNORM.INV",description:"로그정규분포에서 누적확률에 해당하는 값을 구합니다.",arity:"distribution",required:3,help:"확률, 로그 평균, 로그 표준편차",example:"50%, 0, 1"},
  {id:"xlsx.557",name:"EXPON.DIST",description:"지수분포의 누적확률 또는 확률밀도를 구합니다.",arity:"distribution",required:3,help:"값, 발생률 λ, 누적",example:"1, 2, FALSE"},
  {id:"xlsx.558",name:"WEIBULL.DIST",description:"와이블 분포의 누적확률 또는 확률밀도를 구합니다.",arity:"distribution",required:4,help:"값, 형상 α, 척도 β, 누적",example:"1, 2, 3, TRUE"},
  {id:"xlsx.559",name:"BETA.DIST",description:"지정한 구간의 베타분포에서 누적확률 또는 확률밀도를 구합니다.",arity:"distribution",required:4,help:"값, α, β, 누적, 하한(선택), 상한(선택)",example:"2, 2, 3, TRUE, 0, 4"},
  {id:"xlsx.560",name:"BETA.INV",description:"베타분포에서 누적확률에 해당하는 값을 구합니다.",arity:"distribution",required:3,help:"확률, α, β, 하한(선택), 상한(선택)",example:"50%, 2, 3"},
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
const functions=[...versionFunctions,...externalFunctions,...historicalFunctions,...compatFunctions,...classicFunctions,...aggregateFunctions,...extendedFunctions,...databaseFunctions,...specialFunctions,...transformFunctions,...complexFunctions,...bitwiseFunctions,...engineeringFunctions,...advancedFunctions,...couponFunctions,...bondFunctions,...discountFunctions,...repaymentFunctions,...forecastFunctions,...regressionFunctions,...inferenceFunctions,...discreteFunctions,...gammaFunctions,...distributionFunctions,...quantileFunctions,...statisticsFunctions,...informationFunctions,...lambdaFunctions,...arrayFunctions,...referenceFunctions,...calendarFunctions,...legacyFunctions,...splitFunctions,...textFunctions,...matrixFunctions,...integerFunctions,...roundingFunctions,...trigFunctions,...hyperbolicFunctions];

// XLSX-440 shares the ATANH control. Cell references are evaluated by the workbook.
export function formulaHelp(name:string) {
  const entry=functions.find(fn=>fn.name===name);
  if (entry) return {description:entry.description,syntax:"="+entry.name+"("+entry.example+")"};
}

export function atanhBoundary(raw:string) {
  const x=Number(raw.trim());
  if (Number.isFinite(x)&&Math.abs(x)>=1)
    return "이 값은 계산 범위를 벗어나 #NUM!을 반환합니다.";
  return "−1보다 크고 1보다 작은 수를 입력하세요. 양 끝값은 제외합니다.";
}
export type Entry=typeof functions[number];
export const argumentHelp={
  encode:"문자열",summaryGrid:"집계 범위",trimGrid:"정리할 범위",connectionError:"셀 주소",
  external:"외부 데이터 함수",
  erf:"하한과 선택 사항인 상한",
  database:"데이터베이스 집계 인수",
  bessel:"베셀 함수 인수",
  complex:"복소수 함수 인수",
  bitwise:"8진수·비트 연산 인수",
  engineering:"단위·진법 변환 인수",
  advanced:"고급 금융 인수",
  coupon:"채권 이표 인수",
  bond:"채권 가격 인수",
  discount:"금융 할인·감가상각 인수",
  repayment:"금융 상환 인수",
  forecastGrid:"예측 배열 인수",ets:"시계열 인수",
  regression:"상관 및 회귀 인수",inference:"검정 및 t분포 인수",discrete:"분포 함수 인수",distribution:"확률분포 인수",chiTest:"관측도수 범위, 기대도수 범위",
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

function numericLiteral(token:string) {
  return /^[+-]?(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?$/.test(token)&&Number.isFinite(Number(token))&&
    token.split("E")[0].replace(/\D/g,"").replace(/^0+/,"").length<=15;
}

// Keep the original references live when adapting the pinned workbook
// engine to the period and error conventions of the reference Excel build.
function discountFormula(name:typeof discountFunctions[number]["name"],args:string[]) {
  const direct=name+"("+args.join(",")+")";
  if (name==="XNPV") {
    const [rate,values,dates]=args;
    const initial=values.split(":")[0],start=dates.split(":")[0];
    const missing=`OR(ISBLANK(${initial}),ISBLANK(${start}))`;
    const incomplete=`AND(ISNUMBER(${initial}),ISNUMBER(${start}),COUNT(${values})<>COUNT(${dates}))`;
    // Let error cells propagate before checking the two counts.
    const checked=`IF(ISERROR(SUM(${values},${dates})),${direct},IF(OR(MIN(${dates})<0,${incomplete}),SQRT(-1),${direct}))`;
    return `IF(${rate}<=0,SQRT(-1),IF(${missing},VALUE("x"),${checked}))`;
  }
  if (name==="XIRR") {
    const [,dates,guess]=args;
    const result=guess?`IF(AND(${guess}<0,ISNUMBER(${direct})),SQRT(-1),${direct})`:direct;
    return `IF(MIN(${dates})<0,SQRT(-1),${result})`;
  }
  const [cost,salvage,life,period,end]=args;
  if (name==="SYD") return `IF(${salvage}<0,SQRT(-1),${direct})`;
  if (name==="DB") {
    // Excel applies a negative rate when salvage exceeds cost. The first
    // and final partial years use complementary fractions of a year.
    if (Number(salvage)<=Number(cost)) return direct;
    const months=args[4]??"12",p=`INT(${period})`;
    const rate=`ROUND(1-(${salvage}/${cost})^(1/${life}),3)`;
    const first=`${cost}*${rate}*${months}/12`;
    const later=`(${cost}-(${first}))*(1-${rate})^(${p}-2)*${rate}*IF(${p}>${life},(12-${months})/12,1)`;
    return `IF(AND(${cost}>0,${salvage}>${cost},${direct}=0),IF(${p}=1,${first},${later}),${direct})`;
  }
  if (name==="VDB") {
    const factor=args[5]??"2",noSwitch=args[6]??"FALSE";
    const span=`(${end}-${period})`;
    const excess=`(${cost}-${salvage})*MIN(1,${span})`;
    const straight=`(${cost}-${salvage})/${life}*${span}`;
    // For a fractional start, depreciate to the start first. Prorate the
    // factor to retain the original declining rate over the remaining life.
    const remaining=`(${life}-${period})`;
    const prior=`VDB(${cost},${salvage},${life},0,${period},${factor})`;
    const shifted=`VDB(${cost}-${prior},${salvage},${remaining},0,${span},${factor}*${remaining}/${life})`;
    const partial=`IF(AND(MOD(${period},1)>0,${period}<${life}),${shifted},${direct})`;
    const amount=`IF(${salvage}>${cost},IF(${period}<1,${excess},0),IF(${factor}=0,${straight},${partial}))`;
    const valid=`AND(${cost}>=0,${salvage}>=0,${life}>0,${period}>=0,${end}>=${period},${end}<=${life},${factor}>=0)`;
    return `IF(${valid},IF(${noSwitch},IF(${factor}=0,0,${direct}),${amount}),${direct})`;
  }
  return direct;
}

// Use DATE rather than locale-dependent date text. Check the calendar first
// because DATE normalizes out-of-range months and days.
function bondDate(token:string) {
  const match=/^"(\d{4})-(\d{2})-(\d{2})"$/.exec(token);
  if (!match) throw Error('날짜는 "2024-01-01" 형식으로 입력하세요.');
  const [year,month,day]=match.slice(1).map(Number);
  const date=new Date(Date.UTC(year,month-1,day));
  if (year<1900||date.getUTCFullYear()!==year||date.getUTCMonth()!==month-1||date.getUTCDate()!==day)
    throw Error("1900년 이후의 유효한 날짜를 입력하세요.");
  return "DATE("+year+","+month+","+day+")";
}

type BondEntry=typeof bondFunctions[number];
type AdvancedEntry=typeof advancedFunctions[number];
function bondPlan(entry:BondEntry|typeof couponFunctions[number]|AdvancedEntry,parts:string[],address:string) {
  const {name,required,max,dates,rates}=entry;
  if (parts.length<required||parts.length>max) throw Error("금융 함수의 필수 인수와 선택 인수 개수를 확인하세요.");
  const inputs:ReturnType<typeof matrixRange>[]=[];
  const args=parts.map((part,i)=>{
    if (!part) {
      if (name==="ACCRINT"&&i===4||name==="ACCRINTM"&&i===3) return "1000";
      if (name==="ACCRINT"&&i===6&&parts.length===8) return "0";
      throw Error((i+1)+"번째 인수를 입력하세요.");
    }
    const dateStart=name==="AMORDEGRC"||name==="AMORLINC"?1:0;
    if (i>=dateStart&&i<dateStart+dates&&part.startsWith('"')) return bondDate(part);
    if (name==="IRR"&&i===0) {
      const range=matrixRange(part.toUpperCase());
      if (range.rows*range.cols>4096) throw Error("현금흐름은 4,096셀까지 지원합니다.");
      inputs.push(range);
      return part.toUpperCase();
    }
    const token=part.toUpperCase();
    if (name==="ACCRINT"&&i===7&&(token==="TRUE"||token==="FALSE")) return token;
    if (numericLiteral(rates.some(index=>index===i)?token.replace(/%$/,""):token)) return token;
    point(token);
    inputs.push(matrixRange(token));
    return token;
  });
  // Excel rejects a three-argument ACCRINTM in a saved worksheet.
  if (name==="ACCRINTM"&&args.length===3) args.push("1000");
  const formula=entry.arity==="advanced"?advancedFormula(entry.name,args):
    entry.arity==="coupon"?couponFormula(entry.name,args):bondFormula(entry.name,args);
  if (formula.length>8191) throw Error("수식이 너무 깁니다.");
  return gridPlan(formula,address,1,1,inputs,()=>formula);
}

// Fractional first coupons on actual/360 and actual/365 use the nominal
// period only for the stub. Whole quasi-coupons each contribute one.
function oddFirst(args:string[],direct:string,solve:boolean) {
  const [settle,maturity,issue,first,rate,value,redemption,freq,basis="0"]=args;
  const periods=(start:string)=>
    `COUPNUM(${start},_first,_freq,1)-1+(COUPNCD(${start},_first,_freq,1)-${start})/_days`;
  const price=(y:string)=>
    `((_coupon*_term-PV(${y},_count,_coupon,_redemption))/(1+${y})^_left-_accrued)`;
  // Start from the engine's yield. Use the same price formula to estimate
  // the slope and refine the yield when that estimate misses the price.
  const steps=Array.from({length:4},(_,i)=>
    `_rate${i+1},LET(_r,_rate${i},_p,${price("_r")},`+
    `IF(ABS(_p-_target)<1E-12,_r,_r-(_p-_target)*1E-6/(${price("_r+1E-6")}-_p)))`);
  const result=solve
    ? `LET(_target,${value},_rate0,_native/_freq,IF(ABS(${price("_rate0")}-_target)<1E-7,`+
      `_native,LET(${steps.join(",")},_rate4*_freq)))`
    : price(`${value}/_freq`);
  return `LET(_native,${direct},IF(ISERROR(_native),_native,`+
    `LET(_settle,INT(${settle}),_end,INT(${maturity}),_issue,INT(${issue}),_first,INT(${first}),`+
    `_freq,TRUNC(${freq}),_basis,TRUNC(${basis}),_actual,OR(_basis=2,_basis=3),_days,IF(_basis=3,365,360)/_freq,`+
    `_regular,IF(_actual,_first-_issue=_days,_issue=COUPPCD(_first-1,_first,_freq,1)),`+
    `IF(OR(_regular,COUPPCD(_first,_end,_freq,1)<>_first),SQRT(-1),`+
    `IF(AND(_actual,_first-_issue>_days),LET(_count,COUPNUM(_first,_end,_freq,1),_coupon,100*${rate}/_freq,`+
    `_redemption,${redemption},_term,${periods("_issue")},_left,${periods("_settle")},`+
    `_accrued,_coupon*(_settle-_issue)/_days,${result}),_native)))))`;
}

// Count complete periods forward from the last payment. EDATE keeps the
// original day where possible and clips it for shorter months.
function oddLast(args:string[],direct:string,solve:boolean) {
  const [settle,maturity,last,rate,value,redemption,freq,basis="0"]=args;
  const days=(a:string,b:string)=>
    `IF(_basis=0,ROUND(360*${bondYear(a,b,"0")},0),IF(_basis=4,DAYS360(${a},${b},TRUE),${b}-${a}))`;
  const shift=(n:string)=>`IF(${n}=0,_last,EDATE(_first,(${n}-1)*_step))`;
  const segment=(target:string,prefix:string)=>{
    const n="_"+prefix+"n",a="_"+prefix+"a",b="_"+prefix+"b";
    const months=`(YEAR(${target})-YEAR(_last))*12+MONTH(${target})-MONTH(_last)`;
    return `_guess${prefix},INT((${months})/_step),`+
      `${n},_guess${prefix}-IF(${shift("_guess"+prefix)}>${target},1,0),`+
      `${a},${shift(n)},${b},${shift("("+n+"+1)")},_${prefix}len,${days(a,b)},`;
  };
  const valueFormula=solve
    ? `((_redemption+_coupon*_term)/(${value}+_coupon*_elapsed)-1)*_freq/_left`
    : `(_redemption+_coupon*_term)/(1+${value}*_left/_freq)-_coupon*_elapsed`;
  return `LET(_native,${direct},IF(ISERROR(_native),_native,`+
    `LET(_settle,INT(${settle}),_end,INT(${maturity}),_last,INT(${last}),_freq,TRUNC(${freq}),`+
    `_basis,TRUNC(${basis}),_step,12/_freq,_first,EDATE(_last,_step),_coupon,100*${rate}/_freq,_redemption,${redemption},`+
    segment("_settle","s")+segment("_end","m")+
    `_elapsed,_sn+${days("_sa","_settle")}/_slen,_tail,${days("_ma","_end")}/_mlen,`+
    `_term,_mn+IF(AND(_basis=0,DAY(_end)=31,DAY(_ma)<30),_tail-1/_mlen,_tail),`+
    `_left,IF(_sn=_mn,${days("_settle","_end")}/_slen,`+
    `${days("_settle","_sb")}/_slen+_mn-_sn-1+_tail),${valueFormula})))`;
}

// The first charge is prorated. Excel rounds the first declining-balance
// charge, then carries the unrounded balance into the remaining periods.
function amortization(args:string[],direct:string,declining:boolean) {
  const [cost,purchase,end,salvage,period,rate,basis="0"]=args;
  const common=`LET(_native,${direct},_cost,${cost},_start,INT(${purchase}),_end,INT(${end}),`+
    `_salvage,${salvage},_period,TRUNC(${period}),_rate,${rate},_basis,TRUNC(${basis}),`;
  const invalid="OR(_cost<=0,_start<0,_start>_end,_salvage<0,_salvage>_cost,_period<0,"+
    "_rate<=0,_basis<0,_basis=2,_basis>4"+(declining?",_rate>=0.5":"")+")";
  const first=`_years,IF(_start=_end,1,IF(_basis=0,${bondYear("_start","_end","0")},`+
    `YEARFRAC(IF(AND(OR(_basis=1,_basis=3),MONTH(_start)=2,DAY(_start)=29),_start-1,_start),_end,_basis))),`+
    "_limit,_cost-_salvage,";
  const linear="_charge,_cost*_rate,_initial,MIN(_limit,_charge*_years),"+
    "IF(_period=0,_initial,MAX(0,MIN(_charge,_limit-_initial-(_period-1)*_charge)))";
  const accelerated="_life,ROUNDUP(1/_rate,0),_factor,_rate*IF(_life<=4,1.5,IF(_life<=6,2,2.5)),"+
    "_initial,MIN(_limit,ROUND(ROUND(_cost*_factor*_years,10),0)),_split,MAX(1,_life-2-IF(_start=_end,1,0)),"+
    "_balance,(_cost-_initial)*(1-_factor)^MAX(0,MIN(_period,_split)-1),"+
    "_amount,IF(_period<_split,_balance*_factor,_balance/2),"+
    "IF(_period=0,_initial,IF(OR(_limit=0,_period>_split+1,AND(_period>1,"+
    "IF(_period>_split,_balance/2,_balance)<_salvage)),0,ROUND(_amount,0)))";
  return common+`IF(AND(ISERROR(_native),IFERROR(ERROR.TYPE(_native),0)<>6),_native,`+
    `IF(${invalid},SQRT(-1),LET(${first}${declining?accelerated:linear}))))`;
}

function advancedFormula(name:AdvancedEntry["name"],args:string[]) {
  const direct=name+"("+args.join(",")+")";
  switch (name) {
    case "ODDFPRICE": case "ODDFYIELD": return oddFirst(args,direct,name==="ODDFYIELD");
    case "ODDLPRICE": case "ODDLYIELD": return oddLast(args,direct,name==="ODDLYIELD");
    case "AMORDEGRC": case "AMORLINC": return amortization(args,direct,name==="AMORDEGRC");
    case "DISC": return bondFormula(name,args);
    case "IRR": return `IF(ISERROR(SUM(${args[0]})),VALUE("IRR"),${direct})`;
    default: return direct;
  }
}

function couponFormula(name:typeof couponFunctions[number]["name"],args:string[]) {
  const direct=name+"("+args.join(",")+")";
  if (name==="COUPNUM"||name==="COUPPCD"||name==="COUPNCD") return direct;
  const [start,end,rate,value,redemption]=args;
  if (name==="TBILLEQ") {
    // A full leap year has two complete half-year compounding periods.
    return `LET(_native,${direct},IF(ISERROR(_native),_native,IF(INT(${end})-INT(${start})=366,`+
      `2*(SQRT(360/(360-366*${rate}))-1),_native)))`;
  }
  const index=name==="YIELD"?5:name==="DURATION"||name==="MDURATION"?4:2;
  const schedule="_settle,_maturity,_freq,_basis";
  const prefix=`LET(_native,${direct},_settle,INT(${start}),_maturity,INT(${end}),`+
    `_freq,TRUNC(${args[index]}),_basis,TRUNC(${args[index+1]??"0"}),`+
    `IF(ISERROR(_native),_native,LET(_prev,COUPPCD(${schedule}),_next,COUPNCD(${schedule}),`;
  const elapsed=`IF(_basis=0,ROUND(360*${bondYear("_prev","_settle","0")},0),COUPDAYBS(${schedule}))`;
  if (name==="COUPDAYBS") return prefix+elapsed+")))";
  // For February schedules the displayed payment date may have been
  // shifted to month-end. Anchor regular periods to the maturity day.
  if (name==="COUPDAYS") return prefix+
    "IF(AND(_basis=1,OR(AND(MONTH(_maturity)=2,DAY(_maturity)=28),DAY(_maturity)=30)),"+
    "LET(_step,12/_freq,_anchor,EDATE(_maturity,-_step*COUPNUM(_settle,_maturity,_freq,1)),"+
    "IF(MONTH(_prev)=2,EDATE(_prev,_step)-_prev,"+
    "IF(AND(MONTH(_next)=2,_freq>1),_next-IF(DAY(_next)=29,EDATE(_next,-_step),EOMONTH(_next,-_step)),"+
    "EDATE(_anchor,_step)-_anchor))),_native))))";
  if (name==="COUPDAYSNC") return prefix+
    `IF(_basis=0,360/_freq-${elapsed},IF(_basis=4,DAYS360(_settle,_next,TRUE),_native)))))`;

  // Price cash flows from a full coupon date, then subtract accrued time.
  const fraction=`_elapsed,${elapsed},_frac,_elapsed/COUPDAYS(${schedule}),`;
  if (name==="DURATION"||name==="MDURATION") {
    const duration=`(DURATION(_prev,_maturity,${rate},${value},_freq,0)-_frac/_freq)`;
    return prefix+fraction+duration+(name==="MDURATION"?`/(1+${value}/_freq)`:"") + ")))";
  }
  // In the final period, actual-day bases use the true interval. The
  // denominator for 30/360 is measured independently of accrued interest.
  const last=`LET(_period,IF(OR(_basis=0,_basis=4),360/_freq,_maturity-_prev),`+
    `_remaining,IF(OR(_basis=0,_basis=4),DAYS360(_settle,_maturity,TRUE),_maturity-_settle),`+
    `((_redemption+_coupon)/(_price+_coupon*_elapsed/_period)-1)*_freq*_period/_remaining)`;
  return prefix+fraction+`_count,COUPNUM(${schedule}),_coupon,100*${rate}/_freq,_price,${value},_redemption,${redemption},`+
    `IF(_count=1,${last},IF(OR(_basis=2,_basis=3),IF(_elapsed=0,`+
    `YIELD(_settle,_maturity,${rate},_price,_redemption,_freq,1),${couponYield()}),_native)))))`;
}

// Newton steps invert the dirty price for actual/360 and actual/365.
// Use the native estimate as the starting point and retain live references.
function couponYield() {
  const steps=Array.from({length:5},(_,i)=>
    `_r${i+1},LET(_r,_r${i},_factor,1+_r,_cash,-PV(_r,_count,_coupon,_redemption),`+
    `_slope,IF(_r=0,-_count*(_redemption+_coupon*(_count+1)/2),`+
    `(_coupon/_r-_redemption)*_count*_factor^(-_count-1)-_coupon*(1-_factor^(-_count))/_r^2),`+
    `_r-(_cash-_dirty/_factor^_frac)/(_slope+_frac*_cash/_factor))`);
  return "LET(_dirty,_price+_coupon*_frac,_r0,_native/_freq,"+steps.join(",")+",_r5*_freq)";
}

function accruedFormula(args:string[],direct:string) {
  const [issue,first,settle,rate,par,freq,basis="0",method="TRUE"]=args;
  // Work back from the first interest date, retaining the end-of-month
  // convention. An exact coupon date closes the preceding period.
  const shift=(n:string)=>`IF(_eom,EOMONTH(_first,${n}),EDATE(_first,${n}))`;
  const days=(a:string,b:string)=>
    `IF(_basis=0,360*${bondYear(a,b,"0")},IF(_basis=4,DAYS360(${a},${b},TRUE),${b}-${a}))`;
  const length=(a:string,b:string)=>`IF(_basis=1,${b}-${a},IF(_basis=3,365,360)/_freq)`;
  return `LET(_native,${direct},_issue,INT(${issue}),_first,INT(${first}),_settle,INT(${settle}),`+
    `_basis,TRUNC(${basis}),_freq,TRUNC(${freq}),_full,${method},`+
    `IF(OR(ISERROR(_native),_first<=_issue),_native,LET(_step,12/_freq,_eom,_first=EOMONTH(_first,0),`+
    `_prev,${shift("-_step")},_months,12*(YEAR(_settle)-YEAR(_first))+MONTH(_settle)-MONTH(_first),`+
    `_offset,INT(_months/_step)*_step,_candidate,${shift("_offset")},`+
    `_anchor,IF(AND(_full,_settle>_first),IF(_candidate<_settle,_candidate,${shift("_offset-_step")}),_prev),`+
    `_start,MAX(_issue,_anchor),_tail,IF(_settle>=_start,${days("_start","_settle")},-${days("_settle","_start")}),`+
    `_prior,IF(_anchor<=_issue,0,LET(_before,COUPPCD(_issue,_anchor,_freq,0),_after,COUPNCD(_issue,_anchor,_freq,0),`+
    `_whole,IF(_full,COUPNUM(_issue,_anchor,_freq,0),0),`+
    `_stub,IF(_issue=_before,0,${days("_issue","_after")}/IF(_basis=4,DAYS360(_before,_after,TRUE),${length("_before","_after")})),`+
    `_whole-IF(AND(_full,_issue<>_before),1,0)+_stub)),`+
    `${par}*${rate}/_freq*(_prior+_tail/${length("_prev","_first")}))))`;
}

// In US 30/360 Excel counts the 31st after a February month-end.
// Reuse the YEARFRAC correction without changing other day-count bases.
function bondYear(from:string,to:string,basis:string) {
  return yearFraction([from,to,basis],`YEARFRAC(${from},${to},${basis})`);
}

function bondFormula(name:BondEntry["name"],args:string[]) {
  const direct=name+"("+args.join(",")+")";
  const [start,end,x,y,z,freq]=args;
  if (name==="ACCRINT") return accruedFormula(args,direct);
  if (name==="PRICE") {
    const basis=args[6]??"0";
    // At the last coupon use simple discounting. For actual/360 and
    // actual/365 use the unearned part of the standard coupon period.
    const schedule="_settle,_maturity,_freq,_basis";
    return `LET(_native,${direct},_settle,INT(${start}),_maturity,INT(${end}),_freq,TRUNC(${freq}),_basis,TRUNC(${basis}),`+
      `IF(ISERROR(_native),_native,LET(_count,COUPNUM(${schedule}),`+
      `IF(OR(_count=1,_basis=2,_basis=3),LET(_coupon,100*${x}/_freq,_yield,${y}/_freq,`+
      `_prev,COUPPCD(${schedule}),_fraction,IF(_basis=0,${bondYear("_prev","_settle","0")}*_freq,`+
      `COUPDAYBS(${schedule})/COUPDAYS(${schedule})),`+
      `IF(_count=1,(${z}+_coupon)/(1+_yield*(1-_fraction)),`+
      `-PV(_yield,_count,_coupon,${z})*(1+_yield)^_fraction)-_coupon*_fraction),_native))))`;
  }
  if (name==="PRICEMAT"||name==="YIELDMAT") {
    // Use one year length for all three intervals, derived from the issue
    // and settlement dates. Subtract accrued time from the full term.
    const basis=args[5]??"0";
    const value=name==="PRICEMAT"
      ? `100*(1+${y}*_term)/(1+${z}*_left)-100*${y}*_elapsed`
      : `((1+${y}*_term)/(${z}/100+${y}*_elapsed)-1)/_left`;
    return `LET(_native,${direct},_settle,INT(${start}),_maturity,INT(${end}),_issue,INT(${x}),_basis,TRUNC(${basis}),`+
      `IF(OR(ISERROR(_native),_issue>=_settle,_basis>1),_native,`+
      `LET(_elapsed,${bondYear("_issue","_settle","_basis")},`+
      `_term,IF(_basis=1,_elapsed*(_maturity-_issue)/(_settle-_issue),${bondYear("_issue","_maturity","0")}),`+
      `_left,_term-_elapsed,IF(_left>0,${value},_native))))`;
  }
  const basis=args[4]??"0";
  if (name==="ACCRINTM"||Number.isNaN(Number(basis))||Math.trunc(Number(basis))===0) {
    const fraction=bondYear("_start","_end","0");
    const adjusted={
      ACCRINTM:`${x}*${y}*_years`,
      DISC:`(1-${x}/${y})/_years`,
      INTRATE:`(${y}/${x}-1)/_years`,
      PRICEDISC:`${y}*(1-${x}*_years)`,
      RECEIVED:`${x}/(1-${y}*_years)`,
      YIELDDISC:`(${y}/${x}-1)/_years`,
    }[name];
    const equal=name==="ACCRINTM"
      ? `IF(AND(_start=_end,_start>0,${x}>0,${y}>0,_basis>=0,_basis<=4),0,_native)` : "_native";
    return `LET(_native,${direct},_start,INT(${start}),_end,INT(${end}),_basis,TRUNC(${basis}),`+
      `IF(AND(ISNUMBER(_native),_basis=0,MONTH(_start)=2,_start=EOMONTH(_start,0),DAY(_end)=31),`+
      `LET(_years,${fraction},${adjusted}),${equal}))`;
  }
  return direct;
}

function financialPlan(entry:typeof repaymentFunctions[number]|typeof discountFunctions[number],parts:string[],address:string) {
  const {name,required}=entry;
  const payment=name==="IPMT"||name==="PPMT";
  const max=entry.arity==="discount"?entry.max:payment?6:required;
  if (parts.length<required||parts.length>max)
    throw Error("금융 함수의 필수 인수와 선택 인수 개수를 확인하세요.");
  const inputs:ReturnType<typeof matrixRange>[]=[];
  const args=parts.map((part,i)=>{
    if (!part&&payment&&i===4&&parts.length===6) return "";
    if (!part&&name==="VDB"&&i===5&&parts.length===7) return "0";
    if (!part) throw Error((i+1)+"번째 인수를 입력하세요.");
    const token=part.toUpperCase();
    if (entry.arity==="discount") {
      const series=name==="XNPV"&&i>0||name==="XIRR"&&i<2||name==="MIRR"&&i===0;
      const percent=name==="XNPV"&&i===0||name==="XIRR"&&i===2||name==="MIRR"&&i>0;
      if (name==="VDB"&&i===6&&(token==="TRUE"||token==="FALSE")) return token;
      if (!series&&numericLiteral(percent?token.replace(/%$/,""):token)) return token;
      if (!series) point(token);
      const range=matrixRange(token);
      if (range.rows*range.cols>4096) throw Error("현금흐름과 날짜는 범위별로 4,096셀까지 지원합니다.");
      inputs.push(range);
      return token;
    }
    if (i===5&&(token==="TRUE"||token==="FALSE")) return token;
    const schedule=name==="FVSCHEDULE"&&i===1;
    const rate=i===0&&name!=="RRI"&&name!=="FVSCHEDULE";
    // Allow a simple annual-to-period conversion, never arbitrary expressions.
    const split=rate&&name!=="EFFECT"&&name!=="NOMINAL"?token.split("/"):[token];
    if (split.length>2||split.length===2&&!/^[1-9]\d{0,14}$/.test(split[1]))
      throw Error("이율은 1% 또는 12%/12처럼 양의 정수로 나누어 입력하세요.");
    const value=split[0];
    if (numericLiteral(rate||schedule?value.replace(/%$/,""):value)) return token;
    if (!schedule) point(value);
    const range=matrixRange(value);
    if (range.rows*range.cols>4096) throw Error("이율 범위는 4,096셀까지 지원합니다.");
    inputs.push(range);
    return token;
  });
  const formula=entry.arity==="discount"?discountFormula(entry.name,args):compatibleFormula(name,args);
  if (formula.length>8191) throw Error("수식이 너무 깁니다.");
  return gridPlan(formula,address,1,1,inputs,()=>formula);
}

function forecastGrid(name:string,parts:string[],address:string) {
  const args=parts.map(s=>s.toUpperCase());
  if (!args[0]||args.length>4||!args[args.length-1]) throw Error("범위와 선택 인수를 확인하세요.");
  const source=name+"("+args.join(",")+")";
  const y=arrayInput(args[0]),inputs=[y];
  const index=(r:number,c:number)=>"INDEX("+source+","+(r+1)+","+(c+1)+")";
  if (name==="FREQUENCY") {
    if (args.length!==2) throw Error("데이터 범위와 구간 상한 범위를 입력하세요.");
    const bins=arrayInput(args[1]);
    return gridPlan(source,address,bins.rows*bins.cols+1,1,[y,bins],index);
  }
  if (y.rows>1&&y.cols>1) throw Error("관측 y는 한 행 또는 한 열로 입력하세요.");
  const vertical=y.cols===1,count=y.rows*y.cols;
  const variables=(input:typeof y)=>vertical?input.cols:input.rows;
  const x=args[1]?arrayInput(args[1]):y;
  if ((vertical?x.rows:x.cols)!==count) throw Error("관측 x와 y의 표본 수와 방향을 맞추세요.");
  if (args[1]) inputs.push(x);
  const width=variables(x);
  if (width>16) throw Error("독립 변수는 최대 16개입니다.");
  let rows=y.rows,cols=y.cols;
  if (name==="LINEST"||name==="LOGEST") {
    if (args[2]) flag(args[2]);
    rows=flag(args[3])?5:1;
    cols=width+1;
  } else {
    if (args[3]) flag(args[3]);
    if (args[2]) {
      const next=numericLiteral(args[2])?null:arrayInput(args[2]);
      if (next) inputs.push(next);
      if (width>1&&(!next||variables(next)!==width)) throw Error("새 x의 독립 변수 개수를 맞추세요.");
      rows=next&&(width===1||vertical)?next.rows:1;
      cols=next&&(width===1||!vertical)?next.cols:1;
    }
  }
  return gridPlan(source,address,rows,cols,inputs,index);
}

function etsArguments(name:string,parts:string[]) {
  const args=parts.map(s=>s.toUpperCase());
  const season=name.endsWith(".SEASONALITY"),stat=name.endsWith(".STAT"),conf=name.endsWith(".CONFINT");
  const first=season||stat?0:1,min=season?2:3,max=season?4:conf?7:6;
  if (args.length<min||args.length>max||args.slice(0,min).some(s=>!s)||!args[args.length-1])
    throw Error("시계열의 필수 인수와 선택 인수 순서를 확인하세요.");
  const values=arrayInput(args[first]),timeline=arrayInput(args[first+1]);
  if (values.rows!==timeline.rows||values.cols!==timeline.cols||values.rows>1&&values.cols>1)
    throw Error("값과 시간축은 같은 크기의 한 행 또는 한 열로 입력하세요.");
  const refs=new Map([[first,values],[first+1,timeline]]);
  args.forEach((token,i)=>{
    if (!token||refs.has(i)) return;
    if (numericLiteral(conf&&i===3?token.replace(/%$/,""):token)) return;
    point(token);
    refs.set(i,arrayInput(token));
  });
  return {args,refs,first,stat,season,conf};
}

// Preview data is kept out of the formula. Excel can recalculate the original
// function with its own optimizer when any source cell changes.
export async function readEtsInputs(api:Api,dest:Destination,entry:Entry,raw:string) {
  if (entry.arity!=="ets"||raw.length>8190) throw Error("시계열 인수를 확인하세요.");
  const {args,refs,first,stat,season,conf}=etsArguments(entry.name,splitArguments(raw));
  const ranges=Array.from(refs.values(),input=>({...dest.target,range:{kind:"a1" as const,a1:input.ref.replaceAll("$","")}}));
  const read=await api.readCells({ranges});
  if (!read.ok||read.version!==dest.version) throw Error("통합 문서가 변경되었습니다. 셀을 다시 선택하세요.");
  const numbers=args.map(s=>s.endsWith("%")?Number(s.slice(0,-1))/100:Number(s));
  const data=Array.from(refs,([index,input],i)=>{
    const cells=read.ranges[i]?.cells.flat();
    if (!cells||cells.length!==input.rows*input.cols) throw Error("입력 범위 전체를 확인할 수 없습니다.");
    const values=cells.map(({value})=>{
      if (value.kind!=="number") throw Error("숫자와 날짜 일련번호로 입력한 자료만 미리 볼 수 있습니다.");
      return value.value;
    });
    numbers[index]=values[0];
    return values;
  });
  const option=(i:number,fallback:number)=>args[i]?numbers[i]:fallback;
  const period=conf?4:3,fill=season?2:period+1;
  return {values:data[0],times:data[1],target:first?numbers[0]:undefined,stat:stat?numbers[2]:undefined,
    confidence:conf?option(3,0.95):undefined,period:season?1:option(period,1),fill:option(fill,1),aggregate:option(fill+1,1)};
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

// This engine returns only the first cell of a spill. Plan every output
// before writing and supply scalar fallbacks for Excel builds lacking the function.
type VersionEntry=typeof versionFunctions[number];
type SummaryEntry=Extract<VersionEntry,{arity:"summaryGrid"}>;
type SummaryValues={columns:(number|string)[][]};
export type FormulaPreview=CellKinds|number|SummaryValues;

function summaryInputs(entry:SummaryEntry,args:string[]) {
  const size=entry.name==="GROUPBY"?2:3;
  const agg=args[size]?.toUpperCase();
  const options=args.slice(size+1).join(",");
  if (!["SUM","COUNT","AVERAGE"].includes(agg)||options!==(size===2?"0,0":"0,0,,0"))
    throw Error("SUM, COUNT, AVERAGE 중 하나와 예시의 머리글·합계 옵션을 사용하세요.");
  const inputs=args.slice(0,size).map(arrayInput);
  if (inputs.some(v=>v.cols!==1||v.rows!==inputs[0].rows)||inputs[0].rows>256)
    throw Error("행 수가 같은 단일 열 범위를 256행 이내로 입력하세요.");
  return {agg,inputs,options};
}

export async function readFormulaPreview(api:Api,dest:Destination,entry:Entry,range:string) {
  if (entry.arity!=="summaryGrid") return readArrayKinds(api,dest,range);
  const {inputs}=summaryInputs(entry,splitArguments(range));
  const ranges=inputs.map(({ref})=>({...dest.target,range:{kind:"a1" as const,a1:ref.replaceAll("$","")}}));
  const read=await api.readCells({ranges});
  if (!read.ok||read.version!==dest.version) throw Error("통합 문서가 변경되었습니다. 셀을 다시 선택하세요.");
  const columns=inputs.map(({rows},i)=>{
    const cells=read.ranges[i]?.cells;
    if (cells?.length!==rows||cells.some(row=>row.length!==1)) throw Error("범위를 모두 읽을 수 없습니다.");
    return cells.map(([{value}])=>{
      if (value.kind==="number") return value.value;
      if (i===inputs.length-1) throw Error("집계할 값은 숫자만 입력하세요.");
      if (value.kind==="text"&&value.value.length&&value.value.length<=250&&!/[?*~]|^[<>=]/.test(value.value)) return value.value;
      throw Error("키에는 빈칸과 조건 기호가 없는 텍스트 또는 숫자를 입력하세요.");
    });
  });
  return {columns};
}

function summaryPlan(entry:SummaryEntry,args:string[],address:string,preview?:FormulaPreview) {
  const {agg,inputs,options}=summaryInputs(entry,args);
  const pivot=entry.name==="PIVOTBY";
  if (!preview||typeof preview==="number"||!("columns" in preview)) throw Error("집계 범위를 확인하세요.");
  const keys=(i:number)=>{
    const data=preview.columns[i];
    if (!data||data.length!==inputs[i].rows||data.some(v=>typeof v!==typeof data[0]))
      throw Error("각 키 열은 같은 형식의 값으로 입력하세요.");
    const unique=new Map<string|number,string>();
    data.forEach((v,r)=>{
      const key=typeof v==="string"?v.toUpperCase():v;
      if (!unique.has(key)) unique.set(key,inputs[i].cell(r,0));
    });
    return [...unique.keys()].sort((a,b)=>a<b?-1:a>b?1:0).map(k=>unique.get(k)!);
  };
  const rows=keys(0),cols=pivot?keys(1):[];
  const values=inputs[inputs.length-1].ref;
  const source=entry.name+"("+inputs.map(v=>v.ref).join(",")+","+agg+","+options+")";
  const height=rows.length+Number(pivot),width=pivot?cols.length+1:2;
  return gridPlan(source,address,height,width,inputs,(r,c)=>{
    const row=rows[r-Number(pivot)],col=cols[c-1];
    let fallback:string;
    if (pivot&&!r) fallback=c?col:'""';
    else if (!c) fallback=row;
    else {
      const conditions=inputs[0].ref+","+row+(pivot?","+inputs[1].ref+","+col:"");
      const count="COUNTIFS("+conditions+")";
      const result=agg==="COUNT"?count:agg+"IFS("+values+","+conditions+")";
      fallback=pivot?'IF('+count+'=0,"",'+result+')':result;
    }
    return "IFERROR(INDEX("+source+","+(r+1)+","+(c+1)+"),"+fallback+")";
  });
}

function trimPlan(args:string[],address:string,kinds?:CellKinds) {
  if (args.length>3||args.slice(1).some(a=>a!==""&&!/^[0-3]$/.test(a)))
    throw Error("행과 열의 정리 방향은 0부터 3까지입니다.");
  const input=arrayInput(args[0]);
  if (!kinds||kinds.length!==input.rows||kinds.some(row=>row.length!==input.cols))
    throw Error("입력 범위를 확인하세요.");
  const rows=Number(args[1]||3),cols=Number(args[2]||3);
  let top=input.rows,left=input.cols,bottom=-1,right=-1;
  kinds.forEach((row,r)=>row.forEach((kind,c)=>{
    if (kind==="empty") return;
    top=Math.min(top,r);bottom=Math.max(bottom,r);
    left=Math.min(left,c);right=Math.max(right,c);
  }));
  if (bottom<0&&(rows||cols)) throw Error("빈 범위는 정리할 수 없습니다.");
  if (!(rows&1)) top=0;
  if (!(rows&2)) bottom=input.rows-1;
  if (!(cols&1)) left=0;
  if (!(cols&2)) right=input.cols-1;
  const source="TRIMRANGE("+input.ref+","+rows+","+cols+")";
  return gridPlan(source,address,bottom-top+1,right-left+1,[input],(r,c)=>
    "IFERROR(INDEX("+source+","+(r+1)+","+(c+1)+"),"+input.cell(top+r,left+c)+")");
}

function versionScalar(entry:Extract<VersionEntry,{arity:"encode"|"connectionError"}>,raw:string,address:string) {
  const token=raw.trim();
  const inputs:ReturnType<typeof arrayInput>[]=[];
  if (entry.arity==="connectionError") point(token.toUpperCase());
  const arg=arrayPadding(token,inputs);
  if (inputs.some(({a})=>a.row===point(address).row&&a.col===point(address).col))
    throw Error("직접 순환 참조입니다.");
  // The Windows reference build escapes tilde, whereas WASM leaves it intact.
  return scalarPlan(entry.arity==="encode"?'SUBSTITUTE(ENCODEURL('+arg+'),"~","%7E")':"ISERROR("+arg+")",address);
}

export function arrayReadRange(entry:Entry,raw:string) {
  if (entry.arity==="summaryGrid") return raw||null;
  if (entry.arity==="trimGrid") {
    try {return arrayInput(splitArguments(raw)[0]).ref.replaceAll("$","");}
    catch {return null;}
  }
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

function databasePlan(name:string,parts:string[],address:string) {
  if (parts.length!==3) throw Error("데이터 범위, 필드, 조건 범위를 순서대로 입력하세요.");
  const database=parts[0].toUpperCase(),criteria=parts[2].toUpperCase();
  const inputs=[matrixRange(database),matrixRange(criteria)];
  for (const input of inputs) {
    if (input.rows<2) throw Error("범위에는 열 제목과 그 아래 한 행 이상이 필요합니다.");
    if (input.rows*input.cols>100000) throw Error("각 범위는 100,000셀 이내로 입력하세요.");
  }
  let field=parts[1];
  if (!field) {
    if (name!=="DCOUNT"&&name!=="DCOUNTA") throw Error("집계할 필드를 입력하세요.");
  } else if (field.startsWith('"')) {
    if (!/^"(?:[^"]|"")+"$/.test(field)||field.slice(1,-1).replaceAll('""','"').length>255)
      throw Error("필드 이름은 큰따옴표로 감싸고 1~255자로 입력하세요.");
  } else if (/^\d+$/.test(field)) {
    if (field.length>5) throw Error("열 번호를 확인하세요.");
    field=String(Number(field));
  } else {
    field=field.toUpperCase();
    point(field);
    inputs.push(matrixRange(field));
  }
  const args=database+","+field+","+criteria;
  const native=name+"("+args+")";
  const formula=name==="DGET"?databaseGet(native,database,field,criteria,inputs[0]):native;
  if (formula.length>8191) throw Error("수식이 너무 깁니다.");
  return gridPlan(formula,address,1,1,inputs,()=>formula);
}

// Excel ignores empty result fields. The pinned engine counts their rows even
// for DGET. If only one value exists, find its row by counting prefixes of the
// original range. Keep references live and let Excel use its own DGET first.
function databaseGet(native:string,db:string,field:string,criteria:string,range:ReturnType<typeof matrixRange>) {
  const count=`DCOUNTA(${db},${field},${criteria})`;
  const first=db.split(":")[0];
  const prefix=`${first}:INDEX(${db},lo+step,COLUMNS(${db}))`;
  const empty=`DCOUNTA(${prefix},${field},${criteria})=0`;
  const steps=Math.ceil(Math.log2(range.rows));
  const lastEmpty=`REDUCE(1,2^(${steps}-SEQUENCE(${steps})),LAMBDA(lo,step,`+
    `IF(lo+step>ROWS(${db}),lo,IF(${empty},lo+step,lo))))`;
  const col=`IF(ISNUMBER(${field}),${field},MATCH(${field},${range.row(0)},0))`;
  const single=`INDEX(${db},1+${lastEmpty},${col})`;
  return `IF(${count}=0,VALUE("x"),IFERROR(${native},IF(${count}=1,${single},${native})))`;
}

// Restrict the gallery to local references and scalar literals. The native formula
// bar remains available for expressions, named ranges and cross-sheet references.
export function mathPlan(entry:Entry,raw:string,address:string,phonetics?:Phonetics,sourceText?:string,context?:ReferenceContext,preview?:FormulaPreview) {
  if (entry.arity==="external") {
    const reason=entry.name==="FILTERXML"?"XPath 계산을 지원하지 않아":
      entry.name==="GETPIVOTDATA"?"피벗 테이블 조회를 지원하지 않아":
      ["WEBSERVICE","IMAGE","TRANSLATE","STOCKHISTORY"].includes(entry.name)?"웹 요청을 허용하지 않아":"지원하는 연결 제공자가 없어";
    throw Error(entry.name+" · "+reason+" 이 함수를 삽입하거나 실행할 수 없습니다.");
  }
  const dest=point(address);
  const arity=entry.arity;
  if (!functions.includes(entry)||raw.length>8190) throw Error("함수와 입력 길이를 확인하세요.");
  if (entry.arity==="encode"||entry.arity==="connectionError") return versionScalar(entry,raw,address);
  if (entry.arity==="summaryGrid") return summaryPlan(entry,splitArguments(raw),address,preview);
  const kinds=preview&&typeof preview!=="number"&&!("columns" in preview)?preview:undefined;
  if (entry.arity==="trimGrid") return trimPlan(splitArguments(raw),address,kinds);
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
  if (entry.arity==="database") return databasePlan(entry.name,parts,address);
  if (entry.arity==="bond"||entry.arity==="coupon"||entry.arity==="advanced") return bondPlan(entry,parts,address);
  if (entry.arity==="repayment"||entry.arity==="discount") return financialPlan(entry,parts,address);
  if (arity==="forecastGrid") return forecastGrid(entry.name,parts,address);
  if (arity==="ets") {
    const {args,refs}=etsArguments(entry.name,parts);
    const source=entry.name+"("+args.join(",")+")";
    if (source.length>8191) throw Error("수식이 너무 깁니다.");
    return gridPlan(source,address,1,1,[...refs.values()],()=>source);
  }
  if (arity==="slice"||arity==="chooseAxis"||arity==="flatten"||arity==="wrap"||arity==="expand"||arity==="stack")
    return arrayPlan(entry,parts,address,kinds);
  if (arity==="none") {
    if (raw.trim()) throw Error("RAND에는 인수가 없습니다.");
    return scalarPlan("RAND()",address);
  }
  const businessDays=arity==="workday"||arity==="networkDays";
  const modern="modern" in entry?entry.modern:entry.name;
  const beta=arity==="distribution"&&modern.startsWith("BETA.");
  const optionalLimit=entry.name==="BINOM.DIST.RANGE"||entry.name==="PROB"||modern==="Z.TEST";
  const [min,max]=entry.arity==="engineering"||entry.arity==="bitwise"||entry.arity==="complex"||entry.arity==="bessel"?[entry.required,entry.max]:
    entry.arity==="discrete"||entry.arity==="inference"||entry.arity==="regression"?[entry.required,entry.required+(optionalLimit?1:0)]:
    entry.arity==="distribution"?[entry.required,entry.required+(beta?2:0)]:
    arity==="many"?[1,255]:
    arity==="percentRank"||arity==="rankAvg"?[2,3]:arity==="standardize"?[3,3]:arity==="address"?[2,5]:arity==="hyperlink"?[1,2]:
    businessDays?[2,4]:arity==="days360"||arity==="yearBasis"?[2,3]:arity==="week"?[1,2]:
    arity==="dateText"||arity==="timeText"||arity==="isoWeek"?[1,1]:
    arity==="byteSide"?[1,2]:arity==="byteMid"?[3,3]:arity==="byteReplace"?[4,4]:
    arity==="regexTest"?[2,3]:arity==="regexExtract"?[2,4]:arity==="regexReplace"?[3,5]:arity==="language"?[1,1]:
    arity==="side"||arity==="split"?[2,6]:arity==="findBytes"?[2,3]:
    arity==="arrayText"||arity==="valueText"?[1,2]:
    arity==="numberText"||arity==="fixed"?[1,3]:
    arity==="erf"||arity==="optional"||arity==="roman"||arity==="currency"?[1,2]:arity==="base"?[2,3]:
    ["one","positive","unit","radians","square","dimension","text","value","reference"].includes(arity)?[1,1]:[2,2];
  if (parts.some((s,i)=>!s&&!(beta&&i===min&&parts.length===max||arity==="address"&&i>=2&&i<parts.length-1||businessDays&&i===2&&parts.length===4||arity==="side"&&i>=2||arity==="split"&&i>=1||arity==="regexExtract"&&i>=2||arity==="regexReplace"&&i>=3))||parts.length<min||parts.length>max)
    throw Error(argumentHelp[arity]+"를 확인하세요.");
  if (arity==="square"||arity==="product"||arity==="dimension")
    return matrixPlan(entry.name,parts.map(s=>s.toUpperCase()),address);
  const complexRange=entry.name==="IMSUM"||entry.name==="IMPRODUCT";
  let complexCells=0;
  const dataIndex=arity==="rankAvg"?1:["percentile","percentRank","quartile","trimMean"].includes(arity)?0:-1;
  const args=parts.map((part,i)=>{
    if (!part) return businessDays?"1":"";
    const sample=entry.arity==="inference"&&i<entry.ranges||
      entry.arity==="regression"&&entry.name!=="CONFIDENCE.T"&&i>=entry.required-2;
    const rangeArg=sample||entry.name==="PROB"&&i<2;
    if ((i===dataIndex||arity==="chiTest"||rangeArg)&&!/^\$?[a-z]/i.test(part))
      throw Error((i+1)+"번째 인수는 셀 또는 범위로 입력하세요.");
    if (arity==="reference"&&!/^\$?[a-z]/i.test(part)) throw Error("PHONETIC에는 셀이나 범위를 입력하세요.");
    if (/^"(?:[^"\p{Cc}\p{Cs}\uFFFE\uFFFF]|""){0,255}"$/u.test(part)) return part;
    const token=part.toUpperCase();
    if (arity!=="reference"&&!rangeArg&&i!==dataIndex&&/^(TRUE|FALSE)$/.test(token)) return token;
    const ratio=entry.name==="BETADIST"&&i===0||modern==="CONFIDENCE.T"&&i===0||
      arity==="inference"&&i===0&&(modern.includes(".INV")||modern==="CONFIDENCE.NORM")||
      (arity==="trimMean"||arity==="percentile")&&i===1||
      (arity==="distribution"&&modern.endsWith(".INV")||modern==="CHISQ.INV.RT"||modern==="F.INV")&&i===0||
      (modern==="BINOM.DIST"||modern==="NEGBINOM.DIST")&&i===2||
      modern==="BINOM.DIST.RANGE"&&i===1||modern==="BINOM.INV"&&i>0;
    const numeric=ratio&&token.endsWith("%")?token.slice(0,-1):token;
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?$/.test(numeric)) {
      if (!Number.isFinite(Number(numeric))||numeric.split("E")[0].replace(/\D/g,"").replace(/^0+/,"").length>15)
        throw Error("숫자는 Excel의 정밀도 범위 안에서 유효 숫자 15자리까지 입력하세요.");
      return token;
    }
    const refs=token.split(":");
    if (refs.length>2||(refs.length===2&&!complexRange&&!rangeArg&&arity!=="chiTest"&&arity!=="many"&&arity!=="pair"&&arity!=="reference"&&!(arity==="arrayText"&&i===0)&&i!==dataIndex&&!(businessDays&&i===3)))
      throw Error("이 함수에는 범위 대신 개별 셀을 입력하세요.");
    const a=point(refs[0]),b=point(refs[1]??refs[0]);
    if (complexRange) {
      complexCells+=(Math.abs(a.row-b.row)+1)*(Math.abs(a.col-b.col)+1);
      if (complexCells>4096) throw Error("복소수 범위는 합계 4096셀까지 입력하세요.");
    }
    if (sample&&(Math.abs(a.row-b.row)+1)*(Math.abs(a.col-b.col)+1)>4096)
      throw Error("표본 범위는 각각 4096셀까지 입력하세요.");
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
  const formula=entry.name==="BESSELI"?besselIFormula(args):
    entry.arity==="complex"?complexFormula(entry.name,args):
    entry.arity==="bitwise"?bitwiseFormula(entry.name,args):
    entry.name==="PHONETIC"&&phonetics?.size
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
// Excel pairs cells in row order, using the observed table for degrees
// of freedom. The WASM engine requires identical shapes and rejects
// negative counts, so recompute the statistic only on native errors.
function chiTestFormula(observed:string,expected:string,direct:string) {
  const a=matrixRange(observed),b=matrixRange(expected);
  const size=a.rows*a.cols,other=b.rows*b.cols;
  if (Math.max(size,other)>4096) throw Error("관측도수와 기대도수는 각각 4096셀까지 입력하세요.");
  const blanks=[size===1?"ISBLANK("+observed+")":"",other===1?"ISBLANK("+expected+")":""].filter(Boolean);
  if (size!==other||blanks.length) {
    const count=(ref:string)=>"ROWS("+ref+")*COLUMNS("+ref+")";
    const checked=size===other?direct:"IF("+count(observed)+"<>"+count(expected)+",NA(),"+direct+")";
    return blanks.length?"IF(OR("+blanks.join(",")+"),#VALUE!,"+checked+")":checked;
  }
  const df=(a.rows-1)*(a.cols-1)||size-1;
  const column=(s:string)=>a.cols===b.cols?s:"TOCOL("+s+")";
  const pair=column("ISNUMBER("+observed+")")+"*"+column("ISNUMBER("+expected+")");
  const fallback="LET(_a,"+column(observed)+",_b,"+column(expected)+",_ok,"+pair+
    ",_sum,SUM(IF(_ok,(_a-_b)^2/_b,0)),IF(SUM(_ok)=0,IFNA("+direct+",1/0),CHISQ.DIST.RT(_sum,"+df+")))";
  const total="SUM("+observed+","+expected+")";
  // For different shapes only #N/A indicates a pairing failure. Keep
  // Excel's own calculation errors (such as a zero expected count).
  const recover=a.cols===b.cols?"IFERROR":"IFNA";
  return recover+"("+direct+",IF(ISERROR("+total+"),"+total+","+fallback+"))";
}

function probabilityFormula(args:string[],direct:string) {
  const [values,weights,lower,upper=lower]=args;
  const a=matrixRange(values),b=matrixRange(weights);
  if (Math.max(a.rows*a.cols,b.rows*b.cols)>4096)
    throw Error("값과 확률은 각각 4096셀까지 입력하세요.");
  const size=(s:string)=>"ROWS("+s+")*COLUMNS("+s+")";
  const count=(s:string)=>"COUNT("+s+")";
  // Excel checks the number of entries before inspecting cell errors.
  const mismatch=size(values)+"<>"+size(weights);
  const empty="OR("+count(values)+"=0,"+count(weights)+"=0)";
  const total="SUM("+values+","+weights+")";
  // On the reference build PROB accepts zero weights and tests the
  // total. Preserve the native result whenever it is available.
  const complete="AND("+count(values)+"="+size(values)+","+count(weights)+"="+size(weights)+
    ",ABS(SUM("+weights+")-1)<=1E-12)";
  const flat=(s:string)=>a.cols===b.cols?s:"TOCOL("+s+")";
  const x=flat(values);
  const sum="SUMPRODUCT(("+x+">="+lower+"+0)*("+x+"<="+upper+"+0)*"+flat(weights)+")";
  const fallback="IF(ISERROR("+total+"),"+total+",IF("+empty+",1/0,IF("+complete+","+sum+","+direct+")))";
  return "IF("+mismatch+",NA(),IFERROR("+direct+","+fallback+"))";
}

function hypergeometricFormula(args:string[],direct:string) {
  // In a valid population, an impossible success count has mass zero.
  // A sample of size zero has all its mass at zero.
  const [x,sample,hits,pop]=args.map(s=>"TRUNC("+s+"+0)");
  const valid=args.slice(0,4).map(s=>s+"+0>=0").concat(sample+"<="+pop,hits+"<="+pop);
  const above=x+">MIN("+sample+","+hits+")";
  const below=x+"<"+sample+"+"+hits+"-"+pop;
  const degenerate="MIN("+sample+","+hits+")=0";
  const edge="AND("+valid.join(",")+",OR("+above+","+below+","+degenerate+"))";
  const result="IF("+(args[4]??"FALSE")+",IF("+below+",0,1),IF(OR("+below+","+above+"),0,1))";
  return "IF(IFERROR("+edge+",FALSE),"+result+","+direct+")";
}

// Excel unit codes are case-sensitive. Scales use the first unit in each
// group. The third field is the exponent applied to an allowed SI prefix.
type UnitRow=readonly [symbols:string,scale:number,power?:number,offset?:number];
const unitGroups:UnitRow[][]=[
  [["g",1,1],["sg",14593.9029372064],["lbm",453.59237],["u",1.660538782e-24,1],["ozm",28.349523125],
   ["grain",0.06479891],["cwt shweight",45359.237],["uk_cwt lcwt hweight",50802.34544],
   ["stone",6350.29318],["ton",907184.74],["uk_ton LTON brton",1016046.9088]],
  [["m",1,1],["mi",1609.344],["Nmi",1852],["in",0.0254],["ft",0.3048],["yd",0.9144],
   ["ang",1e-10,1],["ell",1.143],["ly",9.4607304725808e15,1],["parsec pc",3.08567758128155e16,1],
   ["Picapt Pica",0.0254/72],["pica",0.0254/6],["survey_mi",1609.34721869444]],
  [["sec s",1,1],["mn min",60],["hr",3600],["day d",86400],["yr",31557600]],
  [["Pa p",1,1],["atm at",101325,1],["mmHg",133.322,1],["psi",6894.75729316836],["Torr",101325/760]],
  [["N",1,1],["dyn dy",1e-5,1],["lbf",4.4482216152605]],
  [["J",1,1],["e",1e-7,1],["c",4.184,1],["cal",4.1868,1],["eV ev",1.602176487e-19,1],
   ["Wh wh",3600,1],["BTU btu",1055.05585262],["flb",1.3558179483314],["HPh hh",2684519.53769617]],
  [["W w",1,1],["HP h",745.69987158227],["PS",735.49875]],
  [["T",1,1],["ga",0.0001,1]],
  [["C cel",1],["F fah",5/9,0,-32*5/9],["K kel",1,1,-273.15],["Rank",5/9,0,-273.15],["Reau",1.25]],
  [["l L lt",1,1],["tsp",0.00492892159375],["tspm",0.005],["tbs",0.01478676478125],
   ["oz",0.0295735295625],["cup",0.2365882365],["pt us_pt",0.473176473],["uk_pt",0.56826125],
   ["qt",0.946352946],["uk_qt",1.1365225],["gal",3.785411784],["uk_gal",4.54609],
   ["ang3 ang^3",1e-27,3],["barrel",158.987294928],["bushel",35.23907016688],["ft3 ft^3",28.316846592],
   ["in3 in^3",0.016387064],["ly3 ly^3",8.46786664623715e50,3],["m3 m^3",1000,3],
   ["mi3 mi^3",4168181825440.58],["yd3 yd^3",764.554857984],["Nmi3 Nmi^3",6352182208000],
   ["Picapt3 Picapt^3 Pica3 Pica^3",4.39039566186557e-8],["GRT regton",2831.6846592],["MTON",1132.67386368]],
  [["m2 m^2",1,2],["ang2 ang^2",1e-20,2],["ar",100,1],["ft2 ft^2",0.09290304],["ha",10000],
   ["in2 in^2",0.00064516],["ly2 ly^2",8.95054210748189e31,2],["Morgen",2500],["mi2 mi^2",2589988.110336],
   ["Nmi2 Nmi^2",3429904],["Picapt2 Pica2 Pica^2 Picapt^2",1.24452160493827e-7],
   ["yd2 yd^2",0.83612736],["uk_acre",4046.8564224],["us_acre",4046.87260987425]],
  [["bit",1,1],["byte",8,1]],
  [["m/s m/sec",1,1],["m/h m/hr",1/3600,1],["mph",0.44704,1],["kn",1852/3600],["admkn",0.514773333333333]],
];
const units=unitGroups.flatMap((rows,group)=>rows.flatMap(([symbols,scale,power=0,offset=0])=>
  symbols.split(" ").map(symbol=>({symbol,scale,power,offset,group}))));
const metricCodes="YZEPTGMkhedcmunpfazy";
const metricPowers=[24,21,18,15,12,9,6,3,2,1,-1,-2,-3,-6,-9,-12,-15,-18,-21,-24];
const binaryCodes="kMGTPEZY";

// Bind names and coefficients inside the saved formula when either unit
// comes from a cell. FIND is case-sensitive, unlike MATCH and VLOOKUP.
const unitNumber=(n:number)=>String(Number(n.toPrecision(15))).toUpperCase();
const unitKeys=("|"+units.map(u=>u.symbol).join("|")+"|").match(/.{1,240}/g)!.map(s=>'"'+s+'"').join("&");
const unitTable="{"+units.map(u=>[u.group,u.scale,u.power,u.offset].map(unitNumber).join(",")).join(";")+"}";

function unitLookup(side:string,token:string) {
  const key=`_${side}`,prefix=key+"prefix",row=key+"row",power=key+"power";
  return `${key},${token},`+
    `${prefix},IF(ISNUMBER(FIND("|"&${key}&"|",_keys)),"",`+
    `IF(OR(EXACT(LEFT(${key},2),"da"),EXACT(MID(${key},2,1),"i")),LEFT(${key},2),LEFT(${key},1))),`+
    `${row},LET(_word,MID(${key},LEN(${prefix})+1,255),_head,LEFT(_keys,FIND("|"&_word&"|",_keys)),`+
    `IF(ISNUMBER(FIND("|",${key})),NA(),LEN(_head)-LEN(SUBSTITUTE(_head,"|","")))),`+
    `${power},INDEX(_table,${row},3),${key}group,INDEX(_table,${row},1),`+
    `${key}offset,INDEX(_table,${row},4),${key}scale,INDEX(_table,${row},2)*`+
    `IF(${prefix}="",1,IF(${power}=0,NA(),IF(EXACT(${prefix},"da"),10,`+
    `IF(LEN(${prefix})=1,10^INDEX(_powers,1,FIND(${prefix},"${metricCodes}")),`+
    `IF(OR(EXACT(RIGHT(${key},3),"bit"),EXACT(RIGHT(${key},4),"byte")),`+
    `1024^FIND(LEFT(${prefix},1),"${binaryCodes}"),NA()))))^${power}),`;
}

function unitLiteral(code:string) {
  const exact=units.find(u=>u.symbol===code);
  if (exact) return exact;
  const binary=/^[kMGTPEZY]i(bit|byte)$/.test(code);
  const deca=code.startsWith("da");
  const base=units.find(u=>u.symbol===code.slice(binary||deca?2:1));
  const exponent=metricPowers[metricCodes.indexOf(code[0])];
  if (!base?.power||!binary&&!deca&&exponent===undefined) return;
  const multiplier=binary?1024**(binaryCodes.indexOf(code[0])+1):deca?10:10**exponent;
  return {...base,scale:base.scale*multiplier**base.power};
}

function unitFormula(args:string[],direct:string) {
  const [value,from,to]=args;
  const badType=args.filter(a=>!a.startsWith('"')&&!numericLiteral(a)).map(a=>"ISLOGICAL("+a+")");
  const guard=(formula:string)=>badType.length?`IF(OR(${badType.join(",")}),VALUE("CONVERT"),${formula})`:formula;
  if (from.startsWith('"')&&to.startsWith('"')) {
    const a=unitLiteral(literal(from)),b=unitLiteral(literal(to));
    if (!a||!b||a.group!==b.group) return guard(`LET(_native,${direct},IF(ISERROR(_native),_native,NA()))`);
    // Keep native formulas compact for the common units supported by the engine.
    const native=/^"(?:[kcmu]?m|[km]?g|in|ft|yd|mi|Nmi|sec|s|hr|mn|min|day|yr|C|F|K|cel|fah|kel|[m]?[lL])"$/;
    if (native.test(from)&&native.test(to)) return guard(direct);
    const converted=`(${value}*${unitNumber(a.scale)}+(${unitNumber(a.offset-b.offset)}))/${unitNumber(b.scale)}`;
    // The engine conflates pica and Pica and rounds the slug coefficient.
    const override=[a,b].some(u=>u.symbol==="pica"||u.symbol==="sg");
    return guard(override?`LET(_native,${direct},IF(AND(ISERROR(_native),NOT(ISNA(_native))),_native,${converted}))`
      :`IFNA(${direct},${converted})`);
  }
  // Preserve native temperature conversions, including exact zeros at
  // freezing points, when neither scale needs a compatibility fallback.
  const lookup=`LET(_keys,${unitKeys},_table,${unitTable},_powers,{${metricPowers.join(",")}},`+
    unitLookup("src",from)+unitLookup("dst",to)+
    `IF(_srcgroup<>_dstgroup,NA(),IF(AND(ISNUMBER(_native),OR(_srcoffset<>0,_dstoffset<>0)),`+
    `_native,(${value}*_srcscale+_srcoffset-_dstoffset)/_dstscale)))`;
  return guard(`LET(_native,${direct},IF(AND(ISERROR(_native),NOT(ISNA(_native))),_native,`+
    `IFERROR(${lookup},NA())))`);
}

// For large x, Excel's finite downward recurrence can differ substantially
// from the engine's I_n(x). Compute successive I_k / I_(k-1) ratios so
// that the intermediate Bessel values never have to be multiplied together.
function besselIFormula(args:string[]) {
  const [x,n]=args;
  const direct=`BESSELI(${x},${n})`;
  const order=numericLiteral(n)?Math.trunc(Number(n)):null;
  if ((numericLiteral(x)&&Math.abs(Number(x))<20)||(order!==null&&(order<2||order>12))) return direct;
  const depth=(k:number)=>2*(k+Math.floor(Math.sqrt(40*k)));
  const max=order??12;
  const ratios:string[]=[];
  const factors:string[]=[];
  // Bound the generated LET variables even for a live order cell.
  for (let k=depth(max);k>=1;k--) {
    const next=k===depth(max)?"0":"_r"+(k+1);
    const step=`_x/(${2*k}+_x*${next})`;
    ratios.push(`_r${k},`+(order===null&&k>depth(2)?`IF(_m<${k},0,${step})`:step));
    if (k<=max) factors.push(order===null&&k>2?`IF(_n>=${k},_r${k},1)`:"_r"+k);
  }
  const series=`LET(_m,2*(_n+INT(SQRT(40*_n))),${ratios.join(",")},BESSELI(_x,0)*${factors.join("*")})`;
  return `LET(_native,${direct},IF(ISERROR(_native),_native,LET(_x,${x}+0,_n,TRUNC(${n}+0),`+
    `IF(AND(ABS(_x)>=20,_n>=2,_n<=12),${series},_native))))`;
}

// The reference build loses subnormal components separately. Recreate
// the zero and error cases without replacing live references with constants.
function reciprocalBoundary(name:string,z:string) {
  const unit='IF(RIGHT(_input,1)="j","j","i")';
  const hyperbolic=name==="IMSECH"||name==="IMCSCH";
  const axis=hyperbolic?"_re":"_im";
  const clean=(part:string)=>`IF(ABS(${part})<2.2250738585072E-307/10,0,${part})`;
  const value=`${name}(_input)`;
  // Excel changes sign for non-real csch once twice the real part
  // passes the exponential limit. Preserve its result on both sides.
  const flip=name==="IMCSCH"?"AND(_im<>0,ABS(_re)>354.5)":"FALSE";
  const small=`LET(_sign,IF(${flip},-1,1),_v,${value},_x,IMREAL(_v),_y,IMAGINARY(_v),COMPLEX(_sign*${clean("_x")},_sign*${clean("_y")},${unit}))`;
  let regular=name==="IMCSCH"?`IF(${flip},IMPRODUCT(-1,${value}),${value})`:value;
  if (name==="IMCSC"||name==="IMCOT") {
    // Close to the imaginary origin the denominator may round to zero.
    const cot=name==="IMCOT";
    const denominator=cot?"(COSH(2*_im)+1)-2":"COSH(2*_im)-1";
    const numerator=cot?"-SINH(2*_im)":"-2*SINH(_im)";
    regular=`IF(AND(_re=0,ABS(_im)<0.01),LET(_d,${denominator},IF(_d=0,SQRT(-1),`+
      `COMPLEX(0,${numerator}/_d,${unit}))),${value})`;
  }
  if (name==="IMCOT") return z+regular+")";
  const zero=hyperbolic?'OR(ABS(_re)>710,AND(_re<-708,OR(SIN(_im)<0,COS(_im)<0)))':'ABS(_im)>710';
  return z+`IF(${zero},"0",IF(ABS(${axis})>707,${small},${regular})))`;
}

// Excel 16.0.20729 has different overflow cutoffs for the exponential,
// circular and hyperbolic functions. Keep ordinary literals in native form.
function transformBoundary(name:string,value:string,native:string) {
  const z=`LET(_input,${value},_re,IMREAL(_input),_im,IMAGINARY(_input),`;
  if (name==="IMSIN"||name==="IMCOS")
    return z+`IF(OR(_im>709.7,_im<-708.396418532264),SQRT(-1),${name}(_input)))`;
  if (["IMCOT","IMSEC","IMCSC","IMSECH","IMCSCH"].includes(name)) return reciprocalBoundary(name,z);
  if (name==="IMSINH"||name==="IMCOSH")
    return z+'IF(OR(AND(_im=0,ABS(_re)>709.782712893384),'+
      'AND(OR(_re>709,_re<-708),OR(SIN(_im)<0,COS(_im)<0))),SQRT(-1),'+name+'(_input)))';
  if (name!=="IMEXP") return native;
  // At the upper limit Excel caps the magnitude before projecting onto
  // each axis. At the lower limit it drops subnormal components separately.
  const unit='IF(RIGHT(_input,1)="j","j","i")';
  const projected=(scale:string)=>`COMPLEX(${scale}*COS(_im),${scale}*SIN(_im),${unit})`;
  const normal=(component:string)=>`IF(ABS(${component})<2.2250738585072E-307/10,0,${component})`;
  return z+'IF(_re>709.7,IF(_im=0,SQRT(-1),'+projected("1.79769313486231E+307*10")+'),'+
    'IF(_re<-708.396418532264,"0",IF(_re<-700,LET(_x,EXP(_re)*COS(_im),_y,EXP(_re)*SIN(_im),'+
    `COMPLEX(${normal("_x")},${normal("_y")},${unit})),IMEXP(_input)))))`;
}

function complexFormula(name:Extract<Entry,{arity:"complex"}>["name"],args:string[]) {
  const call=(values:string[])=>name+"("+values.join(",")+")";
  if (name==="COMPLEX") return call(args);

  // Excel accepts spaces around signs and before a unit, but not inside
  // a number or between a sign and a bare unit (e.g. "1 - i").
  const literal=(arg:string)=>{
    const text=arg.slice(1,-1).trim().replace(/ +/g," ");
    if (!text||/[+-] [ij]/.test(text)) return "SQRT(-1)";
    return '"'+text.replace(/ *([+-]) */g,"$1").replace(/ ([ij])$/,"$1")+'"';
  };
  let needsClean=false;
  const values=args.map((arg,index)=>{
    if (name==="IMPOWER"&&index===1) return arg;
    if (arg.startsWith('"')) return literal(arg);
    if (numericLiteral(arg)||arg==="TRUE"||arg==="FALSE") return arg;
    needsClean=true;
    return "MAP("+arg+",_clean)";
  });
  let result=call(values);
  if (name==="IMSUB"||name==="IMDIV") {
    // Unlike IMSUM and IMPRODUCT, mixed units give #NUM! here.
    const mixed=(a:string,b:string)=>/i"$/.test(a)&&/j"$/.test(b);
    const [a,b]=values;
    if (needsClean) {
      result=`LET(_lhs,${a},_rhs,${b},_units,IFERROR(RIGHT(_lhs,1)&RIGHT(_rhs,1),""),`+
        `IF(OR(_units="ij",_units="ji"),SQRT(-1),${name}(_lhs,_rhs)))`;
    } else if (mixed(a,b)||mixed(b,a)) result="IFERROR("+result+",SQRT(-1))";
  }
  const boundary=needsClean||/[Ee]|\d{3}/.test(values[0])
    ?transformBoundary(name,values[0],result):result;
  if (!needsClean&&boundary===result) return result;
  // Coerce a genuinely blank cell to zero even for IMPRODUCT. A formula
  // returning empty text instead produces #NUM!. Keep all references live.
  const clean='LAMBDA(_z,IF(ISTEXT(_z),LET(_t,TRIM(_z),'+
    'IF(OR(_t="",ISNUMBER(FIND("+ i",_t)),ISNUMBER(FIND("- i",_t)),ISNUMBER(FIND("+ j",_t)),ISNUMBER(FIND("- j",_t))),SQRT(-1),'+
    'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(_t," +","+")," -","-"),"+ ","+"),"- ","-")," i","i")," j","j"))),'+
    'IF(ISBLANK(_z),0,_z)))';
  // Excel 16.0.20729 handles references natively but lacks MAP. Only use
  // the adapter when MAP is supported, keeping the original Excel call live.
  const adapted=needsClean?`LET(_clean,${clean},${boundary})`:boundary;
  return `IF(IFERROR(MAP(1,LAMBDA(x,x)),0),${adapted},${call(args)})`;
}

function bitwiseFormula(name:typeof bitwiseFunctions[number]["name"],args:string[]) {
  const direct=name+"("+args.join(",")+")";
  if (!name.startsWith("BIT")) {
    // Excel evaluates places or the comparison threshold first. Probe it
    // with a valid first argument so errors retain their original type.
    if (args.length<2||numericLiteral(args[0])||numericLiteral(args[1])&&Number(args[1])>0) return direct;
    const probe=name+"(0,"+args[1]+")";
    return "IF(ISERROR("+probe+"),"+probe+","+direct+")";
  }

  const shift=name==="BITLSHIFT"||name==="BITRSHIFT";
  if (!shift&&args.every(numericLiteral)) return direct;
  // Coerce logicals and numeric text before the engine checks 48-bit bounds.
  const [x,y]=args.map(arg=>numericLiteral(arg)?arg:arg+"+0");
  const call=name+"(_bits,_by)";
  // Excel 16.0.20729 truncates shifts toward zero. Zero stays zero, and
  // shifting by 49..53 clears a valid operand even in the left direction.
  const result=shift
    ?`IF(_bits=0,0,IF(ISERROR(_out),_out,IF(ABS(TRUNC(_by))>48,0,IF(_out>281474976710655,SQRT(-1),_out))))`
    :"_out";
  return `LET(_bits,${x},_by,${y},_out,${call},IF(ISERROR(_bits),_bits,IF(ISERROR(_by),_by,${result})))`;
}

// A single-cell sample error or blank takes precedence over a shape
// mismatch. Wrap the second check first to preserve argument order.
function checkScalarSamples(n:string,k:string,checked:string) {
  for (const ref of [k,n]) {
    const range=matrixRange(ref);
    if (range.rows===1&&range.cols===1)
      checked=`IF(ISERROR(${ref}),${ref},IF(ISBLANK(${ref}),#VALUE!,${checked}))`;
  }
  return checked;
}

function compatibleFormula(name:Entry["name"],args:string[]) {
  const direct=name+"("+args.join(",")+")";
  if (name==="CONVERT") return unitFormula(args,direct);
  const [n,k]=args;
  const x=Number(n),y=Number(k);
  // Excel rejects logical arguments here even when supplied by a cell.
  if (name==="ERF"||name==="ERF.PRECISE"||name==="ERFC"||name==="ERFC.PRECISE") {
    const checks=args.filter(arg=>!numericLiteral(arg)).map(arg=>"ISLOGICAL("+arg+")");
    return checks.length?'IF(OR('+checks.join(",")+'),VALUE("x"),'+direct+')':direct;
  }
  // Use the reference build's log and exponential ratios near zero. Avoid
  // cancellation near -1 in the engine by using the odd symmetry of FISHER.
  if (name==="FISHER"||name==="FISHERINV") {
    if (numericLiteral(n)&&Math.abs(x)>=0.001&&(name==="FISHERINV"||x>=-0.99)) return direct;
    const ratio=name==="FISHER"?
      `LN((1+(${n}))/(1-(${n})))/2`:`(EXP(2*(${n}))-1)/(EXP(2*(${n}))+1)`;
    const regular=name==="FISHER"?`IF(${n}+0<-0.99,-FISHER(ABS(${n})),${direct})`:direct;
    return `IF(ABS(${n})<0.001,${ratio},${regular})`;
  }
  // Use Korean Windows examples as the reference profile. Retain the native
  // branch in Excel and never replace a live cell reference with a literal.
  // The pinned engine rejects negative present values even if the ratio
  // is nonnegative. Keep both references live when the cash flow changes.
  if (name==="RRI"&&!(y>0)) {
    const future=args[2];
    const normalized="RRI("+n+",ABS("+k+"),ABS("+future+"))";
    return "IF(AND("+n+">0,"+k+"=0,"+future+"=0),0,"+
      "IF(AND("+k+"<0,"+future+"<=0),"+normalized+","+direct+"))";
  }
  // Unlike IPMT and PPMT, Excel rejects a logical payment type here.
  if ((name==="CUMIPMT"||name==="CUMPRINC")&&!numericLiteral(args[5]))
    return 'IF(ISLOGICAL('+args[5]+'),VALUE("x"),'+direct+')';
  // The reference Excel build evaluates the zero-count term before
  // rejecting negative means. Preserve errors in the cumulative flag.
  if (name==="POISSON"&&!(y>=0)) {
    const zero=`AND(${n}+0>=0,${n}+0<1,${k}+0<0,ISLOGICAL(NOT(${args[2]})))`;
    return `IF(IFERROR(${zero},FALSE),EXP(-(${k})),${direct})`;
  }
  // Decimal multiples can land one floating-point step to either side
  // of an integer quotient. Keep negative multiples unchanged in both
  // directions, deferring zero divisors and other cases to CEILING.
  if (name==="CEILING"&&!(x>=0)&&!Number.isInteger(y)) {
    const q=`((${n})/(${k}))`;
    const exact=`AND(${n}+0<0,ABS(${q}-ROUND(${q},0))<=ABS(${q})*3E-16)`;
    return `IF(IFERROR(${exact},FALSE),${n}+0,${direct})`;
  }
  if (name==="T.DIST"&&args[2]!=="TRUE") {
    const density="AND(ISNUMBER("+n+"+0),"+k+"+0<1,NOT("+args[2]+"))";
    return "IF(IFERROR("+density+",FALSE),1/0,"+direct+")";
  }
  if (name==="T.INV"||name==="T.INV.2T"||name==="TINV") {
    const p=n+"+0";
    const atZero="AND("+p+"=0,TRUNC("+k+"+0)=1)";
    // The reference build extends the two-tailed inverse to (1,2)
    // using the lower quantile. Keep the native branch for valid inputs.
    const inverse=name==="T.INV.2T"||name==="TINV"
      ?"IF(IFERROR(AND("+p+">1,"+p+"<2),FALSE),T.INV(1-("+p+")/2,"+k+"),"+direct+")"
      :direct;
    return "IF(IFERROR("+atZero+",FALSE),1/0,"+inverse+")";
  }
  if (name==="T.TEST"||name==="TTEST") {
    // For paired samples Excel checks the size before reading cell errors.
    const [tails,type]=args.slice(2).map(s=>"TRUNC("+s+"+0)");
    const count=(ref:string)=>"ROWS("+ref+")*COLUMNS("+ref+")";
    const unmatched="AND("+type+"=1,OR("+tails+"=1,"+tails+"=2),"+count(n)+"<>"+count(k)+")";
    const checked="IF(IFERROR("+unmatched+",FALSE),NA(),"+direct+")";
    return name==="TTEST"?checkScalarSamples(n,k,checked):checked;
  }
  if (name==="Z.TEST"||name==="ZTEST") {
    // Scalar errors take precedence over errors in the sample. A single
    // observation is insufficient even with a supplied population sigma.
    const check=(s:string,result:string)=>"IF(ISERROR("+s+"+0),"+s+"+0,"+result+")";
    const sample="IF(AND(COUNT("+n+")=1,ISNUMBER(SUM("+n+"))),1/0,"+direct+")";
    return check(k,args[2]?check(args[2],sample):sample);
  }
  if (name==="PROB") return probabilityFormula(args,direct);
  if (name==="HYPGEOM.DIST"||name==="HYPGEOMDIST") return hypergeometricFormula(args,direct);
  if (name==="BINOM.DIST"||name==="BINOMDIST"||name==="BINOM.INV"||name==="CRITBINOM"||name==="NEGBINOM.DIST"||name==="NEGBINOMDIST") {
    const p=args[2]+"+0";
    const edge=name==="BINOM.DIST"||name==="BINOMDIST"?"AND("+n+"+0<1,"+k+"+0>=1,"+p+"=1,NOT("+args[3]+"))":
      name==="BINOM.INV"||name==="CRITBINOM"?"OR("+k+"+0=0,"+k+"+0=1,"+p+"=0)":"OR("+p+"=0,"+p+"=1)";
    return "IF(IFERROR("+edge+",FALSE),IF(ISNUMBER("+direct+"),#NUM!,"+direct+"),"+direct+")";
  }
  // Excel evaluates single-cell arguments left to right, before checking
  // array sizes. A blank scalar differs from an empty multi-cell range.
  if (name==="CHITEST"||name==="COVAR"||name==="FTEST") {
    const checked=name==="CHITEST"?chiTestFormula(n,k,direct):direct;
    return checkScalarSamples(n,k,checked);
  }
  if (name==="CHISQ.TEST") return chiTestFormula(n,k,direct);
  if ((name==="GAMMA.DIST"||name==="GAMMADIST")&&args[3]!=="TRUE") {
    const boundary="AND("+n+"+0=0,"+k+"+0=1,"+args[2]+"+0>0,NOT("+args[3]+"))";
    return "IF(IFERROR("+boundary+",FALSE),#NUM!,"+direct+")";
  }
  // Excel 16.0.20729 checks the unscaled x for beta density errors,
  // then returns zero at the actual interval endpoints. Keep references
  // live and defer invalid arguments to the original function.
  if (name==="BETA.DIST"||name==="BETA.INV"||name==="BETAINV"||name==="WEIBULL.DIST"||name==="WEIBULL") {
    const inverse=name==="BETA.INV"||name==="BETAINV";
    if (!inverse&&args[3]==="TRUE") return direct;
    const value=n+"+0",alpha=k+"+0",beta=args[2]+"+0";
    const valid=[alpha+">0",beta+">0"];
    if (!inverse) valid.push("NOT("+args[3]+")");
    const guard=(condition:string,result:string)=>
      "IF(IFERROR(AND("+valid.join(",")+","+condition+"),FALSE),"+result+","+direct+")";
    if (name==="WEIBULL.DIST"||name==="WEIBULL") return guard(value+"=0","0");
    const offset=inverse?3:4;
    const low=(args[offset]||"0")+"+0",high=(args[offset+1]||"1")+"+0";
    valid.push(high+">"+low);
    if (inverse) return guard("OR("+value+"=0,"+value+"=1)","#NUM!");
    const invalid="OR(AND("+value+"=0,"+alpha+"<=1),AND("+value+"=1,"+beta+"<=1))";
    const edge="OR("+value+"="+low+","+value+"="+high+")";
    return guard("OR("+invalid+","+edge+")","IF("+invalid+",#NUM!,0)");
  }
  // Excel checks scalar arguments before reading the observations. The
  // legacy RANK rejects text as an order, even when it looks numeric.
  if (name==="RANK") {
    const order=args[2];
    const rank=`IF(ISERROR(MIN(${k})),MIN(${k}),${direct})`;
    const checked=order?`IF(ISERROR(${order}),${order},IF(ISTEXT(${order}),VALUE("x"),${rank}))`:rank;
    return `IF(ISERROR(${n}+0),${n}+0,${checked})`;
  }
  if (name==="PERCENTILE"||name==="QUARTILE") {
    const result=name==="QUARTILE"?
      `IF(ISERROR(MIN(${n})),MIN(${n}),IF(${k}+0<0,#NUM!,${direct}))`:direct;
    return `IF(ISERROR(${k}+0),${k}+0,${result})`;
  }
  // The reference build ignores text and logical literals in MODE.
  // Keep all references live and in encounter order for tied modes.
  if (name==="MODE") {
    const data=args.filter(arg=>!arg.startsWith('"')&&arg!=="TRUE"&&arg!=="FALSE");
    return data.length?"MODE("+data.join(",")+")":"MODE(NA())";
  }
  // Excel coerces scalar arguments before inspecting the reference. A
  // singleton has rank 1 in both variants, while no numbers means #N/A.
  if (name==="PERCENTRANK"||name==="PERCENTRANK.INC"||name==="PERCENTRANK.EXC") {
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
  const preview=entry.arity==="modes"?await readModeCount(api,dest,raw):rangeRef?await readFormulaPreview(api,dest,entry,rangeRef):undefined;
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
