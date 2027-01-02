import {estimateEts} from "../adapters/office/xlsxEtsPreview";
import {phoneticCells} from "../adapters/office/xlsxPhonetics.js";
import {useEffect,useMemo,useRef,useState} from "react";
import {Calculator,X} from "lucide-react";
import {useModalFocus} from "./useOfficeFocus";
import {argumentHelp,integerFunctions,roundingFunctions,trigFunctions,hyperbolicFunctions,matrixFunctions,textFunctions,splitFunctions,legacyFunctions,calendarFunctions,referenceFunctions,arrayFunctions,lambdaFunctions,informationFunctions,statisticsFunctions,quantileFunctions,distributionFunctions,gammaFunctions,discreteFunctions,inferenceFunctions,regressionFunctions,forecastFunctions,repaymentFunctions,discountFunctions,bondFunctions,couponFunctions,advancedFunctions,engineeringFunctions,bitwiseFunctions,complexFunctions,transformFunctions,specialFunctions,databaseFunctions,extendedFunctions,aggregateFunctions,classicFunctions,compatFunctions,versionFunctions,externalFunctions,historicalFunctions,readEtsInputs,readModeCount,arrayReadRange,readFormulaPreview,type FormulaPreview,needsTextCell,splitSource,readSplitSource,type Api,atanhBoundary,type Entry,type Phonetics,mathPlan,type Destination} from "../adapters/office/xlsxIntegerFunctions";

const groups=[{title:"정수·제곱",items:integerFunctions},{title:"반올림·조합",items:roundingFunctions},
  {title:"삼각·로그",items:trigFunctions},{title:"쌍곡선",items:hyperbolicFunctions},
  {title:"난수·행렬",items:matrixFunctions},{title:"문자 변환",items:textFunctions},{title:"문자 분리",items:splitFunctions},{title:"바이트·패턴",items:legacyFunctions},
  {title:"달력",items:calendarFunctions},{title:"참조 정보",items:referenceFunctions},{title:"배열",items:arrayFunctions},{title:"람다",items:lambdaFunctions},
  {title:"정보 검사",items:informationFunctions},{title:"기술 통계",items:statisticsFunctions},{title:"분위수",items:quantileFunctions},{title:"연속 분포",items:distributionFunctions},
  {title:"감마·카이제곱",items:gammaFunctions},{title:"이산·F분포",items:discreteFunctions},
  {title:"검정·t분포",items:inferenceFunctions},{title:"상관·회귀",items:regressionFunctions},{title:"예측·시계열",items:forecastFunctions},{title:"금융 상환",items:repaymentFunctions},
  {title:"할인·감가상각",items:discountFunctions},{title:"채권 가격",items:bondFunctions},{title:"채권 이표",items:couponFunctions},{title:"고급 금융",items:advancedFunctions},
  {title:"단위·진법",items:engineeringFunctions},{title:"비트 연산",items:bitwiseFunctions},
  {title:"복소수",items:complexFunctions},{title:"복소수 변환",items:transformFunctions},
  {title:"복소수·베셀",items:specialFunctions},
  {title:"데이터베이스",items:databaseFunctions},
  {title:"특수 통계·공학",items:extendedFunctions},
  {title:"레거시 집계",items:aggregateFunctions},
  {title:"레거시 분포 1",items:classicFunctions},
  {title:"레거시 분포 2",items:compatFunctions},
  {title:"레거시 분포 3",items:historicalFunctions},
  {title:"외부 데이터",items:externalFunctions},
  {title:"버전별 고급",items:versionFunctions}];
const btn="rounded-md border border-slate-300 bg-white px-3 py-2 text-sm hover:bg-slate-50 disabled:opacity-50";
export function XlsxFunctionGallery({api,dest,bytes,close,apply}:{
  api:Api;dest:Destination;bytes:Uint8Array|null;close:()=>void;apply:(entry:Entry,args:string,replace:boolean,phonetics?:Phonetics)=>Promise<string>;
}) {
  const dialog=useRef<HTMLDialogElement>(null);
  useModalFocus(dialog);
  const [entry,pick]=useState<Entry>(integerFunctions[0]);
  const [args,change]=useState<string>(entry.example);
  const [replace,confirm]=useState(false);
  const [error,fail]=useState("");
  const [busy,wait]=useState(false);
  const [result,finish]=useState("");
  const group=groups.find(g=>g.items.some(item=>item===entry))!;
  let inputHint="예시를 수정하세요. 같은 시트의 셀 주소나 숫자를 쉼표로 구분합니다.";
  if (group.items===textFunctions||group.items===splitFunctions||group.items===legacyFunctions)
    inputHint="문자열은 큰따옴표로 묶고 문자열 안의 큰따옴표는 두 번 입력하세요.";
  if (group.items===calendarFunctions) {
    if (entry.arity==="timeText") inputHint='시각은 "12:30" 같은 문자열이나 셀 주소로 입력하세요.';
    else if (entry.arity==="dateText") inputHint='날짜는 "2024-02-29" 같은 문자열이나 셀 주소로 입력하세요.';
    else inputHint='날짜는 일련번호, "2024-02-29" 같은 문자열 또는 셀 주소로 입력하세요.';
  }
  if (group.items===referenceFunctions) {
    inputHint="다른 시트는 '월별 집계'!A1처럼 시트 이름을 붙여 입력하세요.";
    if (entry.arity==="address") inputHint='고정 방식 1은 행·열, 2는 행, 3은 열을 고정합니다. 4는 상대 주소입니다. FALSE를 쓰면 R1C1로 표시합니다.';
    if (entry.arity==="areas") inputHint="A1:B3, D1:D3처럼 영역을 쉼표로 구분하세요.";
    if (entry.arity==="sheet") inputHint='시트 이름은 "월별 집계"처럼 큰따옴표로 묶으세요.';
    if (entry.arity==="sheets") inputHint="시트 구간은 '1월:3월'!A1처럼 입력하세요. 양 끝 시트를 포함합니다.";
    if (entry.arity==="hyperlink") inputHint='주소는 큰따옴표로 묶으세요. HTTPS와 #A1 같은 문서 내부 위치만 지원합니다.';
  }
  const isArray=group.items===arrayFunctions;
  if (isArray) {
    inputHint="같은 시트의 범위를 사용하세요.";
    if (entry.arity==="slice") inputHint="음수는 끝에서 셉니다. 열만 지정할 때는 행 수를 비우세요.";
    if (entry.arity==="chooseAxis") inputHint="첫 번호는 1, 마지막은 -1입니다. 같은 번호를 반복할 수 있습니다.";
    if (entry.arity==="flatten") inputHint="0 전체 · 1 빈 셀 제외 · 2 오류 제외 · 3 둘 다 제외 · TRUE는 열 우선";
    if (entry.arity==="wrap"||entry.arity==="expand") inputHint='채울 값을 생략하면 #N/A를 표시합니다. 문자열은 큰따옴표로 묶으세요.';
    if (entry.arity==="stack") inputHint="범위를 쉼표로 구분하세요. 열 수가 다르면 부족한 자리를 #N/A로 채웁니다.";
  }
  const isLambda=group.items===lambdaFunctions;
  const lambdaGrid=isLambda&&!["REDUCE","LAMBDA","ISOMITTED","LET"].includes(entry.name);
  if (isLambda) {
    inputHint="영문 이름과 사칙연산, IF, ABS, INT, ROUND, MOD, MIN, MAX를 사용하세요.";
    if (entry.arity==="stack") inputHint="범위의 높이가 다르면 부족한 자리를 #N/A로 채웁니다.";
    if (entry.arity==="fold") inputHint="최대 64셀 · 첫 매개변수는 누적값, 두 번째는 현재 값입니다.";
    if (entry.arity==="axis") inputHint="SUM, MAX, MIN, AVERAGE, COUNT, COUNTA, PRODUCT, SUMSQ 중 하나를 사용하세요.";
    if (entry.arity==="omitted") inputHint='두 번째 자리를 비우면 TRUE입니다. 0, "" 또는 빈 셀 주소는 FALSE입니다.';
    if (entry.arity==="recursion") inputHint="0~32 정수 · *는 팩토리얼, +는 1부터의 합입니다.";
    if (entry.arity==="shadow") inputHint="안쪽 값 식은 바깥 이름을, 안쪽 계산식은 새 이름을 사용합니다.";
  }
  if (group.items===informationFunctions) {
    inputHint='텍스트는 "123"처럼 큰따옴표로 묶으세요. 오류는 #N/A처럼 그대로 입력합니다.';
    if (entry.arity==="cellInfo") inputHint='"address", "row", "col", "contents", "type", "format", "color", "parentheses", "prefix", "protect" 중 하나를 사용하세요.';
    if (entry.arity==="environment") inputHint='"recalc" 계산 모드 · "numfile" 시트 수 · "origin" 시작 위치. 표시 언어와 실행 환경에 따라 결과가 다릅니다.';
    if (entry.arity==="formulaCheck") inputHint="수식 결과가 오류여도 수식이 있으면 TRUE입니다.";
    if (entry.arity==="refCheck") inputHint='A2는 참조이고 "A2"는 텍스트입니다.';
    if (entry.arity==="parity") inputHint="논리값은 #VALUE!를 반환하고 빈 셀은 0으로 계산합니다.";
    if (entry.arity==="errorType") inputHint="1 #NULL! · 2 #DIV/0! · 3 #VALUE! · 4 #REF! · 5 #NAME? · 6 #NUM! · 7 #N/A";
  }
  if (group.items===statisticsFunctions) {
    inputHint="숫자와 범위를 쉼표로 구분하세요. 참조 범위의 빈 셀, 텍스트, 논리값은 제외합니다.";
    if (entry.name==="AVERAGEA") inputHint="참조 범위에서 TRUE는 1, FALSE와 텍스트는 0으로 계산하고 빈 셀은 제외합니다.";
    if (entry.name==="GEOMEAN"||entry.name==="HARMEAN") inputHint="숫자에 0이나 음수가 포함되면 #NUM!입니다.";
    if (entry.name==="TRIMMEAN") inputHint="비율은 0.2 또는 20%처럼 입력하세요. 제외할 개수는 짝수로 내림합니다.";
    if (entry.name==="KURT") inputHint="숫자가 4개 미만이거나 표준편차가 0이면 #DIV/0!입니다.";
    if (entry.name==="SKEW"||entry.name==="SKEW.P") inputHint="숫자가 3개 미만이거나 표준편차가 0이면 #DIV/0!입니다.";
    if (entry.name==="STANDARDIZE") inputHint="표준편차는 0보다 커야 합니다. 각 인수에 숫자나 셀 주소를 입력하세요.";
  }
  const modes=entry.arity==="modes";
  if (group.items===quantileFunctions) {
    inputHint="참조 범위에서 TRUE는 1, FALSE와 텍스트는 0으로 계산하고 빈 셀은 제외합니다.";
    if (entry.arity==="percentile") inputHint="0.25 또는 25%처럼 입력하세요. 데이터 수에 따라 양 끝에서 #NUM!이 발생할 수 있습니다.";
    if (entry.arity==="percentRank") inputHint="자릿수는 기본 3입니다. 범위를 벗어난 값은 #N/A입니다.";
    if (entry.name==="QUARTILE.INC") inputHint="0 최솟값 · 1 제1사분위수 · 2 중앙값 · 3 제3사분위수 · 4 최댓값";
    if (entry.name==="QUARTILE.EXC") inputHint="1 제1사분위수 · 2 중앙값 · 3 제3사분위수";
    if (entry.arity==="rankAvg") inputHint="0 또는 생략은 내림차순, 1은 오름차순입니다.";
    if (modes) inputHint="반복되는 숫자가 없으면 #N/A입니다. 결과는 처음 나타난 순서로 한 열에 표시합니다.";
  }
  if (entry.arity==="distribution") {
    inputHint=entry.name.endsWith(".INV")
      ?"확률은 0보다 크고 1보다 작아야 합니다. 0.5 또는 50%처럼 입력하세요."
      :"누적에 TRUE를 입력하면 누적확률, FALSE를 입력하면 확률밀도를 구합니다.";
    if (entry.name.startsWith("BETA.")) inputHint+=" 기본 구간은 0~1입니다. 상한만 지정하려면 하한을 비우세요.";
  }
  if (group.items===gammaFunctions) {
    if (entry.name==="GAMMA") inputHint="0과 음의 정수는 #NUM!입니다. 음의 소수는 계산할 수 있습니다.";
    if (entry.name.startsWith("GAMMALN")) inputHint="0보다 큰 수를 입력하세요.";
    if (entry.name==="GAMMA.INV"||entry.name==="CHISQ.INV") inputHint="확률은 0 이상 1 미만입니다. 0.95 또는 95%처럼 입력하세요.";
    if (entry.name==="CHISQ.INV.RT") inputHint="오른쪽 꼬리 확률은 0 초과 1 이하입니다. 예를 들어 5%를 입력하세요.";
    if (entry.name==="CHISQ.DIST.RT") inputHint="값은 0 이상이어야 합니다.";
    if (entry.name==="CHISQ.TEST") inputHint="같은 크기의 관측도수와 기대도수 범위를 차례로 입력하세요.";
    else if (entry.name.startsWith("CHISQ.")) inputHint+=" 자유도의 소수 부분은 버립니다.";
  }
  if (entry.arity==="discrete") {
    inputHint="TRUE는 해당 횟수 이하의 누적확률, FALSE는 정확히 그 횟수의 확률입니다.";
    if (entry.name==="BINOM.DIST.RANGE") inputHint="양 끝 횟수를 모두 포함합니다. 최대 횟수를 생략하면 최소 횟수의 확률만 구합니다.";
    if (entry.name==="BINOM.INV") inputHint="두 확률은 0 초과 1 미만입니다. 누적확률과 기준이 정확히 같으면 Excel과 한 번 차이 날 수 있습니다.";
    if (entry.name==="NEGBINOM.DIST") inputHint+=" 성공 확률은 0 초과 1 미만입니다.";
    if (entry.name==="PROB") inputHint="같은 개수의 값과 확률을 입력하세요. 확률의 합은 1입니다. 상한을 생략하면 하한과 같은 값만 셉니다.";
    if (entry.name==="F.DIST") inputHint="TRUE는 왼쪽 누적확률, FALSE는 확률밀도입니다.";
    if (entry.name==="F.DIST.RT") inputHint="오른쪽 꼬리의 확률입니다. 분자와 분모의 자유도는 각각 1 이상입니다.";
    if (entry.name==="F.INV") inputHint="왼쪽 누적확률은 0 이상 1 미만입니다. 0.95 또는 95%처럼 입력하세요.";
  }
  if (entry.arity==="inference") {
    switch (entry.name) {
      case "F.INV.RT": inputHint="오른쪽 꼬리 확률은 0 초과 1 이하입니다. 두 자유도는 각각 1 이상이어야 합니다."; break;
      case "F.TEST": inputHint="각 표본에는 서로 다른 숫자가 두 개 이상 필요합니다."; break;
      case "T.DIST": inputHint="TRUE는 왼쪽 누적확률, FALSE는 확률밀도입니다."; break;
      case "T.DIST.2T": inputHint="0 이상의 t값과 1 이상의 자유도를 입력하세요."; break;
      case "T.DIST.RT": inputHint="지정한 t값보다 큰 쪽의 확률입니다. 음수도 입력할 수 있습니다."; break;
      case "T.INV": inputHint="왼쪽 누적확률은 0 초과 1 미만입니다. 0.95 또는 95%처럼 입력하세요."; break;
      case "T.INV.2T": inputHint="양쪽 꼬리 확률의 합을 입력하세요. 95% 신뢰구간에는 5%를 사용합니다."; break;
      case "T.TEST": inputHint="꼬리 수는 1 단측 · 2 양측입니다. 유형은 1 대응표본 · 2 등분산 · 3 이분산입니다."; break;
      case "Z.TEST": inputHint="모집단 표준편차를 생략하면 표본 표준편차로 계산합니다."; break;
      case "CONFIDENCE.NORM": inputHint="95% 신뢰구간에는 유의수준 5%를 입력합니다. 평균에 결과를 더하고 빼면 양 끝값이 됩니다."; break;
    }
  }
  if (entry.arity==="regression") {
    switch (entry.name) {
      case "CONFIDENCE.T": inputHint="95% 신뢰구간에는 유의수준 5%를 입력하세요. 표본 크기는 2 이상입니다."; break;
      case "CORREL": case "PEARSON": inputHint="두 범위의 셀 수를 맞추세요. 양쪽 모두 숫자인 쌍만 사용합니다."; break;
      case "COVARIANCE.P": inputHint="모집단 전체를 입력하세요. 숫자 쌍의 개수로 나눕니다."; break;
      case "COVARIANCE.S": inputHint="숫자 쌍이 두 개 이상 필요합니다. 쌍의 개수에서 1을 뺀 값으로 나눕니다."; break;
      case "RSQ": inputHint="결정계수는 0과 1 사이입니다. 두 범위의 셀 수를 맞추세요."; break;
      case "SLOPE": case "INTERCEPT": inputHint="y값을 먼저, x값을 나중에 입력하세요. 서로 다른 x값이 두 개 이상 필요합니다."; break;
      case "STEYX": inputHint="y값을 먼저 입력하세요. 숫자 쌍이 세 개 이상 필요합니다."; break;
      case "FORECAST.LINEAR": inputHint="새 x값 다음에 관측 y 범위와 관측 x 범위를 차례로 입력하세요."; break;
    }
  }
  if ("modern" in entry&&"hint" in entry) {
    inputHint="대응 함수는 "+entry.modern+"입니다. "+entry.hint;
  } else if ("modern" in entry) {
    const note=entry.name==="RANK"?"0 또는 생략은 내림차순, 1은 오름차순입니다.":
      entry.name==="PERCENTILE"?"비율은 0~1 또는 0%~100%로 입력하세요.":
      entry.name==="PERCENTRANK"?"기본 자릿수는 3입니다. 범위 밖의 값은 #N/A입니다.":
      entry.name==="QUARTILE"?"0 최솟값 · 1 제1사분위수 · 2 중앙값 · 3 제3사분위수 · 4 최댓값":
      entry.name==="MODE"?"반복되는 숫자가 없으면 #N/A입니다.":
      entry.name==="FORECAST"?"관측 y와 x 범위의 크기를 맞추세요.":
      entry.name==="STDEV"||entry.name==="VAR"?"표본에는 숫자가 두 개 이상 필요합니다.":"모집단에 숫자가 하나면 0입니다.";
    inputHint="대응 함수는 "+entry.modern+"입니다. "+note;
  }
  if (entry.name==="DVAR"||entry.name==="DVARP") {
    inputHint="두 범위의 첫 행에 열 제목을 넣으세요. "+(entry.name==="DVAR"?"표본 분산은 숫자가 두 개 이상 필요합니다.":"모집단 분산은 숫자가 하나면 0입니다.");
  } else if (entry.name==="ERF") {
    inputHint="상한을 생략하면 0부터 입력값까지 계산합니다. 상한이 하한보다 작으면 결과는 음수입니다.";
  } else if (entry.name==="FISHER") {
    inputHint="−1보다 크고 1보다 작은 값을 입력하세요. 양 끝값은 #NUM! 오류입니다.";
  } else if (entry.name==="VARPA") {
    inputHint="참조한 범위에서 TRUE는 1, FALSE와 텍스트는 0으로 계산하고 빈 셀은 제외합니다.";
  } else if (entry.arity==="database") {
    inputHint='두 범위 모두 첫 행에 열 제목을 넣으세요. 필드는 "금액", 열 번호(1부터) 또는 셀 주소로 입력하세요.'+
      (entry.name.startsWith("DCOUNT")?" 필드를 생략할 때는 쉼표 두 개를 연달아 입력하세요.":" 같은 행의 조건은 모두, 다른 행은 하나라도 맞으면 됩니다.");
  }
  if (entry.arity==="bessel") {
    const positive=entry.name==="BESSELK"||entry.name==="BESSELY";
    inputHint=(positive?"x는 양수입니다. ":"x는 실수입니다. ")+"차수는 0 이상의 정수로 입력하세요. 소수 부분은 버립니다.";
  }
  if (entry.arity==="complex") {
    if (entry.name==="COMPLEX") inputHint='허수 단위는 소문자 "i" 또는 "j"입니다. 생략하면 i를 사용합니다.';
    else if (entry.name==="IMPOWER") inputHint='예: "1+i", 2 · 지수는 실수 또는 셀 주소로 입력하세요.';
    else if (entry.name==="IMLN"||entry.name==="IMLOG10"||entry.name==="IMLOG2")
      inputHint='예: "1+i" · 로그의 입력값으로 0을 사용할 수 없습니다.';
    else if (entry.name==="IMSUM"||entry.name==="IMPRODUCT")
      inputHint='예: "1+i", A1:A3 · 인수는 1~255개, 참조 범위는 합계 4096셀까지입니다.';
    else inputHint='복소수는 "3+4i"처럼 큰따옴표로 묶거나 셀 주소로 입력하세요. 허수 단위는 i 또는 j입니다.';
  }
  if (entry.arity==="bitwise") {
    switch (entry.name) {
      case "OCT2BIN": case "OCT2HEX":
        inputHint="8진수는 0~7로 최대 10자리까지 입력하세요. 자릿수는 1~10이며 음수 결과는 10자리입니다."; break;
      case "OCT2DEC":
        inputHint="8진수는 0~7로 최대 10자리까지 입력하세요. 10자리의 최상위 비트는 부호를 나타냅니다."; break;
      case "BITLSHIFT": case "BITRSHIFT":
        inputHint="이동량은 -53~53입니다. 음수이면 반대 방향으로 이동합니다. 입력과 결과는 48비트 이내여야 합니다."; break;
      case "DELTA": case "GESTEP":
        inputHint="두 번째 인수를 생략하면 0과 비교합니다."; break;
      default: inputHint="각 인수는 0~281474976710655 범위의 48비트 정수입니다.";
    }
  }
  if (entry.arity==="engineering") {
    if (entry.name==="CONVERT")
      inputHint='단위는 "km", "m"처럼 큰따옴표로 묶거나 셀로 지정하세요. 대소문자를 구분합니다.';
    else {
      const source=entry.name.startsWith("HEX")?'16진수는 "FF"처럼 큰따옴표로 묶으세요.':
        entry.name.startsWith("BIN")?'2진수는 0과 1로 최대 10자리까지 입력하세요.':
        entry.name==="DEC2BIN"?"범위는 -512~511입니다.":
        entry.name==="DEC2OCT"?"범위는 -536870912~536870911입니다.":"범위는 -549755813888~549755813887입니다.";
      inputHint=source+(entry.max===2?" 자릿수는 1~10이며 음수 결과는 10자리입니다.":" 10자리의 최상위 비트는 부호를 나타냅니다.");
    }
  }
  if (entry.arity==="advanced") {
    switch (entry.name) {
      case "TBILLPRICE": case "TBILLYIELD":
        inputHint='만기는 결제일로부터 1년 이내입니다. 날짜는 셀, 일련번호 또는 "2024-01-01" 형식입니다.'; break;
      case "ODDFPRICE": case "ODDFYIELD":
        inputHint="발행일, 결제일, 첫 이자일, 만기일 순이어야 합니다. 연간 지급 횟수는 1, 2, 4입니다."; break;
      case "ODDLPRICE": case "ODDLYIELD":
        inputHint="마지막 이자일은 결제일보다 앞서야 합니다. 연간 지급 횟수는 1, 2, 4입니다."; break;
      case "AMORDEGRC": case "AMORLINC":
        inputHint='구입일과 첫 결산일은 셀, 일련번호 또는 "2024-01-01" 형식입니다. 첫 기간은 0입니다. 일수 기준은 0, 1, 3, 4를 사용하세요.'; break;
      case "DISC": inputHint="상환액이 100이고 매입 가격이 102이면 할인율은 음수입니다."; break;
      case "IRR": inputHint="예를 들어 A2부터 -100, 230, -132를 입력하고 추정 이율을 10%와 20%로 바꿔 두 해를 확인하세요. 생략하면 10%입니다."; break;
    }
  }
  if (entry.arity==="coupon") {
    switch (entry.name) {
      case "YIELD": inputHint="가격과 상환액은 액면 100당 금액입니다. 연간 지급 횟수는 1, 2, 4입니다."; break;
      case "DURATION": case "MDURATION": inputHint="연 이율과 연 수익률은 5% 또는 0.05처럼 입력하세요. 연간 지급 횟수는 1, 2, 4입니다."; break;
      case "TBILLEQ": inputHint='결제일부터 만기일까지는 최대 1년입니다. 날짜는 셀, 일련번호 또는 "2024-01-01" 형식으로 입력하세요.'; break;
      default: inputHint="결제일은 만기일보다 앞서야 합니다. 연간 지급 횟수는 1, 2, 4입니다.";
    }
  }
  if (entry.arity==="bond") {
    switch (entry.name) {
      case "ACCRINT": inputHint="연간 지급 횟수는 1, 2, 4입니다. 계산 방식 TRUE는 발행일, FALSE는 첫 이자일 이후의 이자를 계산합니다."; break;
      case "ACCRINTM": inputHint="결제일은 발행일보다 늦어야 합니다. 액면가를 생략하면 1,000을 사용합니다."; break;
      case "DISC": inputHint="상환액을 기준으로 할인율을 계산합니다. 0.02는 연 2%입니다."; break;
      case "INTRATE": case "YIELDDISC": inputHint="만기일은 결제일보다 늦어야 합니다. 금액은 같은 단위의 양수로 입력하세요."; break;
      case "PRICEDISC": inputHint="할인율은 5% 또는 0.05처럼 입력합니다. 상환액은 액면 100당 금액입니다."; break;
      case "RECEIVED": inputHint="투자액과 연 할인율을 차례로 입력하세요. 만기 수령액은 투자액과 같은 단위입니다."; break;
      case "PRICEMAT": case "YIELDMAT": inputHint="결제일, 만기일, 발행일 순서로 입력하세요. 이율은 5% 또는 0.05처럼 입력합니다."; break;
      case "PRICE": inputHint="연간 이자 지급 횟수는 1(매년), 2(반기), 4(분기)입니다. 상환액은 액면 100당 금액입니다."; break;
    }
  }
  if (entry.arity==="discount") {
    switch (entry.name) {
      case "XNPV": inputHint="양수 할인율과 같은 길이의 금액·날짜 범위를 입력하세요. 첫 날짜가 기준일입니다."; break;
      case "XIRR": inputHint="지출은 음수, 수입은 양수로 입력하세요. 추정 이율의 기본값은 10%입니다. Excel과 끝자리가 다를 수 있으며 날짜 간격이 짧으면 Excel의 #NUM! 대신 큰 값이 나올 수 있습니다."; break;
      case "MIRR": inputHint="일정한 간격의 지출과 수입이 모두 필요합니다. 현금흐름이 없는 기간은 0으로 표시하세요."; break;
      case "SLN": inputHint="취득 원가에서 잔존 가치를 뺀 금액을 내용 연수로 나눕니다."; break;
      case "SYD": inputHint="첫 기간은 1입니다. 내용 연수가 끝날 때까지 상각액이 점차 줄어듭니다."; break;
      case "DB": inputHint="첫해 개월 수는 1~12입니다. 생략하면 12개월로 계산합니다."; break;
      case "DDB": inputHint="첫 기간은 1이며 배수의 기본값은 2입니다."; break;
      case "VDB": inputHint="첫 기간은 0부터 1까지입니다. 마지막 인수를 TRUE로 지정하면 정액법으로 전환하지 않습니다."; break;
      case "DOLLARDE": inputHint="분모가 16이면 1.02는 1과 2/16을 뜻하며 결과는 1.125입니다."; break;
      case "DOLLARFR": inputHint="1.125를 분모 16으로 표시하면 1과 2/16을 뜻하는 1.02가 됩니다."; break;
    }
  }
  if (entry.arity==="repayment") {
    switch (entry.name) {
      case "IPMT": case "PPMT":
        inputHint="월 이율 예시 12%/12 · 회차는 1부터 시작합니다. 지급 시점은 0 기말, 1 기초입니다. 받은 원금이 양수이면 상환액은 음수입니다."; break;
      case "CUMIPMT": case "CUMPRINC":
        inputHint="양수 이율과 원금을 입력하세요. 시작과 종료 회차를 모두 포함합니다. 지급 시점은 0 기말, 1 기초입니다."; break;
      case "ISPMT": inputHint="첫 기간은 0입니다. 매 기간 같은 원금을 갚으며 이자는 잔액에 따라 달라집니다."; break;
      case "FVSCHEDULE": inputHint="기간별 이율을 셀 범위로 지정하세요. 빈 셀의 이율은 0%입니다."; break;
      case "EFFECT": case "NOMINAL": inputHint="매월 복리이면 연간 횟수에 12를 입력하세요. 결과 0.12는 12%입니다."; break;
      case "PDURATION": inputHint="세 인수 모두 양수여야 합니다. 월 이율을 입력하면 개월 수를 구합니다."; break;
      case "RRI": inputHint="기간 수와 두 금액을 차례로 입력하세요. 결과 0.05는 기간당 5%입니다."; break;
    }
  }
  const forecastGrid=entry.arity==="forecastGrid";
  const ets=entry.arity==="ets";
  if (forecastGrid) inputHint=entry.name==="FREQUENCY"?"마지막 행에는 가장 큰 상한을 초과한 개수가 표시됩니다.":
    entry.name==="TREND"||entry.name==="GROWTH"?"관측 x를 생략하면 1부터 시작합니다. 절편을 제외하려면 FALSE를 입력하세요.":
    "통계에 TRUE를 입력하면 5행에 계수와 통계량을 표시합니다. 계수는 x의 역순입니다.";
  if (entry.name==="GAUSS") inputHint="평균에서 표준점수까지의 확률입니다. 음수이면 음의 값을 반환합니다.";
  if (ets) inputHint=(entry.name.endsWith(".STAT")?"통계 번호 1~3 평활 계수, 4~7 오차, 8 시간 간격. ":"")+
    (entry.name.endsWith(".SEASONALITY")?"":"주기 0 없음, 1 자동, 2 이상 직접 지정. ")+"보완 0은 0, 1은 보간값을 사용합니다. 집계 기본값은 평균입니다.";
  if (entry.arity==="encode") inputHint='텍스트는 큰따옴표로 묶으세요. URL에 연결하지 않고 문자열만 변환합니다.';
  if (entry.arity==="connectionError") inputHint="같은 시트의 셀 하나를 검사합니다. 외부 연결은 갱신하지 않습니다. 미지원 오류는 저장 파일에서 확인하세요.";
  if (entry.arity==="summaryGrid") inputHint="SUM · COUNT · AVERAGE 중 하나를 사용하세요. 머리글과 합계 없이 숫자 값을 집계합니다.";
  if (entry.arity==="trimGrid") inputHint="0 유지 · 1 앞쪽 · 2 뒤쪽 · 3 양쪽(기본값). 빈 행과 열만 제외합니다.";
  const address=dest.target.range.a1;
  const phonetics=useMemo(()=>{
    if (entry.name!=="PHONETIC"||!bytes) return;
    try {return phoneticCells(bytes,dest.name);}
    catch {return null;}
  },[entry.name,bytes,dest.name]);
  const ref=needsTextCell(entry)?splitSource(args):null;
  const rangeRef=arrayReadRange(entry,args);
  const modeArgs=modes?args:null;
  const key=modeArgs!==null?"modes:"+modeArgs:ref?"text:"+ref:rangeRef?"range:"+entry.id+":"+rangeRef:null;
  const [source,setSource]=useState<{key:string;text?:string;kinds?:FormulaPreview;error?:string}>();
  useEffect(()=>{
    if (!key) return;
    let active=true;
    const timer=setTimeout(()=>{
      const pending=modeArgs!==null?readModeCount(api,dest,modeArgs).then(kinds=>({key,kinds})):
        rangeRef?readFormulaPreview(api,dest,entry,rangeRef).then(kinds=>({key,kinds})):
        readSplitSource(api,dest,ref!).then(text=>({key,text}));
      pending.then(data=>{if (active) setSource(data);})
        .catch(e=>{if (active) setSource({key,error:e.message});});
    },150);
    return ()=>{active=false;clearTimeout(timer);};
  },[key,ref,rangeRef,modeArgs,api,dest,entry]);
  let formula="",invalid="",range=address,first="";
  try {
    if (phonetics===null) throw Error("발음 정보를 읽을 수 없습니다.");
    if (key&&source?.key!==key) throw Error("입력 셀을 확인하고 있습니다.");
    if (key&&source?.error) throw Error(source.error);
    const plan=mathPlan(entry,args,address,phonetics,ref?source?.text:undefined,dest,rangeRef||modes?source?.kinds:undefined);
    formula=plan.formula;range=plan.range;first=plan.formulas[0][0];
  } catch(e) {invalid=(e as Error).message;}
  const [estimate,setEstimate]=useState<{formula:string;message:string}>();
  useEffect(()=>{
    if (!ets||!formula||result) return;
    let active=true;
    const timer=setTimeout(()=>{
      readEtsInputs(api,dest,entry,args).then(estimateEts).then(value=>{
        if (!Number.isFinite(value)) throw Error("계산 범위를 초과했습니다.");
        if (active) setEstimate({formula,message:"로컬 근삿값 "+Number(value.toPrecision(8))});
      }).catch(e=>{if (active) setEstimate({formula,message:"미리보기 불가 · "+e.message});});
    },150);
    return ()=>{active=false;clearTimeout(timer);};
  },[api,dest,entry,args,ets,formula,result]);
  function select(item:Entry) {
    pick(item);change(item.example);confirm(false);fail("");
  }
  async function submit() {
    if (busy||result||invalid||dest.occupied&&!replace) return;
    wait(true);fail("");
    try {finish(await apply(entry,args,replace,phonetics??undefined));}
    catch(e) {fail((e as Error).message);}
    finally {wait(false);}
  }
  return <dialog ref={dialog} aria-label="함수 모음" onCancel={e=>{e.preventDefault();if (!busy) close();}}
    onKeyDown={e=>e.stopPropagation()} className="m-auto max-h-[94dvh] w-[31rem] max-w-[96vw] rounded-xl bg-white text-sm text-slate-800 shadow-xl backdrop:bg-slate-950/20">
    <form className="flex max-h-[94dvh] flex-col" onSubmit={e=>{e.preventDefault();void submit();}}>
      <header className="flex items-center gap-2 border-b border-slate-200 p-4 text-emerald-900">
        <Calculator size={20}/><h2 className="flex-1 text-base font-semibold">함수 모음</h2>
        <button type="button" aria-label="창 닫기" disabled={busy} onClick={close}><X size={18}/></button>
      </header>
      <div className="min-h-0 space-y-4 overflow-y-auto p-4">
        <p className="break-all">결과 셀 <strong className="ml-1 text-emerald-900">{dest.name} · {address}</strong></p>
        <div role="group" aria-label="함수 종류" className="grid grid-cols-3 gap-1 rounded-lg bg-slate-100 p-1 sm:grid-cols-4">
          {groups.map(g=><button type="button" key={g.title} aria-pressed={group===g} disabled={busy||!!result}
            className={"flex-1 rounded-md py-1.5 text-xs font-semibold sm:text-sm "+(group===g?"bg-white text-emerald-900 shadow-sm":"text-slate-600")}
            onClick={()=>{if (group!==g) select(g.items[0]);}}>{g.title}</button>)}
        </div>
        <div role="group" aria-label={group.title+" 함수"} className="grid grid-cols-2 gap-1.5">
          {group.items.map((item,i)=><button key={item.name} type="button" data-command={item.id} data-initial-focus={i===0||undefined}
            className={"min-w-0 break-all rounded-md border px-1 py-2 text-left text-xs sm:px-2 sm:text-sm font-semibold "+(entry===item?
              "border-emerald-700 bg-emerald-50 text-emerald-900":"border-slate-200 hover:bg-slate-50")}
            aria-pressed={entry===item} disabled={busy||!!result} onClick={()=>select(item)}
            onKeyDown={e=>{
              const step=({ArrowRight:1,ArrowLeft:-1,ArrowUp:-2,ArrowDown:2} as Record<string,number>)[e.key];
              if (!step) return;
              e.preventDefault();
              const count=group.items.length;
              // Wrap vertical navigation within the current column even with an odd last row.
              const columnSize=Math.ceil((count-i%2)/2)*2;
              const span=Math.abs(step)===2?columnSize:count;
              const next=(i+step+span)%span;
              e.currentTarget.parentElement!.querySelectorAll("button")[next].focus();
              select(group.items[next]);
            }}>{item.name}</button>)}
        </div>
        <div className="space-y-1.5">
          <p className="font-semibold">{entry.description}</p>
          {(entry.name==="CODE"||entry.name==="CHAR")&&<p className="text-xs text-amber-800">한국어 Windows 기준입니다. 셀 참조의 한글 코드는 Excel과 다를 수 있습니다.</p>}
          {(forecastGrid||isArray||lambdaGrid||modes)&&<p className="text-xs text-amber-800">결과 범위는 입력 시 고정됩니다. 크기가 바뀌면 다시 입력하세요.</p>}
          {entry.arity==="address"&&<p className="text-xs">행 1~1,048,576 · 열 1~16,384 · 기본값은 절대 주소와 A1 방식입니다.</p>}
          {entry.arity==="sheets"&&<p className="text-xs">숨겨진 시트도 셉니다.</p>}
          {group.items===calendarFunctions&&<div className="space-y-1 text-xs text-slate-600">
            {(entry.arity==="workday"||entry.arity==="networkDays")&&<p>주말은 번호 또는 월~일 순서의 문자열입니다. "0000011"은 토·일 휴무입니다.</p>}
            {entry.arity==="yearBasis"&&<p>0 미국식 30/360 · 1 실제 일수 · 2 실제/360 · 3 실제/365 · 4 유럽식 30/360</p>}
            {entry.arity==="week"&&<p>1 일요일 시작 · 2 월요일 시작 · 21 ISO 주차</p>}
            <p>계산 결과는 숫자입니다. 날짜와 시각은 선택한 셀의 표시 형식을 따릅니다.</p>
          </div>}
          {group.items===legacyFunctions&&!needsTextCell(entry)&&<p className="text-xs text-slate-600">한국어 Excel 기준입니다. 두 바이트 문자를 중간에서 자르면 공백이 표시됩니다.</p>}
          {entry.arity.startsWith("regex")&&<p className="text-xs">패턴은 큰따옴표로 묶으세요. 대소문자 옵션 1은 구분하지 않습니다. 그룹 반복과 역참조는 지원하지 않습니다.</p>}
          {entry.arity==="regexExtract"&&<p className="text-xs">0 첫 일치 · 1 전체 일치 · 2 첫 일치의 캡처 그룹 · 최대 32열</p>}
          {entry.arity==="language"&&<p className="text-xs">한국어·일본어·중국어와 일부 영어 표현을 추정합니다. 불명확하면 #N/A를 표시합니다.</p>}
          {ref&&entry.arity!=="split"&&<p className="text-xs text-amber-800">참조 원문과 결과를 수식에 포함합니다. 원문 변경 후 #N/A가 표시되면 다시 입력하세요.</p>}
          {entry.arity==="split"&&<p className="text-xs text-amber-800">결과 범위는 입력 시 고정됩니다. 크기가 바뀌면 다시 입력하세요.</p>}
          {(entry.arity==="side"||entry.arity==="split")&&<p className="text-xs">일치 모드 1은 대소문자를 무시합니다. 선택 인수는 쉼표로 건너뛸 수 있습니다.</p>}
          {ets&&<div className="space-y-1 text-xs text-amber-800">
            <p>셀에는 Excel 원식을 저장합니다. 여기서는 셀에 #NAME?이 표시되며 Excel에서 다시 계산됩니다.</p>
            {formula&&!result&&<p aria-live="polite">{estimate?.formula===formula?estimate.message:"미리보기 계산 중…"} · Excel 결과와 다를 수 있습니다.</p>}
          </div>}
          {(entry.arity==="bond"||entry.arity==="coupon"&&entry.name!=="TBILLEQ"||
            entry.arity==="advanced"&&(entry.dates>=3||entry.name==="DISC"))&&<p className="text-xs leading-5 text-slate-600">날짜는 셀, 일련번호 또는 "2024-01-01" 형식입니다. 일수 기준은 0 미국 30/360(기본), 1 실제/실제, 2 실제/360, 3 실제/365, 4 유럽 30/360입니다.</p>}
          {entry.name==="PHONETIC"&&<p className="text-xs text-amber-800">발음 정보가 있으면 원문과 발음이 수식에 포함될 수 있습니다.</p>}
          {entry.name==="ATANH"&&<p data-command="xlsx.440" aria-live="polite" className="text-xs text-amber-800">{atanhBoundary(args)}</p>}
          {entry.arity==="radians"&&<p className="text-xs text-amber-800">각도가 매우 크거나 분모가 0에 가까우면 Excel과 근삿값이 다를 수 있습니다.</p>}
          {(entry.arity==="summaryGrid"||entry.arity==="trimGrid")&&<p className="text-xs text-amber-800">결과 크기는 고정됩니다. 키나 빈 범위가 바뀌면 다시 입력하세요. 구버전 Excel에서는 대체 수식으로 계산합니다.</p>}
          {entry.arity==="external"?<>
            <p className="text-xs text-slate-600">인수 · {entry.help}</p>
            <p className="text-xs text-slate-600">기존 수식과 저장된 결과만 보존합니다. 결과가 최신 값과 다를 수 있습니다.</p>
          </>:entry.arity!=="none"&&<><label className="block text-xs text-slate-600">인수 · {"help" in entry?entry.help:argumentHelp[entry.arity]}
            <input aria-label="함수 인수" autoComplete="off" spellCheck={false} disabled={busy||!!result}
              className="mt-1 block w-full rounded-md border border-slate-300 p-2 font-mono text-sm text-slate-900"
              value={args} onChange={e=>{change(e.target.value);fail("");}}/>
          </label>
          <p className="text-xs leading-5 text-slate-500">{inputHint}</p></>}
        </div>
        {!!formula&&!isLambda&&entry.arity!=="language"&&!formula.startsWith(entry.name+"(")&&<p className="text-xs text-emerald-800">Excel과 같은 결과를 위해 아래 수식으로 입력합니다.</p>}
        {!!formula&&formula.length>160?<details><summary className="cursor-pointer">저장할 수식 보기</summary><code className="block break-all">{formula}</code></details>:!!formula&&<code className="block break-all rounded-md bg-slate-100 p-3 text-sm">={formula}</code>}
        {(range!==address||(forecastGrid||isArray||isLambda||modes||entry.arity==="summaryGrid"||entry.arity==="trimGrid"||entry.arity==="split")&&!!formula||entry.arity.startsWith("regex")&&!!formula)&&<div className="space-y-1 text-xs text-emerald-900">
          <p>결과 범위 <strong>{range}</strong>{range!==address&&" · 셀마다 수식을 넣습니다."}</p>
          {(forecastGrid||isArray||isLambda||modes||entry.arity==="summaryGrid"||entry.arity==="trimGrid"||needsTextCell(entry))?<details><summary className="cursor-pointer">첫 셀 수식 보기</summary><code className="block break-all">={first}</code></details>:<p className="break-all">첫 셀 수식 <code>={first}</code></p>}
          {range!==address&&<p>첫 셀 외에 기존 내용이 있으면 입력을 중단합니다.</p>}
        </div>}
        {entry.arity!=="external"&&dest.occupied&&!result&&<label className="flex items-start gap-2 rounded-md bg-amber-50 p-3 text-amber-950">
          <input type="checkbox" checked={replace} disabled={busy} onChange={e=>confirm(e.target.checked)}/>
          <span className="min-w-0 break-all">기존 내용 바꾸기 · {(dest.cell.formula?"="+dest.cell.formula:dest.cell.displayText).slice(0,100)}</span>
        </label>}
        {(invalid||error)&&<p role="alert" className="text-red-700">{invalid||error}</p>}
        {result&&<p role="status" className="break-all font-semibold text-emerald-800">{result}</p>}
      </div>
      <footer className="flex justify-end gap-2 border-t border-slate-200 p-4">
        <button type="button" className={btn} disabled={busy} onClick={close}>{result?"닫기":"취소"}</button>
        {!result&&<button className="rounded-md bg-emerald-700 px-4 py-2 font-semibold text-white disabled:opacity-50"
          type="submit" disabled={busy||!!invalid||dest.occupied&&!replace}>{busy?"입력 중…":"수식 넣기"}</button>}
      </footer>
    </form>
  </dialog>;
}
