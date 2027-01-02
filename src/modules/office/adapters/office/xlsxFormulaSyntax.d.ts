export function formulaIssue(input:string):{offset:number;message:string}|undefined;
export function originalIntersection(formula:string):string;
export function prepareIntersection(formula:string):string;
export function syntaxCommit(input:string):{action:"accept"}|{action:"refuse";message:string}|{action:"replace";input:string};
