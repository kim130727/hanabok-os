export function optionCommit(input:string):{action:"accept"}|{action:"replace";input:string};
export function formulaCommit(input:string):{action:"accept"}|{action:"refuse";message:string}|{action:"replace";input:string};
export function originalOption(formula:string):string;
