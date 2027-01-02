export type NumberRule={
  code?:string;
  kind:"custom"|"parentheses"|"red"|"hideZero"|"prefix"|"optional"|"significant"|"fraction"|"condition"|"date"|"elapsed";
  prefix?:string;places?:number;digits?:number;denominator?:number;threshold?:number;
  locale?:"ko-KR"|"en-US"|"ja-JP";
};
export function numberCode(rule:NumberRule):string;
