export type Separators = {decimal: "." | ","; group: "." | "," | " " | ""};
export const defaultSeparators: Readonly<Separators>;
export function parseCellInput(input:string, separators?:Separators):
  {action:"accept"; precision?:never} | {action:"replace"; input:string; precision?:boolean};
