import {editSpill} from "./xlsxSpill.js";
import {calculateWorkbook} from "./xlsxCalculation.js";

self.onmessage=async({data:{bytes,active,request}})=>{
  try {
    const result=request.scope==="spill"?await editSpill(bytes,active,request):await calculateWorkbook(bytes,active,request,
      update=>self.postMessage({type:"progress",update}));
    self.postMessage({type:"result",bytes:result},[result.buffer]);
  } catch (error) {
    if (error instanceof WebAssembly.RuntimeError || error instanceof WebAssembly.CompileError ||
        error instanceof WebAssembly.LinkError || error instanceof TypeError)
      self.postMessage({type:"failure"});
    else self.postMessage({type:"invalid",message:error instanceof Error?error.message:"계산할 수 없습니다."});
  }
};
