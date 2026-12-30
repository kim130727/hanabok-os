import {identify,maxBytes,mime,type Kind} from "./docxPictureFormat";
import {vectorPixels} from "./docxVector.js";
import {rasterPixels} from "./inputSafety.js";

export type Asset={kind:Kind;original:Uint8Array;display:Blob;width:number;height:number};

export async function fileBytes(file:File) {
  if (file.size>maxBytes) throw Error("8MB 이하의 그림을 선택하세요.");
  return new Uint8Array(await file.arrayBuffer());
}

export async function prepare(original:Uint8Array,fallback?:Uint8Array):Promise<Asset> {
  const kind=identify(original);
  if (kind==="svg"&&!vectorPixels(original,kind))
    throw Error("외부 참조나 스크립트 없이 기본 도형과 글자로 만든 SVG만 지원합니다.");
  if (kind==="emf"&&!vectorPixels(original,kind)) throw Error("EMF 크기와 레코드 구조를 확인하세요.");
  if (kind==="emf"&&(!fallback||identify(fallback)!=="png"))
    throw Error("EMF 원본과 함께 표시할 PNG를 선택하세요.");
  if (kind!=="svg"&&!rasterPixels(kind==="emf"?fallback!:original,kind==="emf"?"png":kind))
    throw Error("그림의 크기 또는 파일 형식을 확인하세요.");
  const blob=new Blob([new Uint8Array(fallback&&kind==="emf"?fallback:original)],{type:mime[kind==="emf"?"png":kind]});
  const url=URL.createObjectURL(blob);
  try {
    const image=new Image();
    image.src=url;
    await image.decode();
    const {naturalWidth:width,naturalHeight:height}=image;
    if (!width||!height||width>8192||height>8192||width*height>16000000)
      throw Error("가로·세로 8192px 이하, 총 1600만 픽셀 이하의 그림을 선택하세요.");
    let display=blob;
    if (kind==="gif"||kind==="svg") {
      const canvas=document.createElement("canvas");
      canvas.width=width;
      canvas.height=height;
      canvas.getContext("2d")!.drawImage(image,0,0,width,height);
      display=await new Promise<Blob>((resolve,reject)=>canvas.toBlob(
        png=>png?resolve(png):reject(Error("그림 변환에 실패했습니다.")),"image/png"));
      if (display.size>maxBytes) throw Error("변환된 PNG 크기가 8MB를 넘습니다.");
    }
    return {kind,original,display,width,height};
  } catch (error) {
    if (error instanceof DOMException) throw Error("그림을 읽을 수 없습니다. 파일 형식을 확인하세요.");
    throw error;
  } finally {URL.revokeObjectURL(url);}
}
