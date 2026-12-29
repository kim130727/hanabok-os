import type { HanabokModuleId } from "../tenant/types";

export function ModuleArt({ id }: { id: HanabokModuleId }) {
  return (
    <svg aria-hidden="true" viewBox="0 0 340 180" className="portal-art">
      <circle cx="170" cy="92" r="74" fill="white" opacity=".46" />
      <g fill="currentColor" opacity=".26">
        <circle cx="67" cy="115" r="5" /><circle cx="263" cy="56" r="6" />
        <path d="M85 40l3 9 9 3-9 3-3 9-3-9-9-3 9-3zm177 70 3 8 8 3-8 3-3 8-3-8-8-3 8-3z"/>
        <ellipse cx="170" cy="151" rx="78" ry="4" opacity=".5"/>
      </g>
      {id === "office" && <>
        <path fill="#477bd1" d="M100 136V65q0-9 9-9h34l13 13h68q9 0 9 9v58z"/>
        <g transform="rotate(9 170 80)">
          <rect x="131" y="29" width="83" height="99" rx="7" fill="white" stroke="#bcd7ff" strokeWidth="2"/>
          <path stroke="#7cadf5" strokeWidth="6" strokeLinecap="round" d="M147 49h26m-26 15h49m-49 14h38"/>
        </g>
        <path fill="#70acff" d="M95 86h141q7 0 5 8l-9 46q-1 7-9 7H110q-8 0-10-8l-11-45q-2-8 6-8"/>
        <rect x="113" y="101" width="32" height="7" rx="3" fill="white"/>
        <g transform="rotate(36 217 99)">
          <rect x="209" y="41" width="17" height="91" rx="5" fill="#ffc949"/>
          <path fill="#fff3cf" d="M209 129h17l-8 19z"/><path stroke="#254879" strokeWidth="5" d="M209 56h17m-11 87h5"/>
        </g>
      </>}
      {id === "erp" && <>
        <rect x="111" y="35" width="102" height="114" rx="10" fill="#df932d"/>
        <rect x="119" y="43" width="86" height="98" rx="5" fill="white"/>
        <path fill="#385578" d="M139 33h13a10 10 0 0 1 20 0h13v17h-46z"/>
        <path stroke="#ffd279" strokeWidth="11" d="M141 101V85m19 16V73m19 28V62"/>
        <path stroke="#adc3db" strokeWidth="5" strokeLinecap="round" d="M138 114h41m-41 11h25"/>
        <circle cx="213" cy="118" r="31" fill="#ffbb37" stroke="#ffedbd" strokeWidth="4"/>
        <path d="M200 118l9 9 17-19" fill="none" stroke="white" strokeWidth="7" strokeLinecap="round" strokeLinejoin="round"/>
      </>}
      {id === "members" && <>
        {([ [123,90,"#51b4a2"], [217,90,"#6cb6d0"], [170,69,"#198476"] ] as const).map(([x,y,color]) =>
          <g transform={`translate(${x} ${y}) scale(${x === 170 ? 1.35 : 1})`} key={x} fill={color} stroke="#e8faf4" strokeWidth="4">
            <path d="M-34 46a34 28 0 0 1 68 0v5q0 7-7 7h-54q-7 0-7-7z"/>
            <circle r="21"/>
          </g>
        )}
        <path fill="white" d="M170 133l-12-12c-8-10 5-18 12-10 7-8 20 0 12 10z"/>
      </>}
    </svg>
  );
}
