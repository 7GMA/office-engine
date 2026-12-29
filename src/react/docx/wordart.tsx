/** WordArt of a document on screen (a watermark, "DRAFT"): its text as wide and as high as its shape, as the PDF draws it. */
import { ART_COLOR, artLines } from '../../core/docx/wordart'
import type { WordArt } from '../../core/docx/types'

const PX = 96 / 72

/** `w`, `h`: the shape's size in pt. The browser stretches the text to the width given, whatever font it has. */
export function WordArtView({ wm, w, h }: { wm: WordArt; w: number; h: number }) {
  const [W, H] = [w * PX, h * PX]
  return (
    <svg width={W} height={H} viewBox={`${-W / 2} ${-H / 2} ${W} ${H}`} style={{ position: 'absolute', left: 0, top: 0, overflow: 'visible', pointerEvents: 'none' }} role="img" aria-label={wm.text}>
      <g transform={wm.rot ? `rotate(${wm.rot})` : undefined} opacity={wm.opacity} fill={wm.color ?? ART_COLOR} fontFamily={wm.font} fontWeight={wm.b ? 700 : 400} fontStyle={wm.i ? 'italic' : 'normal'} textAnchor="middle">
        {artLines(wm.text, H).map((l, i) => (
          <text key={i} x={0} y={l.base} fontSize={l.size} textLength={W} lengthAdjust="spacingAndGlyphs">
            {l.text}
          </text>
        ))}
      </g>
    </svg>
  )
}
