// The add-in's own row icons
const Line = ({ size = 14, d }) => <svg viewBox="0 0 16 16" width={size} height={size} fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d={d} /></svg>;
export const ChevronUp = () => <Line d="M4 10l4-4 4 4" />;
export const ChevronDown = () => <Line d="M4 6l4 4 4-4" />;
export const X = () => <Line size={16} d="M4.5 4.5l7 7M11.5 4.5l-7 7" />;
export const GripVertical = () => <svg viewBox="0 0 10 16" width="10" height="16" fill="currentColor" aria-hidden="true">{[4, 8, 12].flatMap(y => [3, 7].map(x => <circle key={x + "," + y} cx={x} cy={y} r="1.2" />))}</svg>;
