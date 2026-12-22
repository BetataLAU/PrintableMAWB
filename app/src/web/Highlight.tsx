/** Wraps search hits in <mark> while keeping the original casing. */

import { splitHighlight } from '../shared/search';

interface HighlightProps {
  text: string;
  query: string;
}

export function Highlight({ text, query }: HighlightProps): JSX.Element {
  return (
    <>
      {splitHighlight(text, query).map((segment, index) =>
        segment.match ? <mark key={index}>{segment.text}</mark> : segment.text,
      )}
    </>
  );
}
