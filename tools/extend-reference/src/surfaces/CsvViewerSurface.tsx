import { CsvViewer } from "../upstream/components/extend/csv-viewer";
import { ParityCell } from "../parity/ParitySurface";

const CSV = [
  "Name,Team,Amount,Notes",
  'Alice,Alpha,"1,200",First row',
  "Bob,Beta,900,Second row",
  "Carla,Alpha,1500,Third row",
].join("\n");

export function CsvViewerSurface({ cellWidth }: { cellWidth: number }) {
  return (
    <ParityCell state="default" matrixState="default" width={cellWidth}>
      <div style={{ width: "100%", maxWidth: cellWidth, height: 560 }}>
        <CsvViewer data={CSV} search className="h-full" />
      </div>
    </ParityCell>
  );
}
