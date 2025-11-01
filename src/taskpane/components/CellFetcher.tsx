import * as React from "react";
import { Button, makeStyles, Spinner } from "@fluentui/react-components";
import { aiSummary } from "../../utils/aiHelper";

export interface CellFetcherPageProps {
  onBack: () => void;
}

const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    justifyContent: "center",
    minHeight: "100vh",
    gap: "12px",
    padding: "16px",
  },
  actions: {
    display: "flex",
    gap: "8px",
    marginTop: "8px",
  },
  box: {
    maxWidth: "520px",
    width: "100%",
  },
  status: {
    minHeight: "20px",
    maxWidth: "520px",
    textAlign: "center",
  },
  outputBox: {
    marginTop: "12px",
    border: "1px solid #ccc",
    borderRadius: "8px",
    padding: "8px",
    backgroundColor: "#f9f9f9",
  },
});

const CellFetcherPage: React.FC<CellFetcherPageProps> = ({ onBack }) => {
  const styles = useStyles();
  const [cellValue, setCellValue] = React.useState<string>("");
  const [cellAddress, setCellAddress] = React.useState<string>("");
  const [summary, setSummary] = React.useState<string>("");
  const [status, setStatus] = React.useState<string>("");
  const [loading, setLoading] = React.useState<boolean>(false);

  const fetchCellData = async () => {
    setStatus("");
    setSummary("");
    try {
      await Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        range.load(["address", "values"]);
        await context.sync();
        setCellValue(range.values[0][0]?.toString() ?? "");
        setCellAddress(range.address);
      });
    } catch (error) {
      console.error(error);
      setStatus("❌ Error fetching cell data. Select a single cell and try again.");
      setCellValue("");
      setCellAddress("");
    }
  };

  const summarizeCellText = async () => {
    if (!cellValue.trim()) {
      setStatus("⚠️ No text in selected cell to summarize.");
      return;
    }

    setLoading(true);
    setStatus("");
    setSummary("");

    try {
      const result = await aiSummary(cellValue);
      const summarized = result.response;
      setSummary(summarized);

      // ✍️ Optional: insert below selected cell
      await Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        const target = range.getOffsetRange(1, 0);
        target.values = [[summarized]];
        await context.sync();
      });

      setStatus("✅ Summary generated and inserted below cell!");
    } catch (error) {
      console.error(error);
      setStatus("❌ Failed to summarize text.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className={styles.container}>
      <div className={styles.actions}>
        <Button onClick={onBack}>Back</Button>
        <Button appearance="primary" onClick={fetchCellData}>
          Fetch Selected Cell Data
        </Button>
      </div>

      <div className={styles.box}>
        {cellAddress && (
          <>
            <p><strong>Cell Address:</strong> {cellAddress}</p>
            <p><strong>Cell Value:</strong> {cellValue}</p>

            <Button
              appearance="primary"
              disabled={loading}
              onClick={summarizeCellText}
            >
              {loading ? "Summarizing..." : "Summarize with AI"}
            </Button>

            {loading && <Spinner label="Summarizing..." />}

            {summary && (
              <div className={styles.outputBox}>
                <strong>AI Summary:</strong>
                <p>{summary}</p>
              </div>
            )}
          </>
        )}

        {!cellAddress && !status && (
          <p>Select a cell in Excel, then click <strong>Fetch Selected Cell Data</strong>.</p>
        )}

        {status && <div className={styles.status}>{status}</div>}
      </div>
    </div>
  );
};

export default CellFetcherPage;
