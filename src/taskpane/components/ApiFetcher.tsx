import * as React from "react";
import { Button, Input, makeStyles } from "@fluentui/react-components";

export interface ApiFetcherPageProps {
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
	row: {
		maxWidth: "640px",
		width: "100%",
		display: "flex",
		flexDirection: "column",
		gap: "8px",
	},
	actions: {
		display: "flex",
		gap: "8px",
		marginTop: "4px",
	},
	status: {
		minHeight: "20px",
		maxWidth: "640px",
		textAlign: "center",
	},
});

const ApiFetcherPage: React.FC<ApiFetcherPageProps> = ({ onBack }: ApiFetcherPageProps) => {
  const styles = useStyles();
  const [apiUrl, setApiUrl] = React.useState<string>("");
  const [fetched, setFetched] = React.useState<string>("");
  const [isLoading, setIsLoading] = React.useState<boolean>(false);
  const [status, setStatus] = React.useState<string>("");

  const fetchFromApi = async () => {
    if (!apiUrl) {
      setStatus("Enter the DummyJSON API URL.");
      return;
    }
    setIsLoading(true);
    setStatus("");
    setFetched("");
    try {
      const res = await fetch(apiUrl);
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      const data = await res.json();
      const jsonText = JSON.stringify(data, null, 2);
      setFetched(jsonText);
      // @ts-ignore
      await Excel.run(async (context: any) => {
        const range = context.workbook.getSelectedRange();
        range.values = [[jsonText]];
        await context.sync();
      });
      setStatus("Fetched and inserted into selected cell");
    } catch (e) {
      setStatus("Failed to fetch. Check the URL and try again.");
    } finally {
      setIsLoading(false);
    }
  };

  return (
    <div className={styles.container}>
      <div className={styles.actions}>
        <Button onClick={onBack}>Back</Button>
      </div>
      <div className={styles.row}>
        <p>Use this for API : https://dummyjson.com/users/1</p>
        <Input
          placeholder="https://dummyjson.com/users/1"
          value={apiUrl}
          onChange={(e) => setApiUrl((e.target as HTMLInputElement).value)}
        />
        <div className={styles.actions}>
          <Button appearance="primary" onClick={fetchFromApi} disabled={isLoading}>
            {isLoading ? "Fetching..." : "Fetch and Insert"}
          </Button>
        </div>
      </div>
      <div className={styles.status}>{status}</div>
    </div>
  );
};

export default ApiFetcherPage;


