import * as React from "react";
import Header from "./Header";
import HeroList, { HeroListItem } from "./HeroList";
import TextInsertion from "./TextInsertion";
import { makeStyles } from "@fluentui/react-components";
import { Ribbon24Regular, LockOpen24Regular, DesignIdeas24Regular } from "@fluentui/react-icons";
import { insertText } from "../taskpane";
import DataEntry from "./DataEntry";
import CellFetcherPage from "./CellFetcher";
import ApiFetcherPage from "./ApiFetcher";

interface AppProps {
  title: string;
}

const useStyles = makeStyles({
  root: {
    minHeight: "100vh",
  },
});

type View = "home" | "dataEntry" | "cellData" | "apiFetch";

const App: React.FC<AppProps> = (props: AppProps) => {
  const styles = useStyles();
  const [view, setView] = React.useState<View>("home");
  // The list items are static and won't change at runtime,
  // so this should be an ordinary const, not a part of state.
  const listItems: HeroListItem[] = [
    {
      icon: <Ribbon24Regular />,
      primaryText: "Achieve more with Office integration",
    },
    {
      icon: <LockOpen24Regular />,
      primaryText: "Unlock features and functionality",
    },
    {
      icon: <DesignIdeas24Regular />,
      primaryText: "Create and visualize like a pro",
    },
  ];

  return (
    <div className={styles.root}>
      {view === "home" ? (
        <>
          <Header
            logo="assets/logo-filled.png"
            title={props.title}
            message="Seek GPT"
            onOpenDataEntry={() => setView("dataEntry")}
            onOpenCellData={() => setView("cellData")}
            onOpenApiFetch={() => setView("apiFetch")}
          />
          {/* <HeroList message="Discover what this add-in can do for you today!" items={listItems} /> */}
          {/* <TextInsertion insertText={insertText} /> */}
        </>
      ) : view === "dataEntry" ? (
        <DataEntry onBack={() => setView("home")} />
      ) : view === "cellData" ? (
        <CellFetcherPage onBack={() => setView("home")} />
      ) : (
        <ApiFetcherPage onBack={() => setView("home")} />
      )}
    </div>
  );
};

export default App;
