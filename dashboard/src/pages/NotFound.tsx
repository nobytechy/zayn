import { Link } from "react-router";
import { Empty } from "../components/ui";

export default function NotFound() {
  return (
    <>
      <Empty text="This page doesn't exist." icon="search" />
      <p className="center"><Link className="button primary" to="/">Back to the dashboard</Link></p>
    </>
  );
}
