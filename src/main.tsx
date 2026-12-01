import React from "react";
import ReactDOM from "react-dom/client";
import App from "./App";
import "./styles.css";
import { initZohoWidget, primePagesCrmUsersBootstrap } from "./zoho";

primePagesCrmUsersBootstrap();
void initZohoWidget();

ReactDOM.createRoot(document.getElementById("root")!).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>,
);
