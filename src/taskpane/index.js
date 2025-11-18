import "office-ui-fabric-react/dist/css/fabric.min.css";
import App from "./components/App";
import { AppContainer } from "react-hot-loader";
import { initializeIcons } from "office-ui-fabric-react/lib/Icons";
import ReactDOM from "react-dom";
import React, {useEffect, useRef, useState} from "react";
import { FaStar } from "react-icons/fa";
import {createArray} from "@uifabric/utilities";
import {Counter} from "./components/Counter";

/* global AppCpntainer, Component, document, Office, module, React, require */

export default function StarRating() {
    return [
        <FaStar color="red" />,
        <FaStar color="red" />,
        <FaStar color="red" />,
        <FaStar color="grey" />,
        <FaStar color="grey" />
    ];
}


initializeIcons();

let isOfficeInitialized = false;

const title = "Bullsheet";

const render = Component => {
  ReactDOM.render(
    <AppContainer>
      <Component title={title} isOfficeInitialized={isOfficeInitialized} />
    </AppContainer>,
    document.getElementById("container"),
);
};

/* Render application after Office initializes */
Office.initialize = () => {
  isOfficeInitialized = true;
  render(App);
   // render(Counter);
};

/* Initial render showing a progress bar */
render(App);
//render(Counter);

if (module.hot) {
  module.hot.accept("./components/App", () => {
    const NextApp = require("./components/App").default;
    render(NextApp);
  });
}
