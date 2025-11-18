import * as React from "react";
import ReactTooltip from "react-tooltip";

export default class HeroList extends React.Component {
  render() {
    const { children, items, message } = this.props;

    const listItems = items.map((item, index) => (
      <li className="ms-ListItem" key={index}>
        <i className={`ms-Icon ms-Icon--${item.icon}`}></i>
        <span className="ms-font-m ms-fontColor-white">{item.primaryText}</span>
      </li>
    ));
    return (
      <main className="ms-welcome__main">
          <h2 className="ms-font-xl ms-fontWeight-regular ms-fontColor-white ms-u-slideUpIn20"><bold>{message}</bold></h2>
        <ul className="ms-List ms-welcome__features ms-u-slideUpIn10">
            {listItems.map(function (value, index, array) {

                return <a href="https://localhost:3000/src/taskpane/dragndrop1.html" target="_blank" style={{ textDecoration: 'none' }} key={index}>{value}</a>
            })
            }</ul>

        {children}
      </main>
    );
  }
}

{/*
<a data-tip data-for='happyFace'> <h2 className="ms-font-xl ms-fontWeight-regular ms-fontColor-white ms-u-slideUpIn20"><bold>{message}</bold></h2> </a>
            <ReactTooltip id='happyFace' type='error'>
                <span>Show happy face</span>
            </ReactTooltip>
*/}
