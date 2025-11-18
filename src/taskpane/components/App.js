import React, { useState, useEffect } from "react";
import { Button, ButtonType } from "office-ui-fabric-react";
import Header from "./Header";
import HeroList, { HeroListItem } from "./HeroList";
import Progress from "./Progress";
import ReactTooltip from 'react-tooltip';
import { ProgressBar } from 'react-bootstrap';
import 'bootstrap/dist/css/bootstrap.min.css';
import Slider from 'infinite-react-carousel';

/* global Button, console, Excel, Header, HeroList, HeroListItem, Progress */

export default class App extends React.Component {
  constructor(props, context) {
    super(props, context);
    this.state = {
      listItems: []
    };
  }

  componentDidMount() {
    this.setState({
      listItems: [
        {
          icon: "Ribbon",
          primaryText: "Create Excel Prototype",
          color: "white"
        },
        {
          icon: "Ribbon",
          primaryText: "Upload CSV Data",
          color: "white"
        }
      ],
      exampleItems: [
        {
          icon: "Ribbon",
          primaryText: "Excel Prototype",
          color: "white"
        }
      ]
    });
  }

  click = async (current_time_stamp) => {
    try {
      await Excel.run(async context => {

        console.log("timestamp: " + current_time_stamp)
        //Office.context.ui.displayDialogAsync('https://localhost:3000/src/taskpane/dragndrop1.html?current_run_timestamp=' + current_time_stamp, {height: 40, width: 40, displayInIframe: false});
        window.open('https://localhost:3000/src/taskpane/dragndrop1.html?current_run_timestamp=' + current_time_stamp);
        //window.open("https://sciencesheet.auth.us-west-2.amazoncognito.com/login?client_id=10ooagb9jos6fidc3ggll67jrk&response_type=code&scope=openid&redirect_uri=https://localhost:3000/src/taskpane/dragndrop1.html?current_run_timestamp=" + current_time_stamp, "width=100, height=100");

        var globalbucket = "bullsheet"
        var spreadsheetid = "webapp"

        const Bucket = globalbucket;
        const credentialsCognito = new AWS.CognitoIdentityCredentials({IdentityPoolId: 'us-west-2:4a1972cb-1fbf-4fac-a59f-206281ef0055'})
        const regionCognito = 'us-west-2';

        AWS.config = new AWS.Config({region: regionCognito, credentials: credentialsCognito})

        const s3 = new AWS.S3({
          apiVersion: '2006-03-01',
          params: globalbucket
        });

        var sheet = context.workbook.worksheets.getActiveWorksheet();
        var range = sheet.getUsedRange(false);
        range.load("values");
        range.load("formulas");

        return context.sync()
            .then(function () {

              var timestamp = {
                Bucket: "sparksheet",
                Key: spreadsheetid + "/current_run_timestamp.csv",
                Body: `"${JSON.stringify(current_time_stamp)}"`
              }
              s3.putObject(timestamp, function (err, data) {
                if (err) console.log("Upload current run timestamp FAILED!");
                else {
                  console.log(data + "Upload current run timestamp SUCCESS");
                }
              });

              var paramsExcelRange = {
                Bucket: "sparksheet",
                Key: spreadsheetid + "/" + current_time_stamp + "/model/excelrange.json",
                Body: `"${JSON.stringify(range.formulas[1])}"`
              };
              s3.putObject(paramsExcelRange, function (err, data) {
                if (err) console.log("Upload current Excel Range FAILED!"); // an error occurred
                else {
                  console.log(data + "Upload current Excel Range SUCCESS");
                }
              });
              console.log(`Formulas: "${JSON.stringify(range.formulas[0])}"`);

              var paramsExcelHeader = {
                Bucket: "sparksheet",
                Key: spreadsheetid + "/" + current_time_stamp + "/model/header.json",
                Body: `"${JSON.stringify(range.formulas[0])}"`
              };
              s3.putObject(paramsExcelHeader, function (err, data) {
                if (err) console.log("Upload current Excel Header FAILED!"); // an error occurred
                else {
                  console.log(data + "Upload current Excel Header SUCCESS");
                }
              });
              console.log(`Formulas: "${JSON.stringify(range.formulas[1])}"`);

              var paramsStatus = {
                Bucket: "sparksheet",
                Key: spreadsheetid + "/" + current_time_stamp + "/output/status",
                Body: "Deploying Cluster"
              };
              s3.putObject(paramsStatus, function (err, data) {
                if (err) console.log("Upload current Status FAILED!"); // an error occurred
                else {
                  console.log(data + "Upload current Status SUCCESS");
                }
              });
            });



      });
    } catch (error) {
      console.error(error);
    }
  };

  polling = (current_time_stamp) => {

    try {

      var globalbucket = "bullsheet"
      var spreadsheetid = "webapp"
      const credentialsCognito = new AWS.CognitoIdentityCredentials({IdentityPoolId: 'us-west-2:4a1972cb-1fbf-4fac-a59f-206281ef0055'})
      const regionCognito = 'us-west-2';

      AWS.config = new AWS.Config({region: regionCognito, credentials: credentialsCognito})

      const s3 = new AWS.S3({
        apiVersion: '2006-03-01',
        params: globalbucket
      });

      function sleep (time) {
        return new Promise((resolve) => setTimeout(resolve, time));
      }

        var params = {
          Bucket: "sparksheet",
          Key: spreadsheetid + "/" + current_time_stamp + "/output/" + "output.csv"
        };
        var feedbacking = document.getElementById('feedbacking');
        var feedbackingNode = document.createElement('div');
        var progressing = document.getElementById('progressing');
        var progressingNode = document.createElement('div');


        progressingNode.innerHTML = '<div><p>  </p></div><div class="loader" id="test">Loading...</div>';
        progressing.appendChild(progressingNode);
        //progressing.removeChild(progressingNode);

      // Greet the World every second

      let i = 0;
      let j = 0;


      var poll = (promiseFn, time) => promiseFn().then(
          sleep(100).then(() => {poll(promiseFn, time)}))

      poll(() => new Promise(() => {

        var downloading = document.getElementById('downloading');
        var downloadingNode = document.createElement('div');

        if (j == 0) {
          s3.getObject(params, function (err, data) {

            console.log("Attempting to download: " + globalbucket + "/" + spreadsheetid + "/" + "output.csv");
            i = i + 1;
            if (err) {

              console.log("Download current run timestamp FAILED!");
              console.log("File not ready: " + i);

              var paramsStatus = {
                Bucket: "sparksheet",
                Key: spreadsheetid + "/" + current_time_stamp + "/output/" + "status"
              };

              s3.getObject(paramsStatus, function (err, data) {

                if (err) {
                  console.log("Download current status FAILED!");
                }
                else {
                  console.log("Status = " + data.Body.toString('ascii'));
                  sleep(100).then(() => {
                    progressingNode.innerHTML =  data.Body.toString('ascii');
                  });
                }
              });

            } else {

              j = 1;
              console.log("SpreadsheetID: " + spreadsheetid);
              console.log("Metadata = " + data.ContentLength);
              console.log("Data = " + data.Body.toString('ascii'));
              console.log("File READY: " + i);


              var blob = new Blob([data.Body], {type: 'text/csv'});

              var url = s3.getSignedUrl('getObject', params);

              if (window.navigator.msSaveBlob) { // IE
                console.log("IE: ");
                window.navigator.msSaveOrOpenBlob(blob, fileName)
              } else { // Every other browser


                progressing.removeChild(progressingNode);
                var url = s3.getSignedUrl('getObject', params);
                console.log('The URL is', url);

                console.log("Inside sleep, timestamp: " + current_time_stamp);
                downloadingNode.innerHTML = '<a href=' + url + ' download="output.csv" target="_blank" title="run-" + current_time_stamp style="color:white">Download Resultset';
                downloading.appendChild(downloadingNode);
              }
            }
          });
        }
        else {
          console.log("inside outer else");
          return
        }
      }), 1000)

    }
    catch (error) {
      console.error(error);
      console.log("Skipped if-else")
    }
}



  wrapperFunction = () => {
    this.setState({
      isButtonDisabled: true
    });
    var current_time_stamp = Date.now();
    this.click(current_time_stamp);
    this.polling(current_time_stamp);

  }

  render() {

    const testData = [
      { bgcolor: "#6a1b9a", completed: 60 },
    ];

    var carouselSettings = {
      dots:true,
      autoplay:true,
      arrows:false,
      autoplaySpeed: 3000,
      appendDots: dots => (
          <div
              style={{
                color: "white",
              }}
          >
            <ul style={{ margin: "0px" }}> {dots} </ul>
          </div>
      )

    };

    const { title, isOfficeInitialized } = this.props;

    if (!isOfficeInitialized) {
      return (
          <Progress title={title} logo="assets/logo-filled.png" message="Please sideload your addin to see app body." />
      );
    }



    return (

        <div className="ms-welcome">

          <Header message="Generate ML apps from spreadsheet models, in one click!"  logo="https://static.wixstatic.com/media/ec5108_4f9937103c794147b30ec573684fe5bb~mv2.png/v1/fill/w_220,h_231,al_c,usm_0.66_1.00_0.01/sparksheet-iso_1.png" alt="Sciencesheet Inc." style="float:right;width:60px;height:60px;" title="Sciencesheet Inc."/>

          <HeroList message="How to run Sciencesheet:" items={this.state.listItems}>

            <button onClick={() => window.location.reload(false)} disabled={!this.state.isButtonDisabled}>                 &#x21bb;</button>

            <p className="ms-font-l">
            </p>
            <Button
                className="ms-welcome__action"
                buttonType={ButtonType.hero}
                iconProps={{ iconName: "ChevronRight" }}
                onClick={this.wrapperFunction}
                disabled={this.state.isButtonDisabled}

            >
              Run
            </Button>

            <p>

            </p>
            <p>

            </p>



            <div id="feedbacking">
            </div>

            <div id="progressing">
            </div>

            <div id="downloading">
            </div>


            <p>

            </p>
            <p>

            </p>
            <p>

            </p>
            <p>

            </p>
            <p>

            </p>
            <p>

            </p>
            <p>

            </p>
            <p>

            </p>
            <p>

            </p>
            <p>

            </p>

            {this.state.isButtonDisabled &&
            <div className="progressBar">
              <Slider {...carouselSettings}>
                <div>

                  <p>Loading Excel Prototype</p>
                  <ProgressBar now={5} variant="danger" animated />
                </div>
                <div>
                  <p>Deploying Spark Cluster</p>
                  <ProgressBar now={25} variant="danger" animated />
                </div>
                <div>
                  <p>Loading Training Data</p>
                  <ProgressBar now={40} variant="danger" animated />
                </div>
                <div>
                  <p>Generating Scala Code</p>
                  <ProgressBar now={65} variant="danger" animated />
                </div>
                <div>
                  <p>Processing Training Data</p>
                  <ProgressBar now={80} variant="danger" animated />
                </div>
                <div>
                  <p>Saving Results</p>
                  <ProgressBar now={100} variant="danger" animated />
                </div>

              </Slider>
            </div>}

            <p>

            </p>
            <p>

            </p>


          </HeroList>

        </div>


    );
  }
}
