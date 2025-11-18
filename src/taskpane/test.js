window.localStorage.setItem('darkmode', false)

function darkModeHandler() {
    let state = document.querySelector(".input-check");
    if (window.localStorage.getItem("darkmode") === null) {
        window.localStorage.setItem("darkmode", true);
    } else {
        if (window.localStorage.getItem("darkmode") === "true") {
            let state = document.querySelector(".input-check");
            state.checked = true;
            document.body.classList.add("dark-mode");
        } else {
            state.checked = false;
            document.body.classList.remove("dark-mode");
        }
    }

    document.querySelector(".input-check").addEventListener("click", () => {
        if (window.localStorage.getItem("darkmode") === "true") {
            window.localStorage.setItem("darkmode", "false");
            document.body.classList.remove("dark-mode");
        } else {
//                document.querySelector('.header').style="display:none";
            window.localStorage.setItem("darkmode", "true");
            document.body.classList.add("dark-mode");
        }
    });
}

darkModeHandler();

document.querySelector(".how-to-run-text").addEventListener("mouseenter", function () {
    document.querySelector(".popover-container").style = "display: inline-block"
});

document.querySelector(".how-to-run-text").addEventListener("mouseleave", function () {
    document.querySelector(".popover-container").style = "display: none"
});

Office.onReady().then(function () {
    if (!Office.context.requirements.isSetSupported("ExcelApi", "1.7")) {
        console.log("Sorry, this add-in only works with newer versions of Excel.");
    }
});

var current_time_stamp = Date.now();

wrapperFunction = () => {
    this.click(current_time_stamp);
    this.polling(current_time_stamp);
};

click = async (current_time_stamp) => {
    try {
        await Excel.run(async (context) => {
            console.log("timestamp: " + current_time_stamp);
            //Office.context.ui.displayDialogAsync('https://localhost:3000/src/taskpane/dragndrop1.html?current_run_timestamp=' + current_time_stamp, {height: 40, width: 40, displayInIframe: false});
            //window.open(s
            //window.open("https://sciencesheet.auth.us-west-2.amazoncognito.com/login?client_id=10ooagb9jos6fidc3ggll67jrk&response_type=code&scope=openid&redirect_uri=https://localhost:3000/src/taskpane/dragndrop1.html?current_run_timestamp=" + current_time_stamp, "width=100, height=100");

            var globalbucket = "sparksheet";
            var spreadsheetid = "webapp";

            const Bucket = globalbucket;
            const credentialsCognito = new AWS.CognitoIdentityCredentials({
                IdentityPoolId: "us-west-2:4a1972cb-1fbf-4fac-a59f-206281ef0055",
            });
            const regionCognito = "us-west-2";

            AWS.config = new AWS.Config({
                region: regionCognito,
                credentials: credentialsCognito,
            });

            const s3 = new AWS.S3({
                apiVersion: "2006-03-01",
                params: globalbucket,
            });

            var sheet = context.workbook.worksheets.getActiveWorksheet();
            var range = sheet.getUsedRange(false);
            range.load("values");
            range.load("formulas");

            return context.sync().then(function () {
                var timestamp = {
                    Bucket: "sparksheet",
                    Key: spreadsheetid + "/current_run_timestamp.csv",
                    Body: `"${JSON.stringify(current_time_stamp)}"`,
                };
                s3.putObject(timestamp, function (err, data) {
                    if (err) console.log("Upload current run timestamp FAILED!");
                    else {
                        console.log(data + "Upload current run timestamp SUCCESS");
                    }
                });

                var paramsExcelRange = {
                    Bucket: "sparksheet",
                    Key:
                        spreadsheetid + "/" + current_time_stamp + "/model/formulas.excel",
                    Body: `"${JSON.stringify(range.formulas[1])}"`,
                };
                s3.putObject(paramsExcelRange, function (err, data) {
                    if (err) console.log("Upload current Excel Range FAILED!");
                    // an error occurred
                    else {
                        console.log(data + "Upload current Excel Range SUCCESS");
                    }
                });
                console.log(`Formulas: "${JSON.stringify(range.formulas[0])}"`);

                var paramsExcelHeader = {
                    Bucket: "sparksheet",
                    Key: spreadsheetid + "/" + current_time_stamp + "/model/header",
                    Body: `"${JSON.stringify(range.formulas[0])}"`,
                };
                s3.putObject(paramsExcelHeader, function (err, data) {
                    if (err) console.log("Upload current Excel Header FAILED!");
                    // an error occurred
                    else {
                        console.log(data + "Upload current Excel Header SUCCESS");
                    }
                });
                console.log(`Formulas: "${JSON.stringify(range.formulas[1])}"`);

                var paramsStatus = {
                    Bucket: "sparksheet",
                    Key: spreadsheetid + "/" + current_time_stamp + "/output/status",
                    Body: "Deploying Cluster",
                };
                s3.putObject(paramsStatus, function (err, data) {
                    if (err) console.log("Upload current Status FAILED!");
                    // an error occurred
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
        var globalbucket = "sparksheet";
        var spreadsheetid = "webapp";
        const credentialsCognito = new AWS.CognitoIdentityCredentials({
            IdentityPoolId: "us-west-2:4a1972cb-1fbf-4fac-a59f-206281ef0055",
        });
        const regionCognito = "us-west-2";

        AWS.config = new AWS.Config({
            region: regionCognito,
            credentials: credentialsCognito,
        });

        const s3 = new AWS.S3({
            apiVersion: "2006-03-01",
            params: globalbucket,
        });

        function sleep(time) {
            return new Promise((resolve) => setTimeout(resolve, time));
        }

        var params = {
            Bucket: "sparksheet",
            Key: spreadsheetid + "/" + current_time_stamp + "/output/" + "output.csv",
        };
        var feedbacking = document.getElementById("feedbacking");
        var feedbackingNode = document.createElement("p");
        var progressing = document.getElementById("progressing");
        var progressingNode = document.createElement("p");

        var dropping = document.getElementById("drop");
        var droppingNode = document.createElement("div");

        //dropping.removeChild(droppingNode);
        droppingNode.innerHTML = "<div> substitution! </div>";
        dropping.appendChild(droppingNode);

        //progressingNode.innerHTML =
        //    '<div><p>  </p></div><div class="loader" id="test">Loading...</div>';
        //progressing.appendChild(progressingNode);
        //progressing.removeChild(progressingNode);

        // Greet the World every second

        let i = 0;
        let j = 0;

        var poll = (promiseFn, time) =>
            promiseFn().then(
                sleep(10000).then(() => {
                    poll(promiseFn, time);
                })
            );

        poll(
            () =>
                new Promise(() => {
                    var downloading = document.getElementById("list");
                    var downloadingNode = document.createElement("p");

                    if (j == 0) {
                        s3.getObject(params, function (err, data) {
                            console.log(
                                "Attempting to download: " +
                                globalbucket +
                                "/" +
                                spreadsheetid +
                                "/" +
                                "output.csv"
                            );
                            i = i + 1;
                            if (err) {
                                console.log("Download current run timestamp FAILED!");
                                console.log("File not ready: " + i);

                                var paramsStatus = {
                                    Bucket: "sparksheet",
                                    Key:
                                        spreadsheetid +
                                        "/" +
                                        current_time_stamp +
                                        "/output/" +
                                        "status",
                                };

                                s3.getObject(paramsStatus, function (err, data) {
                                    if (err) {
                                        console.log("Download current status FAILED!");
                                    } else {
                                        console.log("Status = " + data.Body.toString("ascii"));
                                        sleep(100).then(() => {
                                            progressingNode.innerHTML =
                                                '<p style="color:white;">' +
                                                data.Body.toString("ascii");
                                            +"</p>";
                                        });
                                    }
                                });
                            } else {
                                j = 1;
                                console.log("SpreadsheetID: " + spreadsheetid);
                                console.log("Metadata = " + data.ContentLength);
                                console.log("Data = " + data.Body.toString("ascii"));
                                console.log("File READY: " + i);

                                var blob = new Blob([data.Body], {type: "text/csv"});

                                var url = s3.getSignedUrl("getObject", params);

                                if (window.navigator.msSaveBlob) {
                                    // IE
                                    console.log("IE: ");
                                    window.navigator.msSaveOrOpenBlob(blob, fileName);
                                } else {
                                    // Every other browser

                                    progressing.removeChild(progressingNode);
                                    var url = s3.getSignedUrl("getObject", params);
                                    console.log("The URL is", url);

                                    console.log("Inside sleep, timestamp: " + current_time_stamp);
                                    downloadingNode.innerHTML =
                                        "<a href=" +
                                        url +
                                        ' download="output.csv" target="_blank" title="run-" + current_time_stamp style="color:white">Download Resultset';
                                    downloading.appendChild(downloadingNode);
                                }
                            }
                        });
                    } else {
                        console.log("inside outer else");
                        return;
                    }
                }),
            10000
        );
    } catch (error) {
        console.error(error);
        console.log("Skipped if-else");
    }
};

/*********/

var globalbucket = "sparksheet";
var spreadsheetid = "webapp";

console.log("Current run = " + current_time_stamp);

const Bucket = globalbucket;
const credentialsCognito = new AWS.CognitoIdentityCredentials({
    IdentityPoolId: "us-west-2:4a1972cb-1fbf-4fac-a59f-206281ef0055",
});
const regionCognito = "us-west-2";

AWS.config = new AWS.Config({
    region: regionCognito,
    credentials: credentialsCognito,
});

const s3 = new AWS.S3({
    apiVersion: "2006-03-01",
    params: globalbucket,
});

var paramsSpreadsheetID = {
    Bucket: "sparksheet",
    Key: spreadsheetid + "." + "id",
};

var paramsTimestamp = {
    Bucket: "sparksheet",
    Key: spreadsheetid + "/current_run_timestamp.csv",
};

/*
s3.putObject(paramsSpreadsheetID, function (err, data) {
if (err) console.log("Failed uploading spreadsheetid.train"); // an error occurred
else {
console.log("Uploading spreadsheetid.train");
}
});
*/

var drop = document.getElementById("drop");
//var list = document.getElementById("list");
var list = document.querySelector("#drop");

function cancel(e) {
    e.preventDefault();
    return false;
}

function handleDrop(e) {
    e.preventDefault();
    var dt = e.dataTransfer;
    var files = dt.files;
    for (var i = 0; i < files.length; i++) {
        var file = files[i];
        var reader = new FileReader();
        reader.addEventListener("loadend", function (e) {
            var progressNode = document.createElement("p");

            progressNode.innerHTML = '<p class="loader" id="test">Loading...</p>';

            list.appendChild(progressNode);

            s3.putObject(
                {
                    Bucket: globalbucket,
                    Key:
                        spreadsheetid +
                        "/" +
                        current_time_stamp +
                        "/data/" +
                        file.name +
                        ".data",
                    //ACL: 'public-read',
                    Body: new Blob([reader.result], {type: file.type}),
                },
                function (err) {
                    if (err) {
                        console.log("This Error: " + err);
                    } else {
                        console.log("File lines: " + file.size);
                        var uploadedFileNode = document.createElement("p");
                        console.log(
                            "//s3.amazonaws.com/sparksheet/" +
                            spreadsheetid +
                            "/" +
                            current_time_stamp +
                            "/" +
                            file.name
                        );
                        uploadedFileNode.innerHTML =
                            '<a href="//s3.amazonaws.com/sparksheet/' +
                            spreadsheetid +
                            "/" +
                            current_time_stamp +
                            "/data/" +
                            file.name +
                            ".data" +
                            '" style="color:white;">' +
                            file.name +
                            "</a>";
                        //list.appendChild(uploadedFileNode);
                        var element = document.getElementById("test");
                        element.parentNode.removeChild(element);
                        window.location.href =
                            "https://localhost:3000/src/taskpane/taskpane2.html?current_run_timestamp=" +
                            current_time_stamp +
                            "&uploaded_file_name=" +
                            file.name;

                        // sleep time expects milliseconds
                        function sleep(time) {
                            return new Promise((resolve) => setTimeout(resolve, time));
                        }

                        // Usage!
                        sleep(2000).then(() => {
                            window.close();
                        });
                    }
                }
            ).then(function () {
                var uploadedFileNode = document.createElement("p");
                uploadedFileNode.innerHTML =
                    '<p></p><a href=a href="//s3.amazonaws.com/sparksheet/' +
                    current_time_stamp +
                    "/data/" +
                    file.name +
                    '">' +
                    file.name +
                    ".data" +
                    "</a>";
                list.appendChild(uploadedFileNode);

                // sleep time expects milliseconds
                function sleep(time) {
                    return new Promise((resolve) => setTimeout(resolve, time));
                }

                // Usage!
                sleep(2000).then(() => {
                    window.close();
                });
            });
        });
        reader.readAsArrayBuffer(file);
    }
    return false;
}

// Tells the browser that we *can* drop on this target
drop.addEventListener("dragenter", cancel);
drop.addEventListener("dragover", cancel);
drop.addEventListener("drop", handleDrop);


function darkModeHandler() {
    let state = document.querySelector(".input-check");
    if (window.localStorage.getItem("darkmode") === null) {
        window.localStorage.setItem("darkmode", true);
    } else {
        if (window.localStorage.getItem("darkmode") === "true") {
            let state = document.querySelector(".input-check");
            state.checked = true;
            document.body.classList.add("dark-mode");
        } else {
            state.checked = false;
            document.body.classList.remove("dark-mode");
        }
    }

    document.querySelector(".input-check").addEventListener("click", () => {
        if (window.localStorage.getItem("darkmode") === "true") {
            window.localStorage.setItem("darkmode", "false");
            document.body.classList.remove("dark-mode");
        } else {
//                document.querySelector('.header').style="display:none";
            window.localStorage.setItem("darkmode", "true");
            document.body.classList.add("dark-mode");
        }
    });
}

darkModeHandler();

document.querySelector(".how-to-run-icon").addEventListener("mouseenter", function () {
    document.querySelector(".popover-container").style = "display: inline-block"
});

document.querySelector(".how-to-run-icon").addEventListener("mouseleave", function () {
    document.querySelector(".popover-container").style = "display: none"
});
Office.onReady()
    .then(function () {
        if (!Office.context.requirements.isSetSupported('ExcelApi', '1.7')) {
            console.log("Sorry, this add-in only works with newer versions of Excel.");
        }
    });

var urlParams = new URLSearchParams(window.location.search);
var current_time_stamp = urlParams.get('current_run_timestamp');
var uploadedFileLink = urlParams.get('uploaded_file_name');

wrapperFunction = () => {
    var list = document.getElementById('list');
    var uploadedFileNode = document.createElement('p');
    uploadedFileNode.innerHTML = 'Prueba'//'Hello world' + uploadedFileLink;
    list.appendChild(uploadedFileNode);

    this.click(current_time_stamp);
    this.polling(current_time_stamp);

    console.log("Link = " + uploadedFileLink)

}

click = async (current_time_stamp) => {
    try {
        await Excel.run(async context => {

            console.log("timestamp: " + current_time_stamp)
            //Office.context.ui.displayDialogAsync('https://localhost:3000/src/taskpane/dragndrop1.html?current_run_timestamp=' + current_time_stamp, {height: 40, width: 40, displayInIframe: false});
            //window.open('https://localhost:3000/src/taskpane/dragndrop1.html?current_run_timestamp=' + current_time_stamp);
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
                        Key: spreadsheetid + "/" + current_time_stamp + "/model/formulas.excel",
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
                        Key: spreadsheetid + "/" + current_time_stamp + "/model/header",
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

        function sleep(time) {
            return new Promise((resolve) => setTimeout(resolve, time));
        }

        var params = {
            Bucket: "sparksheet",
            Key: spreadsheetid + "/" + current_time_stamp + "/output/" + "output.csv"
        };
        var feedbacking = document.getElementById('feedbacking');
        var feedbackingNode = document.createElement('p');
        var progressing = document.getElementById('progressing');
        var progressingNode = document.createElement('p');

        var dropping = document.getElementById('drop');
        var droppingNode = document.createElement('div');

        //dropping.removeChild(droppingNode);
        droppingNode.innerHTML = '<div> substitution! </div>';
        dropping.appendChild(droppingNode);


        progressingNode.innerHTML = '<div><p>  </p></div><div class="loader" id="test">Loading...</div>';
        progressing.appendChild(progressingNode);
        //progressing.removeChild(progressingNode);

        // Greet the World every second

        let i = 0;
        let j = 0;


        var poll = (promiseFn, time) => promiseFn().then(
            sleep(10000).then(() => {
                poll(promiseFn, time)
            }))

        poll(() => new Promise(() => {

            var downloading = document.getElementById('list');
            var downloadingNode = document.createElement('p');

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
                            } else {
                                console.log("Status = " + data.Body.toString('ascii'));
                                sleep(100).then(() => {
                                    progressingNode.innerHTML = '<p style="color:white;">' + data.Body.toString('ascii');
                                    +'</p>';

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
            } else {
                console.log("inside outer else");
                return
            }
        }), 10000)

    } catch (error) {
        console.error(error);
        console.log("Skipped if-else")
    }
}

/*********/

var list = document.getElementById('drop');
var uploadedFileNode = document.createElement('div');
uploadedFileNode.id = "upload-container";
uploadedFileNode.style = 'height: 35%; border: 2px dashed #97A6BA; display: flex; flex-direction: column; justify-content: center; text-align: center; border-radius: 8px; margin-top: 13%';
uploadedFileNode.innerHTML =
    '                <p class="button-text" style="display: inline !important; width: auto; display: flex; align-items: center">' +
    '                <img src = "https://static.wixstatic.com/media/8caea9_deb4de3d40b4485f8647f36511dfe6ec~mv2.png"\n' +
    '                     alt = "File download"\n' +
    '                     style="width: 10%"/>\n' +
    uploadedFileLink + ' </p>'

list.appendChild(uploadedFileNode);

var globalbucket = "bullsheet"
var spreadsheetid = "webapp"


console.log("Current run = " + current_time_stamp);
console.log("Uploaded file name = " + uploadedFileLink);


const Bucket = globalbucket;
const credentialsCognito = new AWS.CognitoIdentityCredentials({IdentityPoolId: 'us-west-2:4a1972cb-1fbf-4fac-a59f-206281ef0055'})
const regionCognito = 'us-west-2';

AWS.config = new AWS.Config({region: regionCognito, credentials: credentialsCognito})

const s3 = new AWS.S3({
    apiVersion: '2006-03-01',
    params: globalbucket
});

var paramsSpreadsheetID = {
    Bucket: "sparksheet",
    Key: spreadsheetid + "." + "id"
};


var paramsTimestamp = {
    Bucket: "sparksheet",
    Key: spreadsheetid + "/current_run_timestamp.csv",
};

/*
s3.putObject(paramsSpreadsheetID, function (err, data) {
    if (err) console.log("Failed uploading spreadsheetid.train"); // an error occurred
    else {
        console.log("Uploading spreadsheetid.train");
    }
});
*/


var drop = document.getElementById('drop');
var list = document.getElementById('list');

function cancel(e) {
    e.preventDefault();
    return false;
}

function handleDrop(e) {

    e.preventDefault();
    var dt = e.dataTransfer;
    var files = dt.files;
    for (var i = 0; i < files.length; i++) {
        var file = files[i];
        var reader = new FileReader();
        reader.addEventListener('loadend', function (e) {


            var progressNode = document.createElement('p')

            progressNode.innerHTML = '<p class="loader" id="test">Loading...</p>';

            list.appendChild(progressNode);

            s3.putObject({
                Bucket: globalbucket,
                Key: spreadsheetid + "/" + current_time_stamp + "/data/" + file.name + ".data",
                //ACL: 'public-read',
                Body: new Blob([reader.result], {type: file.type})
            }, function (err) {
                if (err) {
                    console.log("This Error: " + err);
                } else {
                    console.log("File lines: " + file.size)
                    var uploadedFileNode = document.createElement('p');
                    console.log("//s3.amazonaws.com/sparksheet/" + spreadsheetid + "/" + current_time_stamp + "/" + file.name);
                    uploadedFileNode.innerHTML = uploadedFileLink;
                    list.appendChild(uploadedFileNode);
                    var element = document.getElementById('test');
                    element.parentNode.removeChild(element);

                    // sleep time expects milliseconds
                    function sleep(time) {
                        return new Promise((resolve) => setTimeout(resolve, time));
                    }

                    // Usage!
                    sleep(2000).then(() => {
                        window.close();
                    });
                }
            })
                .then(function () {
                    var uploadedFileNode = document.createElement('p');
                    uploadedFileNode.innerHTML = '<p></p><a href=a href="//s3.amazonaws.com/sparksheet/' + current_time_stamp + "/data/" + file.name + '">' + file.name + ".data" + '</a>';
                    list.appendChild(uploadedFileNode);

                    // sleep time expects milliseconds
                    function sleep(time) {
                        return new Promise((resolve) => setTimeout(resolve, time));
                    }

                    // Usage!
                    sleep(2000).then(() => {
                        window.close();
                    });

                });
        });
        reader.readAsArrayBuffer(file);
    }
    return false;
}

setTimeout(() => {
    window.location.href = 'https://localhost:3000/src/taskpane/taskpane3.html?current_run_timestamp=' + current_time_stamp;
}, 2000)
// Tells the browser that we *can* drop on this target
drop.addEventListener('dragenter', cancel);
drop.addEventListener('dragover', cancel);
drop.addEventListener('drop', handleDrop);


