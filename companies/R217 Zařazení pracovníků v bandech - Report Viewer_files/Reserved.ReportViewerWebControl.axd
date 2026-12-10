
/* Spinnie control */
.WaitControlBackground {
    position: absolute;
    margin: auto;
    top: 0;
    right: 0;
    bottom: 0;
    left: 0;
    width: 195px;
    height: 100px;
}

/* Print Dialog CSS Style */

.msrs-printdialog-main {
    position: fixed;
    display: none;
    border: 1px solid #c8c8c8;
    background-color: #ffffff;
    color: #333333;
    box-shadow: 0 0 5px rgba(0, 0, 0, 0.5);
    outline: none;
    font-family: "Segoe UI","Helvetica Neue", Helvetica, Arial, sans-serif;
    padding-top: 12px;
    padding-right: 12px;
    padding-bottom: 12px;
    padding-left: 12px;
    width: 440px;
    min-height: 50px;
    overflow: hidden;
    z-index: 1;
}

    .msrs-printdialog-main iframe {
        border-width: 1px;
        border-style: solid;
    }

.msrs-printdialog-setting {
}

.msrs-printdialog-body {
}

.msrs-printdialog-divpagesize, .msrs-printdialog-divpageorientation {
    padding-top: 8px;
    padding-bottom: 8px;
}

.msrs-printdialog-label-pagesize, .msrs-printdialog-label-pageorientation {
    font-size: 14px;
    padding-top: 8px;
    padding-bottom: 8px;
}

.msrs-printdialog-list-div-pagesize, .msrs-printdialog-list-div-pageorientation {
    text-align: left;
    padding-top: 8px;
}

.msrs-printdialog-list-pagesize, .msrs-printdialog-list-pageorientation {
    width: 399px;
    height: 30px;
    font-size: 14px;
}

    .msrs-printdialog-list-pagesize:active .msrs-printdialog-list-pagesize:hover {
        outline: none;
        outline-color: #bb2124;
    }

.msrs-printdialog-caption {
    cursor: move;
    color: rgb(68, 68, 68);
    font-size: 20px;
    font-weight: bold;
}

.msrs-printdialog-divbuttonscontainer {
    padding-top: 8px;
    text-align: right;
}

.msrs-printdialog-divbuttons {
    border-width: 1px;
    border-style: solid;
    border-color: #DDDDDD;
    cursor: pointer;
    display: inline-block;
    font-family: "Segoe UI","Helvetica Neue", Helvetica, Arial, sans-serif;
    font-size: 16px;
    overflow: visible;
    position: relative;
    text-align: center;
    padding-bottom: 10px;
    padding-top: 10px;
    height: 36px;
    width: 96px;
    background-color: #c8c8c8;
    color: #000;
    font-weight: bold;
    line-height: 1.2;
    height: 39.2px;
    width: 100px;
}

.msrs-printdialog-divhighlightbutton:hover, .msrs-printdialog-divhighlightbutton:focus {
    background-color: #d31115;
    color: #fff;
}

.msrs-printdialog-divhighlightbutton {
    background-color: #bb2124;
    color: #fff;
    height: 39.2px;
    width: 100px;
}

.msrs-printdialog-divnonhightlightbutton:hover, .msrs-printdialog-divnonhightlightbutton:focus {
    background-color: #e6e6e6;
    border-color: #adadad;
    color: #black;
}

.msrs-printdialog-divnonhightlightbutton {
    background-color: #c8c8c8;
    color: #black;
    height: 39.2px;
    width: 100px;
}

.msrs-printdialog-pdfcontainer {
    text-align: center;
}

.msrs-printdialog-settingtext, .msrs-printdialog-bodytext {
    padding-top: 16px;
    padding-bottom: 8px;
    font-size: 14px;
}

.msrs-printdialog-loading {
}

.msrs-printdialog-loadingtext {
    font-size: 14px;
    display: inline-block;
    text-align: left;
}

.msrs-printdialog-loadingicon {
    display: inline-block;
    background-repeat: no-repeat;
    background-position: 50% 50%;
    vertical-align: middle;
    -webkit-animation: spin 1s linear infinite;
    -moz-animation: spin 1s linear infinite;
    animation: spin 1s linear infinite;
    width: 20px;
    height: 20px;
    margin-left: 12px;
}

@-moz-keyframes spin {
    100% {
        -moz-transform: rotate(360deg);
    }
}

@-webkit-keyframes spin {
    100% {
        -webkit-transform: rotate(360deg);
    }
}

@keyframes spin {
    100% {
        -webkit-transform: rotate(360deg);
        transform: rotate(360deg);
    }
}

.msrs-printdialog-main p {
    padding: 0 0 10px 0;
    margin: 0px;
}

.msrs-printdialog-footer, .msrs-printdialog-downloadlink {
    font-size: 14px;
    color: black;
}

.msrs-printdialog-closebutton {
    font-size: 16px;
    display: inline-block;
    padding: 5px 2px;
    color: black;
    position: absolute;
    top: 5px;
    right: 10px;
    opacity: .2;
}

    .msrs-printdialog-closebutton:hover, .msrs-printdialog-closebutton:focus {
        cursor: pointer;
        opacity: 1;
    }

.msrs-printdialog-overlay {
    position: fixed;
    opacity: 0.6;
    display: none;
    left: 0;
    top: 0;
    width: 100%;
    height: 100%;
    background: #fff;
}

.ui-menu-item {
    background-color: #FFFFFF !important;
    border-width: 0 0 0 1px !important;
    border-color: #DDDDDD !important;
    border-style: solid !important;
}

.ui-state-hover {
    background-color: #f4f4f4 !important;
}

.ui-state-focus {
    background-color: #f4f4f4 !important;
    border-width: 0 0 0 1px !important;
    border-color: #DDDDDD !important;
    border-style: solid !important;
}
