import { override } from "@microsoft/decorators";
import * as $ from "jquery";
import { Log } from "@microsoft/sp-core-library";
import { BaseApplicationCustomizer } from "@microsoft/sp-application-base";
import {
  PlaceholderContent,
  PlaceholderName,
} from "@microsoft/sp-application-base";
import { escape } from "@microsoft/sp-lodash-subset";
import { ILabelMatchInfo, Session } from "@pnp/sp-taxonomy";
import * as strings from "TopNavigationExtensionApplicationCustomizerStrings";
import { SPComponentLoader } from "@microsoft/sp-loader";
import styles from "./AppCustomizer.module.scss";
// import ReactTooltip from "react-tooltip"; // Commented 13-02-2023 by Waqas Jamil

// var registerTip;
// import styles from "d:/Programs/TaxNav/src/extensions/taxNav/AppCustomizer.module.scss"

import {
  SPHttpClient,
  SPHttpClientResponse,
  SPHttpClientConfiguration,
} from "@microsoft/sp-http";

// import { sp } from "@pnp/sp";
import { CurrentUser } from "@pnp/sp/src/siteusers";

import { Web, Items, Item } from "@pnp/sp";

import * as jquery from "jquery";

let hrweb;

let show = false;

// import "@pnp/polyfill-ie11";

// import "core-js/es6/array";
// import "es6-map/implement";
// import "core-js/modules/es6.array.find";

//  import "core-js"

// Commented 13-02-2023 by Waqas Jamil
// import "core-js/modules/es6.promise";

// import "core-js/modules/es6.array.iterator.js";

// import "core-js/modules/es6.array.from.js";

// import "whatwg-fetch";

// import "es6-map/implement";
// Commented 13-02-2023 by Waqas Jamil
import { Children } from "react";




let projects_temp_obj_clone = [];

let isexternal = false;
let hrcurruser: string;
let hrlength;

let i = 0;

let render_html = false;
let first_child_encompasing_html = `<link href="https://fonts.googleapis.com/css?family=Open+Sans:400,400i,600,600i,700,700i|Oswald:300,400,500,600,700|Roboto+Condensed:400,400i,700,700i|Roboto:400,400i,500,500i,700,700i&display=swap" rel="stylesheet" type="text/css" />
<link rel="stylesheet" type="text/css" href="https://alphabold.sharepoint.com/Styles/fonts/flaticon.css">`;
let departments_second_child_no_childen = ``;
let departments_iterator_no_children = 0;
let factor_two = 1;
let tree = { term: [], children: [] };
let is_home = false;

const LOG_SOURCE: string = "TopNavigationExtensionApplicationCustomizer";
const JQUERY_SCRIPT_URL: string =
  "https://cdnjs.cloudflare.com/ajax/libs/jquery/3.4.1/jquery.min.js";
const POPPER_SCRIPT_URL: string =
  "https://cdnjs.cloudflare.com/ajax/libs/popper.js/1.14.7/umd/popper.min.js";
const BOOTSTRAP_SCRIPT_URL: string =
  "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/js/bootstrap.min.js";
const COMMON_JQUERY_SCRIPT_URL: string =
  "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/js/common-jquery-function.js";

export interface ITaxNavApplicationCustomizerProperties {
  testMessage: string;
  Top: string;
  Bottom: string;
}

let counting_second_level_children_no_childen = 0;

export default class TopNavigationExtensionApplicationCustomizer extends BaseApplicationCustomizer<
  ITaxNavApplicationCustomizerProperties
> {
  private _topPlaceholder: PlaceholderContent | undefined;
  private _bottomPlaceholder: PlaceholderContent | undefined;

  private async _loadNavigationScripts(): Promise<void> {
    const windowWithScripts: any = window as any;
    const jqueryInstance: any = await SPComponentLoader.loadScript(
      JQUERY_SCRIPT_URL,
      { globalExportsName: "jQuery" }
    );

    windowWithScripts.jQuery = windowWithScripts.jQuery || jqueryInstance || $;
    windowWithScripts.$ = windowWithScripts.$ || windowWithScripts.jQuery;
    this._defineRequireJsModule("jquery", windowWithScripts.jQuery);
    this._configureRequireJsForBootstrap();

    let popperInstance: any;
    try {
      popperInstance = await this._loadRequireJsModule("popper");
    } catch (error) {
      popperInstance = await SPComponentLoader.loadScript(POPPER_SCRIPT_URL, {
        globalExportsName: "Popper",
      });
    }

    windowWithScripts.Popper =
      windowWithScripts.Popper || popperInstance;
    this._defineRequireJsModule("popper", windowWithScripts.Popper);
    this._defineRequireJsModule("popper.js", windowWithScripts.Popper);

    await SPComponentLoader.loadScript(BOOTSTRAP_SCRIPT_URL, {
      globalExportsName: "jQuery",
    });
    await SPComponentLoader.loadScript(COMMON_JQUERY_SCRIPT_URL);
  }

  private _configureRequireJsForBootstrap(): void {
    const requireJs: any = this._getRequireJs();

    if (requireJs && typeof requireJs.config === "function") {
      requireJs.config({
        map: {
          "*": {
            "popper.js": "popper",
          },
        },
        paths: {
          popper: POPPER_SCRIPT_URL.replace(/\.js$/, ""),
        },
        shim: {
          popper: {
            exports: "Popper",
          },
        },
      });
    }
  }

  private _defineRequireJsModule(moduleName: string, moduleValue: any): void {
    const windowWithRequire: any = window as any;
    const define: any = windowWithRequire.define;
    const requireJs: any = this._getRequireJs();

    if (
      !moduleValue ||
      !define ||
      !define.amd ||
      typeof define !== "function"
    ) {
      return;
    }

    if (
      requireJs &&
      typeof requireJs.defined === "function" &&
      requireJs.defined(moduleName)
    ) {
      return;
    }

    define(moduleName, [], () => moduleValue);
  }

  private _getRequireJs(): any {
    const windowWithRequire: any = window as any;
    return windowWithRequire.requirejs || windowWithRequire.require;
  }

  private _loadRequireJsModule(moduleName: string): Promise<any> {
    const requireJs: any = this._getRequireJs();

    if (!requireJs || typeof requireJs !== "function") {
      return Promise.reject(new Error("RequireJS is not available."));
    }

    return new Promise<any>((resolve, reject) => {
      requireJs([moduleName], resolve, reject);
    });
  }

  public async hide_clients(): Promise<any> {
    console.log("Inside Hide Clients");

    console.log("Just Inside the hide_clients function");
    // if (
    //   document.getElementsByName("PM-Status Report")[0] != undefined ||
    //   document.getElementsByName("PM-Status Report")[0] != null
    // ) {
    //   console.log("Inside Undefined 1");

    //   document
    //     .getElementsByName("PM-Status Report")[0]
    //     .getElementsByTagName("a")[0]
    //     .setAttribute("data-interception", "off");
    //   console.log("Inside Undefined 1.1");
    // }
    // if (
    //   document.getElementsByName("Project Status Report View")[0] != undefined
    // ) {
    //   console.log("Inside Undefined 2");

    //   document
    //     .getElementsByName("Project Status Report View")[0]
    //     .getElementsByTagName("a")[0]
    //     .setAttribute("data-interception", "off");
    //   console.log("Inside Undefined 2.1");
    // }

    console.log("After undefined is finished");

    let current_URL = this.context.pageContext.web.absoluteUrl;
    console.log("current_URL : " + current_URL);
    // let final_URL =  current_URL + "/" + "SitePages/StatusReportView.aspx";
    let final_URL = current_URL + "SitePages/StatusReportView.aspx";

    console.log("final_URL : " + final_URL);
    let final_URL2 = current_URL + "SitePages/statusreport.aspx";

    console.log("final_URL2 : " + final_URL2);
    let browsed_URL = window.location.href.split("?")[0];
    console.log("browsed_URL : " + browsed_URL);

    var current_URL_imp = window.location.href;
    var first_split = current_URL_imp.split(".aspx")[0];
    var second_split = first_split.split("/");
    var length_split = second_split.length - 1;
    var final_value = second_split[length_split];

    console.log("current_URL_imp", current_URL_imp);
    console.log("first_split", first_split);
    console.log("length_split", length_split);
    console.log("second_split", second_split);
    console.log("final_value", final_value);

    if (
      final_value.toLowerCase() == "statusreport".toLowerCase() ||
      final_value.toLowerCase() == "StatusReportView".toLowerCase()
    ) {
      if (document.getElementById("spLeftNav") != undefined) {
        document.getElementById("spLeftNav").style.display = "none";
      }
      console.log("Inside duplicate condition");
    }

    //if(final_value.toLowerCase()=="StatusReportView".toLowerCase()){
    console.log("I am called");
    console.log(
      "AlphaBOLD clients without innerHTML" +
      document.getElementById("AlphaBOLD Clients")
    );
    console.log(
      "AlphaBOLD clients with innerHTML" +
      document.getElementById("AlphaBOLD Clients").innerHTML
    );
    document.getElementById("AlphaBOLD Clients").innerHTML = "";
    // $('#SuiteNavWrapper').remove();

    console.log("SuiteNavWrapper" + $("#SuiteNavWrapper"));
  }
  // }

  private async site_creation_request() {
    var current_url2 = this.context.pageContext.web.absoluteUrl + "/";
    console.log("current_url: " + current_url2);

    hrweb = new Web(current_url2);

    //hrweb = new Web("https://alphabold.sharepoint.com");
    console.log("Current User ", hrweb.currentUser.get());

    hrcurruser = hrweb.currentUser
      .get()
      .then(function (res) {
        let st = '"';

        hrcurruser = res.Email;
        let loginname = res.LoginName;
        console.log("login: " + loginname);
        isexternal = loginname.includes("#ext");
        console.log("isexternal: " + isexternal);

        console.log("Email Current User", hrcurruser);
        if (!isexternal) {
          jquery.ajax({
            url:
              "https://alphabold.sharepoint.com/_api/web/sitegroups/getByName('Request Site Creation')/Users",
            type: "GET",

            headers: { Accept: "application/json; odata=verbose;" },
            success: function (resultData) {
              let temp = JSON.stringify(resultData);
              console.log("Result Data", resultData);
              console.log("Result Data", resultData.d.results);
              console.log("Length", resultData.d.results.length);
              console.log("Email", hrcurruser);
              for (let i = 0; i < resultData.d.results.length; i++) {
                console.log("Inside Loop");
                console.log("Result Data Loop", resultData[i]);

                console.log("Result Data Email", resultData.d.results[i].Email);

                //1 or -1 no match

                if (
                  hrcurruser.localeCompare(resultData.d.results[i].Email) ==
                  (1 || -1)
                ) {
                  document.getElementById(
                    "Request Site Creation"
                  ).style.display = "none";
                }

                //0 match
                if (
                  hrcurruser.localeCompare(resultData.d.results[i].Email) == 0
                ) {
                  // must_show=true;
                  document.getElementById(
                    "Request Site Creation"
                  ).style.display = "block";
                  break;
                }
              }
            },
            error: function (jqXHR, textStatus, errorThrown) {
              console.log("Error While Getting Users Email");
            },
          });
        }
        // if (
        //   document.getElementsByName("PM-Status Report")[0] != undefined ||
        //   document.getElementsByName("PM-Status Report")[0] != null
        // ) {
        //   console.log("Inside Undefined 1");

        //   document
        //     .getElementsByName("PM-Status Report")[0]
        //     .getElementsByTagName("a")[0]
        //     .setAttribute("data-interception", "off");


        //     document
        //     .getElementsByName("PM-Status Report")[0]
        //     .getElementsByTagName("a")[0]
        //     .setAttribute("target", "_blank");




        //   console.log("Inside Undefined 1.1");
        // }
        // if (
        //   document.getElementsByName("Project Status Report View")[0] != undefined
        // ) {
        //   console.log("Inside Undefined 2");

        //   document
        //     .getElementsByName("Project Status Report View")[0]
        //     .getElementsByTagName("a")[0]
        //     .setAttribute("data-interception", "off");


        //     document
        //     .getElementsByName("Project Status Report View")[0]
        //     .getElementsByTagName("a")[0]
        //     .setAttribute("target", "_blank");







        //   console.log("Inside Undefined 2.1");
        // }
      })
      .then(async (hide) => {
        if (isexternal) {
          //if(true)
          console.log("isexternal is now true");
          await this.hide_clients();
        }
      });
  }

  private async wp_button() {
    var current_url = this.context.pageContext.web.absoluteUrl + "/";
    console.log("current_url: " + current_url);

    hrweb = new Web(current_url);
    console.log("Current User ", hrweb.currentUser.get());

    hrcurruser = hrweb.currentUser.get().then(function (res) {
      let st = '"';
      console.log("res: " + res);
      hrcurruser = res.Email;
      let loginname = res.LoginName;
      console.log("login: " + loginname);
      isexternal = loginname.includes("#ext");
      console.log("isexternal: " + isexternal);

      console.log("Email Current User", hrcurruser);

      jquery.ajax({
        url:
          "https://alphabold.sharepoint.com/_api/web/sitegroups/getByName('Request Site Creation')/Users",
        type: "GET",

        headers: { Accept: "application/json; odata=verbose;" },
        success: function (resultData) {
          let temp = JSON.stringify(resultData);
          console.log("Result Data", resultData);
          console.log("Result Data", resultData.d.results);
          console.log("Length", resultData.d.results.length);
          console.log("Email", hrcurruser);
          for (let i = 0; i < resultData.d.results.length; i++) {
            console.log("Inside Loop");
            console.log("Result Data Loop", resultData[i]);

            console.log("Result Data Email", resultData.d.results[i].Email);

            //1 or -1 no match

            if (
              hrcurruser.localeCompare(resultData.d.results[i].Email) ==
              (1 || -1)
            ) {
              document.getElementById("Request Site Creation").style.display =
                "none";
            }

            //0 match
            if (hrcurruser.localeCompare(resultData.d.results[i].Email) == 0) {
              // must_show=true;
              document.getElementById("Request Site Creation").style.display =
                "block";
              break;
            }
          }
        },
        error: function (jqXHR, textStatus, errorThrown) {
          console.log("Error While Getting Users Email");
        },
      });
    });
  }

  @override
  public async onInit(): Promise<any> {
    var portal_url = window.location.href;

    // var x=document.getElementsByName("body")[0];

    //  x.classList.add("show_publish");

    // if(portal_url.toLowerCase().indexOf('Mode=Edit')!==-1)
    // {
    //      console.log("Inside the condition");
    //       $(function() {
    //         $('body').addClass('show_publish_button');
    //       });   
    // }

    // if(("https://alphabold.sharepoint.com/SitePages/ABHome.aspx".toLowerCase()!= portal_url.toLowerCase())&&("https://alphabold.sharepoint.com".toLowerCase()!= portal_url.toLowerCase()))
    // {


    console.log("portal_url", portal_url.toLowerCase());
    console.log("portal_url_ 2", "https://alphabold.sharepoint.com/SitePages/ImproveLoading.aspx".toLowerCase());
    console.log(portal_url.toLowerCase() != "https://alphabold.sharepoint.com/SitePages/ImproveLoading.aspx".toLowerCase());


    if (portal_url.toLowerCase().indexOf('Mode=Edit') !== -1) {
      console.log("Inside Edit Mode");
    }

    const serverRequestPath: string = this.context.pageContext.site.serverRequestPath.toLowerCase();
    const pageName: string = serverRequestPath.replace('/sitepages/', '').toLowerCase();
    if (pageName === 'abhome.aspx') {
      const head: any = document.getElementsByTagName("head")[0] || document.documentElement;
      const bootstrapCSS: HTMLLinkElement = document.createElement("link");
      bootstrapCSS.href = `https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/bootstrap_4.min.css`;
      bootstrapCSS.rel = "stylesheet";
      bootstrapCSS.type = "text/css";
      head.insertAdjacentElement("beforeEnd", bootstrapCSS);

      // const bootstrapJS: HTMLScriptElement = document.createElement("script");
      // bootstrapJS.src = `${tenantUrl}/Styles/js/bootstrap.bundle.min.js`;
      // bootstrapJS.type = "text/javascript";
      // bootstrapJS.async = true;
      // head.insertAdjacentElement("beforeEnd", bootstrapJS);
    }
    else {
      SPComponentLoader.loadCss('https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/bootstrap_4.min.css');
      // SPComponentLoader.loadScript('https://cdn.jsdelivr.net/npm/bootstrap@4.3.1/dist/js/bootstrap.bundle.min.js');
    }


    if (portal_url.toLowerCase() != "https://alphabold.sharepoint.com/SitePages/ImproveLoading.aspx".toLowerCase()) {

      console.log("Inside homepage");

      // await this.context.httpClient.get(
      //   "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/bootstrap_4.min.css",
      //   SPHttpClient.configurations.v1
      // );
      // SPComponentLoader.loadCss(
      //   "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/bootstrap_4.min.css"
      // );

      // SPComponentLoader.loadCss("https://maxcdn.bootstrapcdn.com/bootstrap/4.3.1/css/bootstrap.min.css");

      // await this.context.httpClient.get(
      //   "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/common.min.css",
      //   SPHttpClient.configurations.v1
      // );

      SPComponentLoader.loadCss(
        "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/common.min.css"
      );

      // SPComponentLoader.loadCss(
      //   "https://alphabold.sharepoint.com/Styles/css/bootstrap_4.min.css"
      // );
      await SPComponentLoader.loadCss(
        "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/fonts/_flaticon.scss"
      );
      await SPComponentLoader.loadCss(
        "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/custom-fonts.min.css"
      );
      await SPComponentLoader.loadCss(
        "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/footable.min.css"
      );
      SPComponentLoader.loadCss(
        "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/animate.css"
      );
      SPComponentLoader.loadCss(
        "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/main-banner.css"
      );
      SPComponentLoader.loadCss(
        "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/owl.carousel.css"
      );
      SPComponentLoader.loadCss(
        "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/custom-branding-responsive.min.css"
      );
    }


    //}

    SPComponentLoader.loadCss(
      "https://alphabold.sharepoint.com/sites/DEVREPO/Styles/css/megamenu.css"
    );

    first_child_encompasing_html = ``;
    // var date = new Date();

    this._loadNavigationScripts().catch((error: any) => {
      const scriptLoadError: Error =
        error instanceof Error ? error : new Error(String(error));
      Log.error(LOG_SOURCE, scriptLoadError);
    });
    // if(("https://alphabold.sharepoint.com/SitePages/ImproveLoading.aspx".toLowerCase()!= portal_url.toLowerCase())
    // // &&
    // //    ("https://alphabold.sharepoint.com".toLowerCase()!= portal_url.toLowerCase())
    //    )
    // {

    // await this.context.httpClient.get("https://alphabold.sharepoint.com/Styles/css/bootstrap_4.min.css", SPHttpClient.configurations.v1);
    // SPComponentLoader.loadCss("https://alphabold.sharepoint.com/Styles/css/bootstrap_4.min.css");

    // // SPComponentLoader.loadCss("https://maxcdn.bootstrapcdn.com/bootstrap/4.3.1/css/bootstrap.min.css");

    // await this.context.httpClient.get("https://alphabold.sharepoint.com/Styles/css/common.min.css", SPHttpClient.configurations.v1);
    // SPComponentLoader.loadCss("https://alphabold.sharepoint.com/Styles/css/common.min.css");

    // // SPComponentLoader.loadCss(
    // //   "https://alphabold.sharepoint.com/Styles/css/bootstrap_4.min.css"
    // // );
    // await(SPComponentLoader.loadCss(
    //   "https://alphabold.sharepoint.com/Styles/fonts/_flaticon.scss"
    // ));
    // await(SPComponentLoader.loadCss(
    //   "https://alphabold.sharepoint.com/Styles/css/custom-fonts.min.css"
    // ));
    // await(SPComponentLoader.loadCss(
    //   "https://alphabold.sharepoint.com/Styles/css/footable.min.css"
    // ));
    // SPComponentLoader.loadCss(
    //   "https://alphabold.sharepoint.com/Styles/css/animate.css"
    // );
    // SPComponentLoader.loadCss(
    //   "https://alphabold.sharepoint.com/Styles/css/main-banner.css"
    // );
    // SPComponentLoader.loadCss(
    //   "https://alphabold.sharepoint.com/Styles/css/owl.carousel.css"
    // );
    // // SPComponentLoader.loadCss(
    // //   "https://alphabold.sharepoint.com/Styles/css/common.min.css"
    // // );

    // SPComponentLoader.loadCss(
    //   "https://alphabold.sharepoint.com/Styles/css/custom-branding-responsive.min.css"
    // );

    // }



    // SPComponentLoader.loadCss(
    //   "https://alphabold.sharepoint.com/Styles/css/megamenu.css"
    // );



    // first_child_encompasing_html = ``;
    // var date = new Date();

    //  SPComponentLoader.loadScript('https://cdnjs.cloudflare.com/ajax/libs/jquery/3.4.1/jquery.min.js',{ globalExportsName: 'jQuery' }).then(($: any)  =>
    //    {
    //       SPComponentLoader.loadScript('https://cdnjs.cloudflare.com/ajax/libs/popper.js/1.14.7/umd/popper.min.js',{ globalExportsName: 'jQuery' }).then((pop: any)  =>
    //     {
    //        SPComponentLoader.loadScript('https://maxcdn.bootstrapcdn.com/bootstrap/4.3.1/js/bootstrap.min.js', { globalExportsName: 'jQuery' }).then((boot: any)  =>
    //       {
    //         SPComponentLoader.loadScript('https://alphabold.sharepoint.com/Styles/js/common-jquery-function.js');
    //      });
    //      SPComponentLoader.loadScript('https://alphabold.sharepoint.com/Styles/js/common-jquery-function.js', { globalExportsName: 'jQuery' }).then((boot: any)  =>
    //       {
    //      });
    //     });
    //   });


    if (
      document.getElementsByName("PM-Status Report")[0] != undefined ||
      document.getElementsByName("PM-Status Report")[0] != null
    ) {
      console.log("Inside Undefined 1");

      document
        .getElementsByName("PM-Status Report")[0]
        .getElementsByTagName("a")[0]
        .setAttribute("data-interception", "off");


      document
        .getElementsByName("PM-Status Report")[0]
        .getElementsByTagName("a")[0]
        .setAttribute("target", "_blank");




      console.log("Inside Undefined 1.1");
    }
    if (
      document.getElementsByName("Project Status Report View")[0] != undefined
    ) {
      console.log("Inside Undefined 2");

      document
        .getElementsByName("Project Status Report View")[0]
        .getElementsByTagName("a")[0]
        .setAttribute("data-interception", "off");


      document
        .getElementsByName("Project Status Report View")[0]
        .getElementsByTagName("a")[0]
        .setAttribute("target", "_blank");







      console.log("Inside Undefined 2.1");
    }
    await this.setupTax();
    await this.sortTermsFromTree(tree);
    await this.arrangeClientsAlphabetically(tree);
    await this.renderNavigation();




    // await this.hide_element();
    await this.site_creation_request();

    // await this.wp_button();

    // await this.hide_clients();
    // .then(async hide1 =>{
    //   await this.hide_site_creation();
    // })
    // .then(async hide2 =>{
    //   await this.site_creation_request();
    // });

    this.context.application.navigatedEvent.add(this, this.calledonnavigation);

    Log.info(LOG_SOURCE, `Initialized ${strings.Title}`);
    const labelMatchInfo: ILabelMatchInfo = {
      TermLabel: "Corporate Resources",
      TrimUnavailable: true,
    };
    this.context.placeholderProvider.changedEvent.add(
      this,
      this._renderPlaceHolders
    );



    // if(portal_url.indexOf('Mode=Edit')!==-1)
    // {
    //     // console.log("Inside a new page",portal_url);

    //     $(function() {
    //       $('body').addClass('show_publish_button');
    //     });   






    // }



    if (portal_url.toLowerCase().indexOf('mode=edit') !== -1) {
      console.log("Inside the condition");
      $(function () {
        $('body').addClass('show_publish_button');
      });

    }






    //    if(portal_url.toLowerCase()=="https://alphabold.sharepoint.com/sitepages/abhome.aspx")
    //    {
    //          $(function() {
    //            $('body').addClass('Landingpagelayout');
    //          });   
    //    }





    if (portal_url.toLowerCase() == "https://alphabold.sharepoint.com/sitepages/abhome.aspx") {
      $(function () {
        $('body').addClass('Landingpagelayout');
      });
    }



    // if(portal_url.toLowerCase()=="https://alphabold.sharepoint.com/sites/devopsit/sitepages/organizational-chart.aspx")
    // {
    //       $(function(){
    //         $('body').removeClass('Landingpagelayout');
    //       });   
    // }







    // $(function(){
    //   $('[data-toggle="tooltip"]').tooltip()
    // });






    return Promise.resolve();




  }




  private async calledonnavigation() {
    console.log("called again:--", window.location.href);
    // alert(window.location.href);
    if (
      window.location.href !=
      "https://alphabold.sharepoint.com/SitePages/ABHome.aspx"
    ) {
      console.log(
        window.location.href !=
        "https://alphabold.sharepoint.com/SitePages/ABHome.aspx"
      );
      console.log("i am called");
      $("body").removeClass("hideribbon");
    }
  }

  //   public async doSomething() {
  //     return new Promise((resolve, reject) => {
  //         try {
  //             let data = [10, 20, 30, 40, 50]
  //             data.forEach((num, index) => {
  //                 // rendering
  //                 console.log(num)
  //                 if (index == data.length - 1) {
  //                     resolve('true')
  //                 }
  //             })
  //         } catch (err) {
  //             reject(err)
  //         }
  //     })
  // }

  public async hide_element() {
    document.getElementById("Request Site Creation").style.display = "none";
  }

  public async renderNavigation(): Promise<any> {
    // public async renderNavigation(){

    // public async renderNavigation() {

    //iterating the first level children
    tree.children.forEach(async function (child1, index) {
      console.log("child1 name", child1.name);
      //if the first level child has children of its own---YES
      if (child1.children.length > 0) {
        //Checking if the child1's children is based on the "Department Schema"---YES
        if (child1.term.CustomProperties.menuColumn == 0) {
          //in the department schema checking to see how many items are single , ie have no ,
          //running to see how many children there are that have no further children
          //it will be used lower
          child1.children.forEach(function (child2) {
            if (child2.children.length == 0) {
              counting_second_level_children_no_childen++;
            }
          });

          first_child_encompasing_html =
            first_child_encompasing_html +
            //These two are the original statements to come after 
            //These statements show the dropdown classes but we have currenlty 
            //disabled the classes
            // <li class="dropdown yamm-fw"  id="${child1.name}" >
            //   <a class="dropdown-toggle"  href="${child1.term.CustomProperties.url}">


            `            
                <li class="dropdown yamm-fw"  id="${child1.name}" >

                    <a class="dropdown-toggle" title="Please click to see the clients in tree view" href="${child1.term.CustomProperties.url}" data-tip="Hello" >
                       ${child1.name}
                    </a>  

                    <ReactTooltip/>




                <ul class="dropdown-menu">
                 <li class="mega-content">
                  <div class="row">
                   `;

          //iterating the second level children
          //the project name
          child1.children.forEach(function (child2, index) {
            // <div class="col-sm-4 col-md-3">
            // <ul class="list-unstyled megamenu-list">`;

            //iterating the second level children with no children
            if (child2.children.length == 0) {
              console.log("Inside 2");
              if (
                departments_iterator_no_children <
                counting_second_level_children_no_childen
              ) {

                // Commented by Muhammad Waqas [19-12-2023]

                // if (departments_iterator_no_children == 0) {
                //   departments_second_child_no_childen = `<div class="col-sm-4 col-md-3">
                //             <ul class="list-unstyled megamenu-list">`;
                // }

                // departments_second_child_no_childen =
                //   departments_second_child_no_childen +
                //   `<li  id="${child2.name}" >
                //       <a  href="${child2.term.CustomProperties.url}">
                //       <b>  ${child2.name}</b>
                //       </a>
                //     </li>`;

                departments_second_child_no_childen +=
                  `<div class="col-sm-4 col-md-3">
                <ul class="list-unstyled megamenu-list">
                  <li id="${child2.name}">
                    <a href="${child2.term.CustomProperties.url}">
                      <b>${child2.name}</b>
                    </a>
                  </li>
                </ul>
              </div>`;
                // Commented by Muhammad Waqas [19-12-2023]

                if (
                  departments_iterator_no_children ==
                  counting_second_level_children_no_childen - 1
                ) {
                  first_child_encompasing_html =
                    first_child_encompasing_html +
                    departments_second_child_no_childen;
                  // Commented by Muhammad Waqas [19-12-2023]
                  // `</ul></div>`;

                  departments_iterator_no_children++;
                }
                // if(departments_iterator_no_children<counting_second_level_children_no_childen)
                // {}

                departments_iterator_no_children++;
              }
            }

            //Iterating the second level childen when it has children of its own
            else {
              console.log("Inside 3");
              //add these toppings only on the
              //   if (factor_two == 0 || factor_two % 2 != 0) {
              first_child_encompasing_html =
                first_child_encompasing_html +
                `<div class="col-sm-4 col-md-3">
                           <ul class="list-unstyled megamenu-list">`;
              //    }

              first_child_encompasing_html =
                first_child_encompasing_html +
                ` 
                  <li id="${child2.name}"><a    href="${child2.term.CustomProperties.url}"><b>${child2.name}</b></a>
                  <ul class="list-unstyled megamenu-sublist">`;
              child2.children.forEach(function (child3) {
                first_child_encompasing_html =
                  first_child_encompasing_html +
                  `
                        <li id="${child3.name}" ><a href="${child3.term.CustomProperties.url}">${child3.name}</a></li>
                   `;
              });

              first_child_encompasing_html =
                first_child_encompasing_html + `</ul></li>`;
              //  factor_two++;

              //  if (factor_two % 2 == 0) {
              first_child_encompasing_html =
                first_child_encompasing_html + `</ul></div>`;
              //  }

              factor_two++;
            }
          });
          first_child_encompasing_html =
            first_child_encompasing_html + `</div></li></ul></li>`;
        }
        //No , the first level child does not follow the "Department Schema"----NO
        else {
          first_child_encompasing_html =
            first_child_encompasing_html +
            `
              <li class="nav-item dropdown" id="${child1.name}" >
                <a class="dropdown-toggle" href="#">${child1.name} </a>
                <ul class="submenu dropdown-menu level1">`;
          //iterating the 2nd level children
          child1.children.forEach(function (child2) {
            if (child2.children.length == 0) {
              if (child2.term.CustomProperties.isExternalLink != null) {
                console.log("child2 properties", child2.term.CustomProperties);
                if ((child2.term.CustomProperties.isExternalLink == "true")) {
                  first_child_encompasing_html =
                    first_child_encompasing_html +
                    `<li  id="${child2.name}"><a target="_blank" href="${child2.term.CustomProperties.url}">${child2.name}</a></li>`;
                }
                if ((child2.term.CustomProperties.isExternalLink == "false")) {
                  first_child_encompasing_html =
                    first_child_encompasing_html +
                    `<li  id="${child2.name}"><a href="${child2.term.CustomProperties.url}">${child2.name}</a></li>`;
                }
              }
              else {
                first_child_encompasing_html =
                  first_child_encompasing_html +
                  `<li  id="${child2.name}"><a href="${child2.term.CustomProperties.url}">${child2.name}</a></li>`;
              }
            }
          });
          first_child_encompasing_html =
            first_child_encompasing_html + `</ul></li>`;
        }
      }
      //if the first level has no children
      else {
        //if it is home then we have to add the icon instead of the name
        if (child1.name == "HOME") {
          console.log("Inside HOME");

          first_child_encompasing_html =
            first_child_encompasing_html +
            `
            <li class="selected" id="${child1.name}">
     
            <a href="https://alphabold.sharepoint.com/SitePages/ABHome.aspx">
               <span class="d-none d-sm-block">
                <span >
                    <img src="https://alphabold.sharepoint.com/sites/DEVREPO/Styles/Images/home2.png"  alt="HOME" class="img-responsive"/>
                </span>
               </span>
               <span class="d-block d-sm-none">
                 Home
               </span>
               </a>
               </li>`;
        }

        //it is not home and has no children and name !=HOME
        // else {
        if (child1.name != "HOME") {
          // var str = "How are you doing today?";
          // var res = str.split(" ");
          // console.log(child1.term.CustomProperties.usersCanSee);

          console.log("Inside NOT HOME");

          first_child_encompasing_html =
            first_child_encompasing_html +
            `
          <li class="" id="please_hide" style="display:none">   
          <a href=${child1.term.CustomProperties.url}>
             <span class="d-none d-sm-block">
              <span >
                ${child1.name}
              </span>
             </span>
            
             </a>
             </li>`;
        }

        // is_home = false;

        // if (index==tree.children.length)
        // {
        //   await this.hide_site_creation();

        //   await this.site_creation_request()

        // }
      }
    });
    console.log("Successfull render navigation");

    // await this.hide_site_creation();

    //  await this.site_creation_request();

    // await this.hide_site_creation().then(async hide =>{
    //   await this.site_creation_request()
    // });
  }

  public async setupTax() {
    // const taxonomy = new Session(
    //   "https://alphabold.sharepoint.com/sites/SharePointPractice"
    // );


    //https://alphabold.sharepoint.com/sites/DEVREPO


    let url = this.context.pageContext.site.absoluteUrl;

    console.log("url is :-", url);

    // const taxonomy = new Session(
    //   "https://alphabold.sharepoint.com"
    // );

    const taxonomy = new Session("https://alphabold.sharepoint.com/sites/DEVREPO");


    // const taxonomy = new Session(url);


    // console.log("taxa is :-",url);


    //previous taxanomy

    //"Taxonomy_e4BdfRppTsJzQ/GpS4+oBw=="

    // const store = await taxonomy.termStores.getByName(
    //  "Taxonomy_3uoEd4FJufp7hiqHvWFqhw=="
    // //  "Taxonomy_e4BdfRppTsJzQ/GpS4+oBw=="
    // );

    const store = await taxonomy.termStores.getById("5350107965ec425a8e0930da009e87c3");

    const setWithData = await store.getTermSetById(
      "e9a77e9a-88de-4e40-ac10-227652b67551"
    );

    console.log("---:termSetWithId:---", setWithData);
    console.log("store", store);

    // All terms
    const terms = await setWithData.terms
      .select(
        "Name",
        "Id",
        "Parent",
        "CustomProperties",
        "PathOfTerm",
        "CustomSortOrder"
      )
      .get();

    console.log("terms", terms);

    tree = { term: terms, children: [] };
    console.log("tree", tree);

    // Loop through each term
    terms.forEach((trm) => {
      var currentTerm = trm;
      var currentTermPath = currentTerm.PathOfTerm.split(";");
      var children = tree.children;

      // Loop through each part of the path
      for (var i = 0; i < currentTermPath.length; i++) {
        var foundNode = false;

        for (var j = 0; j < children.length; j++) {
          if (children[j].name === currentTermPath[i]) {
            foundNode = true;
            break;
          }
        }

        // Select the node, otherwise create a new one
        var term = foundNode
          ? children[j]
          : { name: currentTermPath[i], children: [] };

        // If we're a child element, add the term properties
        if (i === currentTermPath.length - 1) {
          term.term = currentTerm;
          term.title = currentTerm.Name;
          term.guid = currentTerm.Id.toString();
        }

        // If the node did exist, let's look there next iteration
        if (foundNode) {
          children = term.children;
        }
        // If the segment of path does not exist, create it
        else {
          children.push(term);

          // Reset the children pointer to add there next iteration
          if (i !== currentTermPath.length - 1) {
            children = term.children;
          }
        }
      }
    });
    render_html = true;
  }

  private sortTermsFromTree(tree) {
    // Check to see if the get_customSortOrder function is defined. If the term is actually a term collection,
    // there is nothing to sort.
    if (tree.children.length && tree.term.CustomSortOrder) {
      var sortOrder = null;
      if (tree.term.CustomSortOrder) {
        sortOrder = tree.term.CustomSortOrder;
      }

      // If not null, the custom sort order is a string of GUIDs, delimited by a :
      if (sortOrder) {
        sortOrder = sortOrder.split(":");
        tree.children.sort(function (a, b) {
          var refine_a_f = a.guid;
          var refine_a_s = refine_a_f.replace("/Guid(", "");
          var refine_a_t = refine_a_s.replace(")/", "");
          var refine_b_f = b.guid;
          var refine_b_s = refine_b_f.replace("/Guid(", "");
          var refine_b_t = refine_b_s.replace(")/", "");
          var indexA = sortOrder.indexOf(refine_a_t);
          var indexB = sortOrder.indexOf(refine_b_t);

          if (indexA > indexB) {
            return 1;
          } else if (indexA < indexB) {
            return -1;
          }

          return 0;
        });
        // If null, terms are just sorted alphabetically
      } else {
        tree.children.sort(function (a, b) {
          if (a.title > b.title) {
            return 1;
          } else if (a.title < b.title) {
            return -1;
          }

          return 0;
        });
      }
    }
    for (var i = 0; i < tree.children.length; i++) {
      tree.children[i] = this.sortTermsFromTree(tree.children[i]);
    }

    console.log("Successfully Loaded Sort Terms From Tree ");
    console.log("This is a tree", tree);

    return tree;



  }





  public async arrangeClientsAlphabetically(tree) {

    console.log("This is a tree2", tree);

    console.log("Inside function arrangeClientsAlphabetically");

    //Finding at which index the value the AlphaBOLD Clients is situated

    var temp_index;
    for (var i = 0; i < tree.children.length; i++) {
      if (tree.children[i].name == "AlphaBOLD Clients") {
        temp_index = i;
        break;
      }
    }

    let temp_name = [];
    let temp_obj = [];
    let project_sites_

    console.log("temp_index", temp_index);

    //Finding how many clients there are , ie not how many projects there are  
    var total_clients = tree.children[temp_index].children.length;


    console.log("total_clients", total_clients);

    console.log("-----:Children:-----", tree.children[temp_index].children);

    for (var client_index = 0; client_index < total_clients; client_index++) {
      let total_projects = tree.children[temp_index].children[client_index].children.length

      for (var project_index = 0; project_index < total_projects; project_index++) {

      }


    }


    for (var k = 0; k < total_clients; k++) {
      console.log(tree.children[temp_index].children[k].name, " has length", tree.children[temp_index].children[k].children.length);
    }

















    for (let k = 0; k < total_clients; k++) {

      tree.children[temp_index].children[k].name.toUpperCase();
      console.log("Inside the loop....");

    }









    for (var k = 0; k < total_clients; k++) {
      console.log("clients:-----", tree.children[temp_index].children[k].name);
      console.log("clients object:-----", tree.children[temp_index].children[k]);

      //pushing the simple name into an array
      temp_name.push(tree.children[temp_index].children[k].name);



      //pushing the objects into an array
      temp_obj.push(tree.children[temp_index].children[k]);

    }

    console.log("temp_name", temp_name);

    let temp_name_Upper = [];


    for (let i = 0; i < temp_name.length; i++) {

      console.log("UpperCase", temp_name[i].toUpperCase());
      temp_name_Upper[i] = temp_name[i].toUpperCase();

    }


    console.log("temp_name_length", temp_name.length);
    console.log("temp_obj", temp_obj);

    //Sorting the array of the names
    temp_name.sort();

    temp_name_Upper.sort();

    for (let i = 0; i < temp_name.length; i++) {
      console.log("temp_name sorted", temp_name_Upper[i]);
    }





    //temp_obj.sort();
    let temp_sorting = ["A", "B", "C", "D", "E", "F", "a", "b", "c", "d", "e", "f", "g", "h", "i", "j", "G", "H"];
    temp_sorting.sort();

    console.log("temp_sorting is here", temp_sorting);



    //whenever you see an object from the 
    //temp_array is now the array of the objects that has been sorted
    let temp_array = [];
    for (let m = 0; m < temp_name.length; m++) {
      let temp_name_ = temp_name_Upper[m];
      for (let n = 0; n < temp_obj.length; n++) {
        if (temp_name_ == temp_obj[n].name.toUpperCase()) {
          temp_array.push(temp_obj[n]);
          break;
        }
      }
    }



    //This is a sample

    // let temp_array=[];
    // for(let m=0;m<temp_name.length;m++)
    // {
    //       let temp_name_=temp_name[m];
    //       for(let n=0;n<temp_obj.length;n++)
    //       {
    //           if(temp_name_ == temp_obj[n].name)
    //           {
    //             temp_array.push(temp_obj[n]);
    //             break;
    //           }
    //       }
    // }







    //replacing the values
    for (let k = 0; k < temp_obj.length; k++) {
      console.log("Overriding ", temp_obj[k], " with ", temp_array[k]);
      //temp_obj[k]=temp_array[k];
      tree.children[temp_index].children[k] = temp_array[k];

    }

    console.log("Sorted tree", tree);


    let projects_temp_name = [];

    let projects_temp_obj = [];


    for (let k = 0; k < temp_obj.length; k++) {

      projects_temp_name = [];
      projects_temp_obj = [];


      console.log(" Children of ", tree.children[temp_index].children[k].name, " are ");
      let length_of_children = tree.children[temp_index].children[k].children.length;
      let client_name = tree.children[temp_index].children[k].name;


      for (let m = 0; m < length_of_children; m++) {


        console.log(tree.children[temp_index].children[k].children[m].name);
        projects_temp_obj.push(tree.children[temp_index].children[k].children[m]);
        let t_project_name = tree.children[temp_index].children[k].children[m].name.toUpperCase();
        projects_temp_name.push(t_project_name);


      }















      console.log("Not Sorted Object", projects_temp_obj);
      console.log("--**--");

      console.log("Not Sorted Name", projects_temp_name);
      projects_temp_name.sort();
      console.log("Sorted Name", projects_temp_name);


      //Creating a non-sorted duplicate array object
      //

      let projects_temp_obj_clone = [];






      // for(let m=0;m<projects_temp_obj.length;m++)
      // {


      //   projects_temp_obj_clone[m]=projects_temp_obj[m]


      // }


      console.log("Original Array", projects_temp_obj);
      // console.log("Duplicate Array", projects_temp_obj_clone);






      for (let m = 0; m < projects_temp_name.length; m++) {
        // let sorted_name=projects_temp_name[m];
        // let sorted_index=m;
        // let t_obj=projects_temp_obj[m]

        for (let n = 0; n < projects_temp_name.length; n++) {
          if (projects_temp_name[m].toUpperCase() == projects_temp_obj[n].name.toUpperCase()) {
            projects_temp_obj_clone.push(projects_temp_obj[n])

            break;
          }

        }

        console.log("Sorted Aray Objects", projects_temp_obj_clone);


        //replacing the values
        // for(let p=0;p<projects_temp_name.length;p++) 
        for (let p = 0; p < projects_temp_obj_clone.length; p++) {
          tree.children[temp_index].children[k].children[p] = projects_temp_obj_clone[p];
        }




      }

      console.log("Sorted Aray Objects:-----", projects_temp_obj_clone);





      console.log("---------------------------------------------");

















    }



    let total_length_children = 0;


    // for(let k=0;k<temp_obj.length;k++)
    // {   

    //   projects_temp_name=[];
    //   projects_temp_obj=[]; 


    //   console.log(" Children of ",tree.children[temp_index].children[k].name, " are ");
    //   let length_of_children=tree.children[temp_index].children[k].children.length;
    //   let client_name=tree.children[temp_index].children[k].name;








    // }












    console.log("temp_array", temp_array);



    console.log("temp_name", temp_name);

    console.log("temp_obj latest", temp_obj);

    console.log("This is a sorted tree", tree);


    //  // for(var m=0;m<temp_name.length-1;m++)
    // //  {
    //       let temp_first;
    //       let temp_second;
    //       if(temp_name[m].toString() > temp_name[m+1].toString())
    //       {   

    //         console.log(temp_name[i], "is being compared with", temp_name[i+1]);

    //       //  temp_first=temp_name[m];
    //      //   temp_second=temp_name[m+1];          
    //         temp_name[m]=temp_second;
    //         temp_name[m+1]="temp_first";          
    //       }

    //   }


  }






































  private _renderPlaceHolders(): void {
    console.log("Inside RenderPlaceHolder");

    // Handling the top placeholder
    if (!this._topPlaceholder) {
      this._topPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Top,
        { onDispose: this._onDispose }
      );

      this._topPlaceholder.domElement.innerHTML = `<div><div style="text-align:center" > This is to demo SPFx extension to customize app header. </div> </div>`;

      // The extension should not assume that the expected placeholder is available.
      if (!this._topPlaceholder) {
        console.error("The expected placeholder (Top) was not found.");
        return;
      }

      if (this.properties) {
        let topString: string = this.properties.Top;
        if (!topString) {
          topString = "(Top property was not defined.)";
        }

        if (this._topPlaceholder.domElement) {
          let _topPlaceholder_Temp =
            `<header id="header">
            <div class="container" style=" font-family: 'Oswald', sans-serif;font-family: 'Roboto', sans-serif;font-family: 'Roboto Condensed', sans-serif;font-family: 'Open Sans', sans-serif;">
               <div class="logo-head wow fadeInDown">
                  <div class="row">
                     <div class="col-sm-8">
                        <!-- Logo --> 
                        <span class="logo"><a href="https://alphabold.sharepoint.com/SitePages/ABHome.aspx"><img src="https://alphabold.sharepoint.com/sites/DEVREPO/Styles/Images/Logo.png"  alt="logo" class="img-responsive"/></a></span> 
                        <!-- /Logo --> 
                     </div>
                     <div class="col-sm-4 justify-content-end align-self-center">
                        <!-- custom-search-input -->
                        <div id="custom-search-input">
                           <div class="input-group">
                              <input type="text" class="form-control" placeholder="Search site and people" >
                              <div class="input-group-append">
                                 <button class="btn btn-secondary" type="button"><span class="flaticon-search"></span></button>
                              </div>
                           </div>
                        </div>
                        <!-- /custom-search-input --> 
                     </div>
                  </div>
               </div>
               <!--START MAIN NAVIGATION-->
               <nav id="main-navigation"  class="wow fadeInDown">
                  <div id="navigation">
                     <!-- START MAINMENU -->
                     <div id="megamenucontainer">
                        <div class="navbar navbar-expand-md navbar-light yamm">
                           <div class="navbar-header d-md-none" data-toggle="collapse" data-target="#navbar-collapse-grid">
                              <button class="navbar-toggler" type="button" data-toggle="collapse" data-target="#navbar-collapse-grid" aria-controls="navbar-collapse-grid" aria-expanded="false" aria-label="Toggle navigation">
                                <span class="flaticon-menu-1"></span>
                              </button>
                              <a href="#" class="navbar-brand visible-xs">Main Menu</a> 
                           </div>
                           <div id="navbar-collapse-grid" class="navbar-collapse collapse">
                              <ul class="nav navbar-nav">
                              `+ first_child_encompasing_html + `
                              </ul>
                           </div>
                        </div>
                     </div>
                     <!-- END MAINMENU --> 
                  </div>
               </nav>
               <!--END MAIN NAVIGATION--> 
            </div>
         </header>`;

          this._topPlaceholder.domElement.innerHTML = _topPlaceholder_Temp;
        }
      }
    }

    // Handling the bottom placeholder
    if (!this._bottomPlaceholder) {
      this._bottomPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Bottom,
        { onDispose: this._onDispose }
      );

      // The extension should not assume that the expected placeholder is available.
      if (!this._bottomPlaceholder) {
        console.error("The expected placeholder (Bottom) was not found.");
        return;
      }

      if (this.properties) {
        var date = new Date();
        date.getFullYear;
        let bottomString: string = this.properties.Bottom;
        if (!bottomString) {
          bottomString =
            "Copyright © " +
            date.getFullYear() +
            " AlphaBOLD. All rights reserved.";
        }

        if (this._bottomPlaceholder.domElement) {
          this._bottomPlaceholder.domElement.innerHTML = `
           <div class="${styles.app}" id="footer">
          <div  id="footer">
             <div>
              <i class="footer-copyright ms-Icon ms-Icon--Info" aria-hidden="true"></i> ${escape(
            bottomString
          )}
            </div>
          </div>`;
        }
      }
    }

    const dropdowns = document.querySelectorAll(".nav-item.dropdown");
    console.log(`Dropdowns: ${dropdowns}`);
    dropdowns.forEach((dropdown) => {
      dropdown.addEventListener("mouseover", function () {
        this.querySelector(".submenu.dropdown-menu.level1").classList.add("show");
      });

      dropdown.addEventListener("mouseleave", function () {
        this.querySelector(".submenu.dropdown-menu.level1").classList.remove("show");
      });
    });

    // Submenu
    const submenus = document.querySelectorAll(".submenu.dropdown-menu.level2");
    submenus.forEach((submenu) => {
      submenu.addEventListener("mouseover", function () {
        this.querySelector(".submenu.dropdown-menu.level2 li").classList.add("show");
      });

      submenu.addEventListener("mouseleave", function () {
        this.querySelector(".submenu.dropdown-menu.level2 li").classList.remove("show");
      });
    });

    document.querySelectorAll('.nav-item.dropdown > a').forEach(function (link) {
      link.addEventListener('click', function (e) {
        // Prevent Bootstrap's default dropdown behavior
        e.preventDefault();
        e.stopImmediatePropagation();

        // Optionally toggle dropdown manually
        var menu = this.nextElementSibling; // .dropdown-menu
        if (menu.classList.contains('show')) {
          menu.classList.remove('show');
        }
        else {
          document.querySelectorAll('.dropdown-menu.show').forEach(function (openMenu) {
            openMenu.classList.remove('show');
          });
          menu.classList.add('show');
        }
      });
    });
  }

  private _onDispose(): void {
    // console.log('[HelloWorldApplicationCustomizer._onDispose] Disposed custom top and bottom placeholders.');
  }
}