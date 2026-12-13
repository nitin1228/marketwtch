const XLSX = require("xlsx");
const fs = require("fs");

// const maidenTime = "09:16:00"; commented because "09:16:00 may be missing"
const maidenTime = 0.3861111111111111; //09:16
const completeExitTime = 0.6388888888888888; //15:20
const roundOffPrice = 50;
const fixedLotSize = 15;
// let triggerPrice = 50;
let takeDownPoints = 2; //by default CE andPE will calculate execution price - 100* takeDownPoints;
let maidenPrice; //price at maiden time
let started = false; // first few rows are not considered ( before 9:16)
let workBook; //uploaded file
let positions = []; // initaillay postions are not made.

let cumulativePnL = 0; //cumulative profit or loss;
let cumulativePnlArray = [];

//need to block a price for adding new positoin if target/stoploss reached;
let blockedPrice = {
  Fut: { min: 0, max: 0 },
  CE: { min: 0, max: 0 },
  PE: { min: 0, max: 0 },
};
const analyze = (req, res) => {
  takeDownPoints = 2;
  positions = [];
  let errors = validateRequest(req);
  if (errors.length > 0) {
    return res.status(400).send(errors);
  }
  takeDownPoints = req.body.range;

  cumulativePnL = 0; //cumulative profit or loss;
  cumulativePnlArray = [];

  const uploadedFile = req.files.file;

  // Read the Excel file
  workBook = XLSX.read(uploadedFile.data, { type: "buffer" });
  const sheetName = workBook.SheetNames[0];
  const sheet = workBook.Sheets[sheetName];

  // Convert the sheet to JSON format
  const jsonData = XLSX.utils.sheet_to_json(sheet);
  let resolvedData = formatSheetData(jsonData); // get string values for date and time
  analyzeRows(resolvedData, req.body); // exceutes the trading

  // Create a workbook with the worksheet to send response
  const wb = XLSX.utils.book_new();

  let output = positions.map((position) => {
    delete position.status;
    return position;
  });

  //give custom header names to columns
  /* let headerNames = [
    [
      "Script",
      "Type",
      "Price range",
      "price",
      "Lot size",
      "Investment",
      "Target price",
      "Stop loss price",
      "Entry time",
      "Exit price",
      "Return",
      "PnL",
      "Exit time",
      "Entry Call/Put",
      "Exit Call/Put",
    ],
  ]; */
  if (!(req.body.futEntry && parseInt(req.body.futEntry) > 0)) {
    headerNames = [
      [
        "Script",
        "Type",
        "Price range",
        "price",
        "Lot size",
        "Entry Call/Put",
        "Sheet",
        "Investment",
        "Target price",
        "Stop loss price",
        "Entry time",
        "Exit price",
        "Exit Call/Put",
        "Return",
        "PnL",
        "Exit time",
      ],
    ];
  }
  const ws = XLSX.utils.json_to_sheet(output);
  /* const ws = XLSX.utils.json_to_sheet([]);
  XLSX.utils.sheet_add_aoa(ws, headerNames); //add custom header names
  //Starting in the second row to avoid overriding and skipping original headers
  XLSX.utils.sheet_add_json(ws, output, { origin: "A2", skipHeader: true }); */

  //style in header not adding
  /* for (let i = 0; i < headerNames[0].length; i++) {
    const cell = ws[XLSX.utils.encode_cell({ r: 0, c: i })];
    if (!cell.s) {
      cell.s = {};
    }
    if (!cell.s.font) {
      cell.s.font = {};
    }
    cell.s.font.bold = true;
  } */

  XLSX.utils.book_append_sheet(wb, ws, "BANK NIFTY");
  const fileName = "report" + Date.now() + ".xlsx";
  // Write the workbook to an Excel file
  const buffer = XLSX.write(wb, { type: "buffer", bookType: "xlsx" });

  // Set the content type and attachment header to force download
  res.set("Content-Disposition", "attachment; filename=" + fileName);
  res.set(
    "Content-Type",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
  );

  // Send the buffer as the response
  res.send(buffer);
};
const formatSheetData = (sheetData) => {
  return sheetData.map((row) => ({
    ...row,
    formattedDate: dateToString(row.Date),
    formattedTime: timeTostring(row.Time),
  }));
};
const dateToString = (inputDate) => {
  const date = new Date((inputDate - (25567 + 2)) * 86400 * 1000); // Convert Excel date to JavaScript Date object
  return date.toLocaleDateString(); // Convert Date object to string in local date format
};

const timeTostring = (inputTime) => {
  const totalSeconds = Math.floor(inputTime * 24 * 60 * 60); // Convert fraction of a day to total seconds
  const hours = Math.floor(totalSeconds / 3600); // Calculate hours
  const minutes = Math.floor((totalSeconds % 3600) / 60); // Calculate minutes
  const seconds = totalSeconds % 60; // Calculate seconds
  const formattedTime = `${String(hours).padStart(2, "0")}:${String(
    minutes
  ).padStart(2, "0")}:${String(seconds).padStart(2, "0")}`;
  return formattedTime;
};

const analyzeRows = (data, userInput) => {
  let futOptions = {};
  let ceOptions = {};
  let peOptions = {};
  console.log(userInput);
  //set future options if user have fiven future in input
  if (userInput.futBuy || userInput.futSell) {
    futOptions = {
      scriptName: "BankNifty Fut",
      shouldBuy: !!userInput.futBuy,
      buyType:
        userInput.futBuyType == 0
          ? null
          : userInput.futBuyType == "1"
            ? "above"
            : "below",
      firstBuyTrigger: false,
      shouldSell: !!userInput.futSell,
      sellType:
        userInput.futSellType == 0
          ? null
          : userInput.futSellType == "1"
            ? "above"
            : "below",
      firstSellTrigger: false,
      entryPrice: userInput.futEntry,
      exitTarget: userInput.futExitTarget ? userInput.futExitTarget : null,
      exitSL: userInput.futExitSL ? userInput.futExitSL : null,
      shouldAutoAdd:
        (Array.isArray(userInput.futNewPosition) &&
          userInput.futNewPosition.indexOf("add") > -1) ||
        userInput.futNewPosition == "add",
      shouldAutoExit:
        (Array.isArray(userInput.futNewPosition) &&
          userInput.futNewPosition.indexOf("exit") > -1) ||
        userInput.futNewPosition == "exit",
    };
  }
  //set call options if user have fiven call in input
  if (userInput.ceBuy || userInput.ceSell) {
    ceOptions = {
      scriptName: "BankNifty CE",
      shouldBuy: !!userInput.ceBuy,
      buyType:
        userInput.ceBuyType == 0
          ? null
          : userInput.ceBuyType == "1"
            ? "above"
            : "below",
      firstBuyTrigger: false,
      shouldSell: !!userInput.ceSell,
      sellType:
        userInput.ceSellType == 0
          ? null
          : userInput.ceSellType == "1"
            ? "above"
            : "below",
      firstSellTrigger: false,
      entryPrice: userInput.ceEntry,
      exitTarget: userInput.ceExitTarget ? userInput.ceExitTarget : null,
      exitSL: userInput.ceExitSL ? userInput.ceExitSL : null,
      shouldAutoAdd:
        (Array.isArray(userInput.ceNewPosition) &&
          userInput.ceNewPosition.indexOf("add") > -1) ||
        userInput.ceNewPosition == "add",
      shouldAutoExit:
        (Array.isArray(userInput.ceNewPosition) &&
          userInput.ceNewPosition.indexOf("exit") > -1) ||
        userInput.ceNewPosition == "exit",
    };
  }
  //set put options if user have fiven put in input
  if (userInput.peBuy || userInput.peSell) {
    peOptions = {
      scriptName: "BankNifty PE",
      shouldBuy: !!userInput.peBuy,
      buyType:
        userInput.peBuyType == 0
          ? null
          : userInput.peBuyType == "1"
            ? "above"
            : "below",
      firstBuyTrigger: false,
      shouldSell: !!userInput.peSell,
      sellType:
        userInput.peSellType == 0
          ? null
          : userInput.peSellType == "1"
            ? "above"
            : "below",
      firstSellTrigger: false,
      entryPrice: userInput.peEntry,
      exitTarget: userInput.peExitTarget ? userInput.peExitTarget : null,
      exitSL: userInput.peExitSL ? userInput.peExitSL : null,
      shouldAutoAdd:
        (Array.isArray(userInput.peNewPosition) &&
          userInput.peNewPosition.indexOf("add") > -1) ||
        userInput.peNewPosition == "add",
      shouldAutoExit:
        (Array.isArray(userInput.peNewPosition) &&
          userInput.peNewPosition.indexOf("exit") > -1) ||
        userInput.peNewPosition == "exit",
    };
  }
  maidenPrice = null;
  let rowPrice = null;
  let futExecutionPrice = 0;
  let ceExecutionPrice = 0;
  let peExecutionPrice = 0;
  let initialFutBuyPrice = 0;
  let initialFutSellPrice = 0;
  let initialCeBuyPrice = 0;
  let initialCeSellPrice = 0;
  let initialPeBuyPrice = 0;
  let initialPeSellPrice = 0;
  started = false;
  let i = 0;
  for (let row of data) {
    rowPrice = row.Price;
    let rowTime = row.Time;
    if (!maidenPrice) {
      let isMathchingTime = rowTime >= maidenTime;
      if (isMathchingTime) {
        maidenPrice = roundOff(rowPrice);
        started = true;
        //get when trading should be initialized
        if (Object.keys(futOptions).length > 0) {
          [initialFutBuyPrice, initialFutSellPrice] = getFirstTriggers(
            maidenPrice,
            futOptions
          );
          futOptions.firstBuyTrigger = initialFutBuyPrice;
          futOptions.firstSellTrigger = initialFutSellPrice;
          futExecutionPrice = calculateExecutionPrice(
            row,
            futOptions,
            futExecutionPrice
          );
        }
        if (Object.keys(ceOptions).length > 0) {
          [initialCeBuyPrice, initialCeSellPrice] = getFirstTriggers(
            maidenPrice,
            ceOptions
          );
          ceOptions.firstBuyTrigger = initialCeBuyPrice;
          ceOptions.firstSellTrigger = initialCeSellPrice;
          ceExecutionPrice = calculateExecutionPrice(
            row,
            ceOptions,
            ceExecutionPrice
          );
        }
        if (Object.keys(peOptions).length > 0) {
          [initialPeBuyPrice, initialPeSellPrice] = getFirstTriggers(
            maidenPrice,
            peOptions
          );
          peOptions.firstBuyTrigger = initialPeBuyPrice;
          peOptions.firstSellTrigger = initialPeSellPrice;
          peExecutionPrice = calculateExecutionPrice(
            row,
            peOptions,
            peExecutionPrice
          );
        }
      }
    }
    if (started) {
      if (Object.keys(futOptions).length > 0) {
        if (Math.abs(rowPrice - futExecutionPrice) >= futOptions.entryPrice) {
          futExecutionPrice = calculateExecutionPrice(
            row,
            futOptions,
            futExecutionPrice
          );
        }
        checkAndExitPositions(row, futOptions);
        checkAndAddPosition(row, futOptions, futExecutionPrice);
      }
      if (Object.keys(ceOptions).length > 0) {
        if (Math.abs(rowPrice - ceExecutionPrice) >= ceOptions.entryPrice) {
          ceExecutionPrice = calculateExecutionPrice(
            row,
            ceOptions,
            ceExecutionPrice
          );
        }
        checkAndExitPositions(row, ceOptions);
        checkAndAddPosition(row, ceOptions, ceExecutionPrice);
      }
      if (Object.keys(peOptions).length > 0) {
        if (Math.abs(rowPrice - peExecutionPrice) >= peOptions.entryPrice) {
          peExecutionPrice = calculateExecutionPrice(
            row,
            peOptions,
            peExecutionPrice
          );
        }

        checkAndExitPositions(
          row,
          peOptions,
          initialPeBuyPrice,
          initialPeSellPrice
        );
        checkAndAddPosition(row, peOptions, peExecutionPrice);
      }
    }
  }
};

const roundOff = (number) => {
  return Math.round(number / roundOffPrice) * roundOffPrice;
};

const checkCallPutPrice = (time, range) => {
  let price = null;
  const sheetNames = workBook.SheetNames;
  if (sheetNames.indexOf(range) > -1) {
    let sheet = workBook.Sheets[range];
    if (sheet) {
      let sheetData = XLSX.utils.sheet_to_json(sheet);
      price = getPriceForTime(time, sheetData);
    }
  }
  return price;
};

const getPriceForTime = (time, data) => {
  const dataForTime = data.find((row) => {
    return row.Time >= time;
  });
  return dataForTime ? dataForTime.Price : null;
};
const validateRequest = (req) => {
  let errors = [];
  if (!req.files || !req.files.file) {
    errors.push({ message: "no file was uploaded" });
    // return res.status(400).send("No file was uploaded.");
  } else {
    const uploadedFile = req.files.file;
    const uploadedFileName = uploadedFile.name;
    let extension = uploadedFileName.split(".").pop();
    let allowedTypes = ["xls", "xlsx"];
    if (allowedTypes.indexOf(extension) < 0) {
      errors.push({ message: "invalid file type" });
    }
  }
  return errors;
};

//get on which price buying and selling should initailize
const getFirstTriggers = (maidenPrice, inputOptions) => {
  let initailBuyPrice = null;
  let initialSellPrice = null;
  console.log(inputOptions, maidenPrice);
  if (inputOptions.shouldBuy) {
    if (inputOptions.buyType == "above") {
      initailBuyPrice = maidenPrice + parseInt(inputOptions.entryPrice);
    } else {
      initailBuyPrice = maidenPrice - parseInt(inputOptions.entryPrice);
    }
  }
  if (inputOptions.shouldSell) {
    if (inputOptions.sellType == "above") {
      initialSellPrice = maidenPrice + parseInt(inputOptions.entryPrice);
    } else {
      initialSellPrice = maidenPrice - parseInt(inputOptions.entryPrice);
    }
  }
  console.log('initailBuyPrice = ' + initailBuyPrice, 'initialSellPrice =' + initialSellPrice);
  return [initailBuyPrice, initialSellPrice];
};

//check if any position should exit and exit the postion if condition matches
const checkAndExitPositions = (row, options) => {
  if (positions.length == 0) {
    return false;
  }
  const currentPrice = row.Price;
  const currentTime = row.Time;
  positions = positions.map((position) => {
    if (
      position.status == "active" &&
      position.scriptName == options.scriptName
    ) {
      let scriptType = "Fut";
      if (position.scriptName.indexOf(scriptType) < 0) {
        scriptType = position.scriptName
          .substring(position.scriptName.length - 3)
          .trim();
      }
      //check if postion is still active
      if (currentTime >= completeExitTime) {
        // exit postion if time is more than 15:20
        position = exitPosition(position, row, scriptType);
        return position;
      } else {
        if (position.stopLossPrice) {
          // check if stoplosss is given and stoploss is hit
          if (position.scriptName == "BankNifty PE") {
            //condition check for put
            if (
              (position.type == "buy" &&
                currentPrice >= position.stopLossPrice) ||
              (position.type == "sell" &&
                currentPrice <= position.stopLossPrice)
            ) {
              position = exitPosition(position, row, "PE");
              /** block this price for future positions */
              SetBlockPrices(scriptType, position, options, 1);
              return position;
            }
          } else {
            //condition check for call and fututre
            if (
              (position.type == "buy" &&
                currentPrice <= position.stopLossPrice) ||
              (position.type == "sell" &&
                currentPrice >= position.stopLossPrice)
            ) {
              position = exitPosition(
                position,
                row,
                position.scriptName
                  .substring(position.scriptName.length - 3)
                  .trim()
              );
              /** block this price for future positions */
              SetBlockPrices(scriptType, position, options, 0);
              return position;
            }
          }
        }
        if (position.targetPrice) {
          // check if stoplosss is given and stoploss is hit
          if (position.scriptName == "BankNifty PE") {
            //condition check for put
            if (
              (position.type == "buy" &&
                currentPrice <= position.targetPrice) ||
              (position.type == "sell" && currentPrice >= position.targetPrice)
            ) {
              position = exitPosition(position, row, "PE");
              /** block this price for future positions */
              SetBlockPrices(scriptType, position, options, 0);
              return position;
            }
          } else {
            //condition check for call and fututre
            if (
              (position.type == "buy" &&
                currentPrice >= position.targetPrice) ||
              (position.type == "sell" && currentPrice <= position.targetPrice)
            ) {
              position = exitPosition(
                position,
                row,
                position.scriptName
                  .substring(position.scriptName.length - 3)
                  .trim()
              );
              /** block this price for future positions */
              SetBlockPrices(scriptType, position, options, 1);
              return position;
            }
          }
        } else {
          // do nothing
        }
        /** exit all positions if price goes above/below of a give range */
        let execute = 0;
        // if (position.scriptName == options.scriptName) {
        if (position.type == "buy") {
          if (
            options.buyType == "above" &&
            row.Price <= options.firstSellTrigger
          ) {
            execute = 1;
          } else if (
            options.buyType == "below" &&
            row.Price >= options.firstSellTrigger
          ) {
            execute = 1;
          }
        }

        if (position.type == "sell") {
          if (
            options.sellType == "above" &&
            row.Price <= options.firstBuyTrigger
          ) {
            execute = 1;
          } else if (
            options.sellType == "below" &&
            row.Price >= options.firstBuyTrigger
          ) {
            execute = 1;
          }
        }

        if (execute == 1) {
          position = exitPosition(
            position,
            row,
            position.scriptName.substring(position.scriptName.length - 3).trim()
          );
        }
        return position;
        /* } else {
          return position;
        } */
      }
    }
    return position;
  });
};

const exitPosition = (position, row, sheet = "") => {
  let exitPrice = 0;
  const exitMarketPrice = row.Price;
  if (sheet == "CE" || sheet == "PE") {
    let targetSheetRange =
      (parseInt(position.executionPrice / 100) - takeDownPoints) * 100 + sheet;
    let callPutPrice = checkCallPutPrice(row.Time, targetSheetRange);
    exitPrice = callPutPrice;
  } else {
    exitPrice = row.Price;
  }
  let returns =
    position.type == "buy"
      ? fixedLotSize * exitPrice
      : -1 * fixedLotSize * exitPrice;
  let PnL = parseInt(returns) - parseInt(position.investment);
  cumulativePnL += PnL;
  // updateCumulativeArray(row.Time, cumulativePnL);
  return {
    ...position,
    exitMarketPrice: exitMarketPrice,
    exitPrice: exitPrice,
    returns: returns,
    PnL: PnL,
    cumulativePnL: cumulativePnL,
    exitTime: timeTostring(row.Time),
    status: "inactive",
  };
};

const checkAndAddPosition = (row, options, executionPrice) => {
  if (row.Time >= completeExitTime) {
    // dont add postion if time > 15:20
    return false;
  }
  let scriptName = options.scriptName;
  let isPriceBlocked = false;
  let scriptType = scriptName.substring(scriptName.length - 3).trim();
  let blockedPriceForScript = blockedPrice[scriptType];

  if (
    blockedPriceForScript &&
    blockedPriceForScript.min > 0 &&
    blockedPriceForScript.max > 0
  ) {
    if (
      row.Price >= blockedPriceForScript.min &&
      row.Price <= blockedPriceForScript.max
    ) {
      isPriceBlocked = true;
    }
  }
  let addedFirstPosition = positions.find(
    (position) => position.scriptName == scriptName
  );
  let duplicatePosition = positions.find(
    (position) =>
      position.scriptName == scriptName &&
      position.executionPrice == executionPrice &&
      position.status == "active"
  );

  let priceNotInGivenRange = false;
  if (options.shouldBuy) {
    let addedFirstBuyPosition = positions.find(
      (position) => position.scriptName == scriptName && position.type == 'buy'
    );
    if (!addedFirstBuyPosition) {
      if (options.buyType == "above" && row.Price < options.firstBuyTrigger) {
        priceNotInGivenRange = true;
      }
      if (options.buyType == "below" && row.Price > options.firstBuyTrigger) {
        priceNotInGivenRange = true;
      }
    }
    else {
      if (options.buyType == "above" && row.Price <= options.firstSellTrigger) {
        priceNotInGivenRange = true;
      }
      if (options.buyType == "below" && row.Price >= options.firstSellTrigger) {
        priceNotInGivenRange = true;
      }
    }
    if (
      options.buyType &&
      ((options.buyType == "above" && row.Price >= executionPrice) ||
        (options.buyType == "below" && row.Price <= executionPrice)) &&
      !duplicatePosition &&
      (options.shouldAutoAdd || !addedFirstPosition) &&
      !priceNotInGivenRange &&
      !isPriceBlocked
    ) {
      addNewPosition("buy", options, row, executionPrice);
    }
  }
  priceNotInGivenRange = false;
  if (options.shouldSell) {
    let addedFirstSellPosition = positions.find(
      (position) => position.scriptName == scriptName && position.type == 'sell'
    );
    if (!addedFirstSellPosition) {
      if (options.sellType == "above" && row.Price < options.firstSellTrigger) {
        priceNotInGivenRange = true;
      }
      if (options.sellType == "below" && row.Price > options.firstSellTrigger) {
        priceNotInGivenRange = true;
      }
    }
    else {
      if (options.sellType == "above" && row.Price <= options.firstBuyTrigger) {
        priceNotInGivenRange = true;
      }
      if (options.sellType == "below" && row.Price >= options.firstBuyTrigger) {
        priceNotInGivenRange = true;
      }
    }
    if (
      options.sellType &&
      ((options.sellType == "above" && row.Price >= executionPrice) ||
        (options.sellType == "below" && row.Price <= executionPrice)) &&
      !duplicatePosition &&
      (options.shouldAutoAdd || !addedFirstPosition) &&
      !priceNotInGivenRange &&
      !isPriceBlocked
    ) {
      addNewPosition("sell", options, row, executionPrice);
    }
  }
};

const addNewPosition = (positionType, options, row, executionPrice) => {
  let scriptType = options.scriptName
    .substring(options.scriptName.length - 3)
    .trim();
  let entryPrice = 0;
  if (scriptType == "CE" || scriptType == "PE") {
    let targetSheetRange =
      (parseInt(executionPrice / 100) - takeDownPoints) * 100 + scriptType;
    let callPutPrice = checkCallPutPrice(row.Time, targetSheetRange);
    entryPrice = parseFloat(callPutPrice);
  } else {
    entryPrice = parseFloat(row.Price);
  }
  let targetPrice = null;
  let targetSL = null;
  if (options.exitTarget) {
    targetPrice = parseFloat(row.Price) + parseInt(options.exitTarget);
    if (scriptType == "PE") {
      targetPrice = parseFloat(row.Price) - parseInt(options.exitTarget);
    }
    if (positionType == "sell") {
      targetPrice = parseFloat(row.Price) - parseInt(options.exitTarget);
      if (scriptType == "PE") {
        targetPrice = parseFloat(row.Price) + parseInt(options.exitTarget);
      }
    }
    targetPrice = Math.round(targetPrice * 100) / 100;
  }
  if (options.exitSL) {
    targetSL = parseFloat(row.Price) - parseInt(options.exitSL);
    if (scriptType == "PE") {
      targetSL = parseFloat(row.Price) + parseInt(options.exitSL);
    }
    if (positionType == "sell") {
      targetSL = parseFloat(row.Price) + parseInt(options.exitSL);
      if (scriptType == "PE") {
        targetSL = parseFloat(row.Price) - parseInt(options.exitSL);
      }
    }
    targetSL = Math.round(targetSL * 100) / 100;
  }

  positions.push({
    scriptName: options.scriptName,
    type: positionType,
    executionPrice: executionPrice,
    entryMarketPrice: row.Price,
    entryPrice: entryPrice,
    lotSize: fixedLotSize,
    investment:
      Math.round(
        (positionType == "buy"
          ? fixedLotSize * entryPrice
          : -1 * fixedLotSize * entryPrice) * 100
      ) / 100,
    targetPrice: targetPrice,
    stopLossPrice: targetSL,
    entryTime: timeTostring(row.Time),
    status: "active",
  });
  blockedPrice[scriptType] = { min: 0, max: 0 }; // reset bloked prices if new position added successfully
};
/** this function calculate the base price for a given row */
const calculateExecutionPrice = (row, options, oldExecutionPrice) => {
  if (
    oldExecutionPrice == 0 ||
    (oldExecutionPrice >= maidenPrice && row.Price <= maidenPrice) ||
    (oldExecutionPrice <= maidenPrice && row.Price >= maidenPrice)
  ) {
    let executionPrice = parseInt(roundOff(maidenPrice));
    // oldExecutionPrice = executionPrice;
    if (
      row.Price > maidenPrice &&
      Math.abs(row.Price - oldExecutionPrice) >= options.entryPrice
    ) {
      executionPrice += parseInt(options.entryPrice);
    }
    if (
      row.Price < maidenPrice &&
      Math.abs(row.Price - oldExecutionPrice) >= options.entryPrice
    ) {
      executionPrice -= parseInt(options.entryPrice);
    }
    return executionPrice;
  }
  if (
    row.Price >= oldExecutionPrice + options.entryPrice ||
    row.Price <= oldExecutionPrice - options.entryPrice
  ) {
    if (Math.abs(row.Price - oldExecutionPrice) >= options.entryPrice) {
      if (row.Price >= oldExecutionPrice) {
        return parseInt(oldExecutionPrice) + parseInt(options.entryPrice);
      }
      if (row.Price < oldExecutionPrice) {
        return parseInt(oldExecutionPrice) - parseInt(options.entryPrice);
      }
    }
  }
  return oldExecutionPrice;
};
// this function gives minute wise cumulative pnl
const updateCumulativeArray = (currentTime, currentPnL) => {
  if (cumulativePnlArray.length == 0) {
    //initialize cumulative array
    cumulativePnlArray.push({
      time: "09:16",
      pnl: 0,
    });
  }
  const timeInMinute = getTimeInMinute(currentTime);
  const lastRow = cumulativePnlArray[cumulativePnlArray.length - 1];
  const lastRowPnL = lastRow.pnl;
  let rowTime = lastRow.time;
  if (rowTime == timeInMinute) {
    modifiedLastRow = { ...lastRow, pnl: lastRowPnL + currentPnL };
    cumulativePnlArray[cumulativePnlArray.length - 1] = modifiedLastRo;
  } else {
    rowTime = incrementRowTime(rowTime);
    while (rowTime != timeInMinute) {
      cumulativePnlArray.push({
        time: rowTime,
        pnl: lastRowPnL,
      });
    }
    cumulativePnlArray.push({
      time: timeInMinute,
      pnl: lastRowPnL + currentPnL,
    });
  }
};

const getTimeInMinute = (time) => {
  let hms = timeTostring(time);
  return incrementRowTime(hms); //increment minute by one, eg. pnl for 09:16:01 will be shown in 09:17
};
const incrementRowTime = (timeStr) => {
  let timearray = timeStr.split(":");
  let hh = parseInt(timearray[0]);
  let mm = parseInt(timearray[1]);
  mm += 1;
  if (mm == 60) {
    mm = 0;
    hh += 1;
  }
  return `${String(hh).padStart(2, "0")}:${String(mm).padStart(2, "0")}`;
};

const SetBlockPrices = (scriptType, position, options, targetType) => {
  //targetType 0- stoploss, 1- target
  let minPrice = 0;
  let maxPrice = 0;
  if (targetType == 0) {
    // minPrice = position.executionPrice - 2 * parseInt(options.SL);
    minPrice = position.executionPrice - options.entryPrice;
    maxPrice = position.executionPrice;
  }
  if (targetType == 1) {
    // maxPrice = position.executionPrice + 2 * parseInt(options.exitTarget);
    maxPrice = position.executionPrice + options.entryPrice;
    minPrice = position.executionPrice;
  }

  blockedPrice[scriptType] = { min: minPrice, max: maxPrice };
};
module.exports = { analyze };
