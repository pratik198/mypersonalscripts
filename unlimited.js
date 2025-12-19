  // Sample JSON data with a stringified "response" field
const jsonData = {
    "response": "[{\"id\":\"117363\",\"type\":\"U\",\"productType\":\"NP\",\"name\":\"Ebill-not to Print\",\"description\":\"Ebill-not to Print\",\"status\":\"active\",\"startDate\":\"2024-11-06T13:12:35Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"},{\"id\":\"1541800\",\"type\":\"U\",\"productType\":\"PV\",\"name\":\"GPRS Core Service Offer\",\"description\":\"GPRS Core Service Offer\",\"status\":\"active\",\"startDate\":\"2024-11-06T13:12:35Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"},{\"id\":\"2023689\",\"type\":\"U\",\"productType\":\"BM\",\"name\":\"Ebill\",\"description\":\"Ebill\",\"status\":\"active\",\"startDate\":\"2024-11-06T13:12:35Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"},{\"id\":\"20508886\",\"type\":\"U\",\"productType\":\"PV\",\"name\":\"3G Provisioning Offer (PAYG)\",\"description\":\"3G Provisioning Offer (PAYG)\",\"status\":\"active\",\"startDate\":\"2024-11-06T13:12:35Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"},{\"id\":\"25153965\",\"type\":\"U\",\"productType\":\"PR\",\"name\":\"Paygo discount\",\"description\":\"Paygo discount_OGS\",\"status\":\"active\",\"startDate\":\"2024-11-06T13:12:35Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"},{\"id\":\"25988835\",\"type\":\"P\",\"productType\":\"G\",\"name\":\"GOG_251R_30P_ULV_3KSMS_ULD\",\"description\":\"GOG_251R_30P_ULV_3KSMS_ULD_OGS\",\"status\":\"active\",\"startDate\":\"2024-11-06T13:12:35Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"productSpecification\":{\"productSpecCharacteristic\":[{\"name\":\"PRODUCT-NAME\",\"value\":\"GOG_251R_30P_ULV_3KSMS_ULD\"},{\"name\":\"VOICE_LINE_1\",\"value\":\"99999 Minutes\"},{\"name\":\"SMS_LINE_1\",\"value\":\"3000\"},{\"name\":\"DATA_LINE_1\",\"value\":\"99999 GBytes\"}]},\"productOfferingPrice\":[{\"price\":{\"unit\":\"INR\",\"value\":\"251.3\"}}],\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"},{\"id\":\"57023176\",\"type\":\"U\",\"productType\":\"PV\",\"name\":\"4G Basic Profile Service\",\"description\":\"4G Basic Profile Service\",\"status\":\"active\",\"startDate\":\"2024-11-06T13:12:35Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"},{\"id\":\"8439646\",\"type\":\"U\",\"productType\":\"PV\",\"name\":\"CLIP RC 0 Y_1\",\"description\":\"CLIP RC 0 Y_1\",\"status\":\"active\",\"startDate\":\"2024-11-06T13:12:35Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"},{\"id\":\"8439886\",\"type\":\"U\",\"productType\":\"PV\",\"name\":\"STD Service RC 0 Y 1\",\"description\":\"STD Service YPN 0 0 0 STG23\",\"status\":\"active\",\"startDate\":\"2024-11-06T13:12:35Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"},{\"id\":\"8439896\",\"type\":\"U\",\"productType\":\"PV\",\"name\":\"ISD Service RC 0 Y_1\",\"description\":\"ISD Service RC 0 Y_1\",\"status\":\"active\",\"startDate\":\"2024-11-06T13:12:35Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"},{\"id\":\"8440086\",\"type\":\"U\",\"productType\":\"PV\",\"name\":\"National Roaming RC 0 Y 1_1\",\"description\":\"National Roaming RC 0 Y 1_1\",\"status\":\"active\",\"startDate\":\"2024-11-06T13:12:35Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"},{\"id\":\"25597255\",\"type\":\"U\",\"productType\":\"PV\",\"name\":\"VOLTE Basic Profile Service\",\"description\":\"VOLTE Basic Profile Service_OGS\",\"status\":\"active\",\"startDate\":\"2025-02-18T09:10:47Z\",\"terminationDate\":\"\",\"productSerialNumber\":\"\",\"isIRPackActive\":false,\"isIRServiceActive\":false,\"isIRPack\":false,\"isAlwaysOn\":false,\"ISTStartDate\":\"\",\"ISTStartTime\":\"\",\"ISTEndDate\":\"\",\"ISTEndTime\":\"\"}]",
    "sessionId": "67c522e2f8ab480b903efb45",
    "statusCode": 200,
    "isSuccess": true,
    "request": {
      "timeout": "15000",
      "rejectUnauthorized": false,
      "json": true,
      "headers": {
        "x-external-correlationid": "7852200678",
        "x-businesstx-id": "111024",
        "subscriptiontype": "POSTPAID",
        "ismigrated": "N",
        "provider": "VODAFONE",
        "circleid": "0005",
        "Content-Type": "application/json",
        "Channel": "VI-CON-ORI",
        "Authorization": "Bearer <token>"
      }
    }
  };
  
  // Parse the stringified "response" field into an array
  const parsedResponse = JSON.parse(jsonData.response);
  
  // Iterate through the parsed response array
  parsedResponse.forEach((item, index) => {
    console.log(`\nItem ${index + 1}:`);
    console.log(`  ID: ${item.id}`);
    console.log(`  Name: ${item.name}`);
    console.log(`  Description: ${item.description}`);
    console.log(`  Status: ${item.status}`);
    console.log(`  Start Date: ${item.startDate}`);
    console.log(`  Is IR Pack Active: ${item.isIRPackActive}`);
  
    // Handle productSpecification if it exists
    if (item.productSpecification && item.productSpecification.productSpecCharacteristic) {
      console.log("  Product Specification:");
      item.productSpecification.productSpecCharacteristic.forEach((spec, specIndex) => {
        console.log(`    ${spec.name}: ${spec.value}`);
      });
    }
  
    // Handle productOfferingPrice if it exists
    if (item.productOfferingPrice && Array.isArray(item.productOfferingPrice)) {
      console.log("  Product Offering Price:");
      item.productOfferingPrice.forEach((price, priceIndex) => {
        console.log(`    Unit: ${price.price.unit}, Value: ${price.price.value}`);
      });
    }
  });
  
  // Log the parsed response with detailed formatting
  console.log("\nParsed Response:");
  parsedResponse.forEach((item, index) => {
    console.log(`\nItem ${index + 1}:`);
    console.log(`  ID: ${item.id}`);
    console.log(`  Name: ${item.name}`);
    console.log(`  Description: ${item.description}`);
    console.log(`  Status: ${item.status}`);
    console.log(`  Start Date: ${item.startDate}`);
    console.log(`  Is IR Pack Active: ${item.isIRPackActive}`);
  
    // Handle productSpecification if it exists
    if (item.productSpecification && item.productSpecification.productSpecCharacteristic) {
      console.log("  Product Specification:");
      item.productSpecification.productSpecCharacteristic.forEach((spec, specIndex) => {
        console.log(`    ${spec.name}: ${spec.value}`);
      });
    }
  
    // Handle productOfferingPrice if it exists
    if (item.productOfferingPrice && Array.isArray(item.productOfferingPrice)) {
      console.log("  Product Offering Price:");
      item.productOfferingPrice.forEach((price, priceIndex) => {
        console.log(`    Unit: ${price.price.unit}, Value: ${price.price.value}`);
      });
    }
  });