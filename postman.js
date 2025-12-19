const axios = require('axios');
const ExcelJS = require('exceljs');

// Configuration
const ACCESS_TOKEN = 'EAAFLeL0ZC5Y0BO6FNAODZCyTx8r0T0uRpgBxZBeRZAoBQI69ZCgZCmnb4bvLcepxTIJZBZAh61KdaPXmJco7mt4jw0KGHeNlP3SNDmk2swFUrsBWNToab4whd3IcPWixqA4W8IzXxMxwkJziagZByAJaDWGk79JBHZCiwN1Xj3oy8cudLEeYdu7Xn7c3OEQqqtbtHFdMZCjp2d7mzTtWau4';
const BUSINESS_ID = '253867031954733';
const API_VERSION = 'v23.0';
const OUTPUT_FILE = 'template_categories.xlsx';

// Your template names
const TEMPLATE_NAMES = [
    "upi_autopay1", "qr_vic_bill_due_push", "qr_payment_reminder_new_alt", "vic_mnp_hindi_eng2", "qr_vic_bill_notify_5", "qr_due_date_english_v2", "qr_vic_suspended2", "qr_predue_hindi_v1", "upi_autopay_template", "vini_callconnected_morethan15_final", "chat_verify_final", "pre_due_connect", "qr_predue_guj_v1", "mnp_hindi_eng_mar", "qr_due_date_alert", "post_cycle_change_eng", "vi_9dec_invoice", "qr_predue_marathi_v1", "mnp_hindi_eng_guj", "pre_cycle_change_eng", "auto_debit_1", "qr_predue_tam_v1", "post_barring_english", "qr_priority_1", "qr_predue_mal_v1", "vic_ban1", "intro_flc_english_v1", "vic_deactive2", "mnp_hindi_eng_tam", "ir_usa_utility", "prebarring_wa1_hindi", "update_email_app", "qr_predue_ben_v1", "mnp_hindi_eng_punj", "qr_predue_kan_v1", "postpaid", "prepaid", "rad_bill", "mnp_hindi_eng_mang", "mnp_hindi_eng_tel", "iwd_east", "ir_proactive_utility", "ir_usa_email", "qr_paymentt_d14", "ipl_ktn", "prebarring_wa1", "qr_paymentt_d24_v2", "into_ivr_api_mcq_survey_hindi_v1", "simex", "qr_paymentt_d18", "chat_verification_family_last", "upi_autopay_v100", "esim_trigger", "ir_troubleshoot", "mnp_hindi_eng_kan", "ibcc_dccc_english_v1", "intro_english_v1", "mnp_hindi_eng_beng", "qr_vic_bill_notify_alt", "qr_priority_2", "qr_predue_hindi_30_plus_v1", "pre_barring_hindi_v2", "prebarring_wa1_gu", "ibcc_dccc_hindi_v1", "intro_flc_hindi_v1", "presus_wa_hindi", "pre_barring_marathi_v2", "mnp_hindi_v1", "fotm_j1", "fotm_j2", "vic_ban", "email_bounce_1", "prebarring_wa1_ta", "family_delinking_vi_app", "intro_nflc_english_v1", "vic_bill_due_push", "prebarring_wa1_mr", "presus_wa", "pre_barring_malayalam_v2", "vic_refund_conversion5", "vic_due_refund7", "guj_pre", "due_date_alert_english_30", "pre_barring_gujarati_v2", "prebarring_wa1_ml", "update_email", "pre_suspension_hindi_v2", "qr_predue_marathi_30_plus", "prebarring_wa1_kn", "intro_hindi_v1", "qr_payment_reminder_new", "family_delinking_retail_obcc", "wa_profile", "email_bounce_3", "chat_verification_plan_final", "high_valued_numbers_v5", "fotm_j3", "qr_predue_guj_30_plus_v1", "pre_barring_tamil_v2", "p2p_hindi_v1", "esim_faulty", "family_delinking_ibcc_and_others", "ibcc_dccc_gujarati_v1", "esim_trigger_1", "into_ivr_api_mcq_survey_english_v1", "mnp_gujarati_v1", "into_ivr_api_mcq_survey_bengali_v1", "presus_wa_gu", "ibcc_dccc_marathi_v2", "intro_flc_gujrati_v1", "presus_wa_mr", "incomplete_chat", "presus_wa_ta", "intro_gujrati_v1", "pre_suspension_marathi_v2", "mnp_hindi_eng_oriya", "chat_verification_alternate_final", "qr_predue_tam_30_plus", "presus_wa_ml", "intro_flc_tamil_v1", "intro_tamil_v1", "qr_predue_mal_30_plus", "into_ivr_api_mcq_survey_tamil_v1", "intro_flc_marathi_v1", "ibcc_dccc_tamil_v2", "esim_nudge", "p2p_bengali_v1", "qr_predue_kan_30_plus", "intro_flc_malayalam_v1", "prebarring_wa1_bn", "incomplete_chat_user", "not_my_no", "into_ivr_api_mcq_survey_marathi_v1", "intro_nflc_hindi_v1", "into_ivr_api_mcq_survey_malayalam_v1", "into_ivr_api_mcq_survey_gujarati_v1", "presus_wa_kn", "pre_suspension_gujarati_v2", "intro_malayalam_v1", "mnp_marathi_v1", "frequent_traveller", "presus_wa_bn", "ir_proactive_greetings", "qr_predue_ben_30_plus", "sanchar_not_my_number", "ibcc_dccc_malayalam_v2", "not_my_number_1", "p2p_gujarati_v1", "p2p_marathi_v1", "intro_flc_bengali_v1", "pre_barring_kannada_v2", "intro_bengali_v1", "chat_verification_billing_final", "intro_marathi_v1", "pre_suspension_kannada_v2", "mnp_bengali_v1", "into_ivr_api_mcq_survey_telugu_v1", "intro_kannada_v1", "intro_flc_punjabi_v1", "qr_paymentt_d28_v2", "ibcc_dccc_bengali_v1", "socio_postpaid_v1", "safe_custody_reminder_15", "safe_custody_activation_submitted", "pre_suspension_malayalam_v2", "ibcc_dccc_telugu_v2", "safe_custody_activation_resolved", "intro_nflc_marathi_v1", "into_ivr_api_mcq_survey_punjabi_v1", "ibcc_dccc_punjabi_v1", "ibcc_dccc_kannada_v2", "payment_reminder", "intro_flc_telugu_v1", "intro_nflc_tamil_v1", "wa_communication_bangla", "into_ivr_api_mcq_survey_kannada_v1", "intro_telugu_v1", "intro_flc_kannada_v1", "not_required_1", "pre_suspension_tamil_v2", "intro_nflc_gujarati_v1", "intro_hinglish_v1", "intro_nflc_malayalam_v1", "intro_minglish_v1", "run_mohatsav_wa", "run_mohatsavwinner_reminder", "sanchar_not_required", "intro_punjabi_v1", "pre_suspension_bengali_v2", "intro_flc_assinglish_v1", "intro_nflc_bengali_v1", "intro_nflc_punjabi_v1", "safe_custody_expired", "intro_nflc_telugu_v1", "ibcc_dccc_assinglish_v2", "intro_nflc_kannada_v1", "run_mahotsav_luck", "intro_onglish_v1", "pre_barring_bengali_v2", "intro_flc_onglish_v1", "feedback_google", "safe_custody_extension_submitted", "intro_assinglish_v1", "safe_custody_extension_closure", "bill_communication", "esim_cancelled_journey", "run_bangalore", "ibcc_dccc_onglish_v2", "intro_nflc_assinglish_v1", "intro_flc_hinglish_v1", "vic_upc_reminder", "intro_flc_tinglish_v1", "run_mohatsav_reminder", "intro_flc_pinglish_v1", "bill_due"

  ];

async function fetchTemplateData() {
  const results = [];
  const batchSize = 50; // Facebook batch limit
  const url = `https://graph.facebook.com/${API_VERSION}`;
  
  for (let i = 0; i < TEMPLATE_NAMES.length; i += batchSize) {
    const batchNames = TEMPLATE_NAMES.slice(i, i + batchSize);
    const batchPayload = {
      access_token: ACCESS_TOKEN,
      batch: batchNames.map(name => ({
        method: 'GET',
        name: name,
        relative_url: `${BUSINESS_ID}/message_templates?fields=name,category&name=${name}`
      }))
    };

    try {
      const response = await axios.post(url, batchPayload);
      
      response.data.forEach((item, index) => {
        const templateName = batchNames[index];
        try {
          if (item.code === 200) {
            const data = JSON.parse(item.body);
            // Find exact match
            const template = data.data.find(t => t.name === templateName);
            
            if (template) {
              results.push({
                name: template.name,
                category: template.category,
                id: template.id,
                status: 'Success'
              });
            } else {
              results.push({
                name: templateName,
                category: 'NOT FOUND',
                id: '',
                status: 'No exact match'
              });
            }
          } else {
            results.push({
              name: templateName,
              category: 'ERROR',
              id: '',
              status: `HTTP ${item.code}: ${item.body}`
            });
          }
        } catch (e) {
          results.push({
            name: templateName,
            category: 'ERROR',
            id: '',
            status: 'Response parse error'
          });
        }
      });
      
      console.log(`Processed batch ${Math.floor(i/batchSize) + 1}/${Math.ceil(TEMPLATE_NAMES.length/batchSize)}`);
      
      // Add delay between batches
      await new Promise(resolve => setTimeout(resolve, 2000));
    } catch (error) {
      console.error(`Batch ${Math.floor(i/batchSize) + 1} failed:`, error.message);
      // Add all names in failed batch to results with error status
      batchNames.forEach(name => {
        results.push({
          name: name,
          category: 'ERROR',
          id: '',
          status: 'Batch request failed'
        });
      });
    }
  }
  
  return results;
}

async function exportToExcel(data) {
  const workbook = new ExcelJS.Workbook();
  const worksheet = workbook.addWorksheet('Template Categories');
  
  // Add headers
  worksheet.columns = [
    { header: 'Template Name', key: 'name', width: 40 },
    { header: 'Category', key: 'category', width: 20 },
    { header: 'Template ID', key: 'id', width: 25 },
    { header: 'Status', key: 'status', width: 30 }
  ];
  
  // Add data
  data.forEach(item => worksheet.addRow(item));
  
  // Style header row
  worksheet.getRow(1).eachCell(cell => {
    cell.font = { bold: true };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFD3D3D3' }
    };
  });
  
  // Add conditional formatting for errors
  worksheet.addConditionalFormatting({
    ref: 'D2:D' + (data.length + 1),
    rules: [
      {
        type: 'containsText',
        operator: 'containsText',
        text: 'ERROR',
        style: { fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFCCCC' } } }
      },
      {
        type: 'containsText',
        operator: 'containsText',
        text: 'NOT FOUND',
        style: { fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFCC' } } }
      }
    ]
  });
  
  // Save file
  await workbook.xlsx.writeFile(OUTPUT_FILE);
  console.log(`Excel file saved: ${OUTPUT_FILE}`);
}

async function main() {
  try {
    console.log(`Fetching data for ${TEMPLATE_NAMES.length} templates...`);
    const templateData = await fetchTemplateData();
    
    console.log('Exporting to Excel...');
    await exportToExcel(templateData);
    
    console.log('Process completed!');
    console.log(`- Total templates: ${templateData.length}`);
    console.log(`- Success: ${templateData.filter(t => t.status === 'Success').length}`);
    console.log(`- Errors: ${templateData.filter(t => t.status.includes('ERROR')).length}`);
    console.log(`- Not found: ${templateData.filter(t => t.status === 'No exact match').length}`);
  } catch (error) {
    console.error('Process failed:', error);
  }
}

main();