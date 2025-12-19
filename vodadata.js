const { writeFileSync } = require('fs');
const { join } = require('path');
const { convertArrayToCSV } = require('json2csv');
const ExcelJS = require('exceljs');

// Sample data (replace with your full data)
const data = [
    /* 1 */
    {
        "_id" : "upi_autopay1",
        "count" : 324058
    },
    
    /* 2 */
    {
        "_id" : "post_cycle_change_eng",
        "count" : 166971
    },
    
    /* 3 */
    {
        "_id" : "qr_due_date_english_v2",
        "count" : 151361
    },
    
    /* 4 */
    {
        "_id" : "qr_payment_reminder_new_alt",
        "count" : 147654
    },
    
    /* 5 */
    {
        "_id" : "vic_mnp_hindi_eng2",
        "count" : 138038
    },
    
    /* 6 */
    {
        "_id" : "upi_autopay_template",
        "count" : 103327
    },
    
    /* 7 */
    {
        "_id" : "chat_verify_final",
        "count" : 101274
    },
    
    /* 8 */
    {
        "_id" : "qr_predue_hindi_v1",
        "count" : 83885
    },
    
    /* 9 */
    {
        "_id" : "telco",
        "count" : 80219
    },
    
    /* 10 */
    {
        "_id" : "qr_predue_marathi_v1",
        "count" : 71511
    },
    
    /* 11 */
    {
        "_id" : "pre_due_connect",
        "count" : 61689
    },
    
    /* 12 */
    {
        "_id" : "qr_vic_bill_due_push",
        "count" : 54097
    },
    
    /* 13 */
    {
        "_id" : "qr_vic_bill_notify_5_alt",
        "count" : 53413
    },
    
    /* 14 */
    {
        "_id" : "auto_debit_1",
        "count" : 51609
    },
    
    /* 15 */
    {
        "_id" : "vini_callconnected_morethan15_final",
        "count" : 46217
    },
    
    /* 16 */
    {
        "_id" : "qr_due_date_alert",
        "count" : 44980
    },
    
    /* 17 */
    {
        "_id" : "qr_predue_guj_v1",
        "count" : 42218
    },
    
    /* 18 */
    {
        "_id" : "qr_predue_mal_v1",
        "count" : 36242
    },
    
    /* 19 */
    {
        "_id" : "mnp_hindi_eng_mar",
        "count" : 34791
    },
    
    /* 20 */
    {
        "_id" : "qr_vic_bill_notify_5",
        "count" : 29432
    },
    
    /* 21 */
    {
        "_id" : "qr_priority_1",
        "count" : 29130
    },
    
    /* 22 */
    {
        "_id" : "qr_predue_tam_v1",
        "count" : 28263
    },
    
    /* 23 */
    {
        "_id" : "qr_predue_kan_v1",
        "count" : 27799
    },
    
    /* 24 */
    {
        "_id" : "mnp_hindi_eng_guj",
        "count" : 27784
    },
    
    /* 25 */
    {
        "_id" : "post_barring_english",
        "count" : 27394
    },
    
    /* 26 */
    {
        "_id" : "pre_barring_hindi_v2",
        "count" : 21963
    },
    
    /* 27 */
    {
        "_id" : "fotm_j1",
        "count" : 20305
    },
    
    /* 28 */
    {
        "_id" : "prebarring_wa1",
        "count" : 16256
    },
    
    /* 29 */
    {
        "_id" : "intro_flc_english_v1",
        "count" : 14499
    },
    
    /* 30 */
    {
        "_id" : "ir_proactive_utility",
        "count" : 13895
    },
    
    /* 31 */
    {
        "_id" : "ir_usa_utility",
        "count" : 13782
    },
    
    /* 32 */
    {
        "_id" : "esim_trigger",
        "count" : 11888
    },
    
    /* 33 */
    {
        "_id" : "pre_barring_gujarati_v2",
        "count" : 10823
    },
    
    /* 34 */
    {
        "_id" : "upi_autopay_v100",
        "count" : 10574
    },
    
    /* 35 */
    {
        "_id" : "mnp_hindi_eng_tam",
        "count" : 10530
    },
    
    /* 36 */
    {
        "_id" : "vic_deactive2",
        "count" : 10430
    },
    
    /* 37 */
    {
        "_id" : "ir_troubleshoot",
        "count" : 9969
    },
    
    /* 38 */
    {
        "_id" : "ir_usa_email",
        "count" : 9949
    },
    
    /* 39 */
    {
        "_id" : "mnp_hindi_eng_punj",
        "count" : 9727
    },
    
    /* 40 */
    {
        "_id" : "mnp_hindi_eng_tel",
        "count" : 8493
    },
    
    /* 41 */
    {
        "_id" : "upi_autopay",
        "count" : 8249
    },
    
    /* 42 */
    {
        "_id" : "qr_paymentt_d14",
        "count" : 7902
    },
    
    /* 43 */
    {
        "_id" : "pre_barring_tamil_v2",
        "count" : 7395
    },
    
    /* 44 */
    {
        "_id" : "mnp_hindi_eng_mang",
        "count" : 7248
    },
    
    /* 45 */
    {
        "_id" : "email_bounce_1",
        "count" : 7080
    },
    
    /* 46 */
    {
        "_id" : "into_ivr_api_mcq_survey_hindi_v1",
        "count" : 7007
    },
    
    /* 47 */
    {
        "_id" : "pre_suspension_hindi_v2",
        "count" : 6919
    },
    
    /* 48 */
    {
        "_id" : "pre_barring_malayalam_v2",
        "count" : 6884
    },
    
    /* 49 */
    {
        "_id" : "qr_paymentt_d24_v2",
        "count" : 6581
    },
    
    /* 50 */
    {
        "_id" : "intro_english_v1",
        "count" : 5509
    },
    
    /* 51 */
    {
        "_id" : "ibcc_dccc_english_v1",
        "count" : 5112
    },
    
    /* 52 */
    {
        "_id" : "chat_verification_family_last",
        "count" : 5100
    },
    
    /* 53 */
    {
        "_id" : "mnp_hindi_eng_kan",
        "count" : 4963
    },
    
    /* 54 */
    {
        "_id" : "qr_predue_hindi_30_plus_v1",
        "count" : 4363
    },
    
    /* 55 */
    {
        "_id" : "qr_predue_marathi_30_plus",
        "count" : 4254
    },
    
    /* 56 */
    {
        "_id" : "mnp_hindi_eng_beng",
        "count" : 3997
    },
    
    /* 57 */
    {
        "_id" : "due_date_alert_english_30",
        "count" : 3985
    },
    
    /* 58 */
    {
        "_id" : "qr_priority_2",
        "count" : 3912
    },
    
    /* 59 */
    {
        "_id" : "pre_suspension_gujarati_v2",
        "count" : 3505
    },
    
    /* 60 */
    {
        "_id" : "ibcc_dccc_hindi_v1",
        "count" : 3118
    },
    
    /* 61 */
    {
        "_id" : "family_delinking_ibcc_and_others",
        "count" : 3083
    },
    
    /* 62 */
    {
        "_id" : "family_delinking_vi_app",
        "count" : 2987
    },
    
    /* 63 */
    {
        "_id" : "intro_nflc_english_v1",
        "count" : 2811
    },
    
    /* 64 */
    {
        "_id" : "intro_flc_hindi_v1",
        "count" : 2755
    },
    
    /* 65 */
    {
        "_id" : "pre_barring_marathi_v2",
        "count" : 2373
    },
    
    /* 66 */
    {
        "_id" : "family_delinking_retail_obcc",
        "count" : 2244
    },
    
    /* 67 */
    {
        "_id" : "qr_vic_suspended2",
        "count" : 2145
    },
    
    /* 68 */
    {
        "_id" : "ir_usa_utitlity",
        "count" : 1967
    },
    
    /* 69 */
    {
        "_id" : "qr_paymentt_d18",
        "count" : 1932
    },
    
    /* 70 */
    {
        "_id" : "esim_trigger_1",
        "count" : 1878
    },
    
    /* 71 */
    {
        "_id" : "mnp_hindi_v1",
        "count" : 1854
    },
    
    /* 72 */
    {
        "_id" : "qr_predue_guj_30_plus_v1",
        "count" : 1823
    },
    
    /* 73 */
    {
        "_id" : "email_bounce_3",
        "count" : 1739
    },
    
    /* 74 */
    {
        "_id" : "update_email",
        "count" : 1712
    },
    
    /* 75 */
    {
        "_id" : "qr_predue_mal_30_plus",
        "count" : 1708
    },
    
    /* 76 */
    {
        "_id" : "presus_wa",
        "count" : 1688
    },
    
    /* 77 */
    {
        "_id" : "intro_hindi_v1",
        "count" : 1561
    },
    
    /* 78 */
    {
        "_id" : "vic_refund_conversion5",
        "count" : 1556
    },
    
    /* 79 */
    {
        "_id" : "vic_due_refund7",
        "count" : 1452
    },
    
    /* 80 */
    {
        "_id" : "qr_predue_tam_30_plus",
        "count" : 1137
    },
    
    /* 81 */
    {
        "_id" : "pre_barring_kannada_v2",
        "count" : 1119
    },
    
    /* 82 */
    {
        "_id" : "into_ivr_api_mcq_survey_english_v1",
        "count" : 1099
    },
    
    /* 83 */
    {
        "_id" : "incomplete_chat",
        "count" : 1090
    },
    
    /* 84 */
    {
        "_id" : "pre_suspension_malayalam_v2",
        "count" : 1064
    },
    
    /* 85 */
    {
        "_id" : "p2p_hindi_v1",
        "count" : 1032
    },
    
    /* 86 */
    {
        "_id" : "chat_verification_plan_final",
        "count" : 1004
    },
    
    /* 87 */
    {
        "_id" : "qr_predue_kan_30_plus",
        "count" : 982
    },
    
    /* 88 */
    {
        "_id" : "ibcc_dccc_gujarati_v1",
        "count" : 977
    },
    
    /* 89 */
    {
        "_id" : "intro_gujrati_v1",
        "count" : 876
    },
    
    /* 90 */
    {
        "_id" : "ibcc_dccc_marathi_v2",
        "count" : 843
    },
    
    /* 91 */
    {
        "_id" : "into_ivr_api_mcq_survey_bengali_v1",
        "count" : 835
    },
    
    /* 92 */
    {
        "_id" : "wa_communication_bangla",
        "count" : 812
    },
    
    /* 93 */
    {
        "_id" : "mnp_gujarati_v1",
        "count" : 811
    },
    
    /* 94 */
    {
        "_id" : "mnp_hindi_eng_oriya",
        "count" : 782
    },
    
    /* 95 */
    {
        "_id" : "pre_suspension_marathi_v2",
        "count" : 759
    },
    
    /* 96 */
    {
        "_id" : "intro_flc_gujrati_v1",
        "count" : 702
    },
    
    /* 97 */
    {
        "_id" : "not_my_number_1",
        "count" : 679
    },
    
    /* 98 */
    {
        "_id" : "not_my_no",
        "count" : 679
    },
    
    /* 99 */
    {
        "_id" : "incomplete_chat_user",
        "count" : 604
    },
    
    /* 100 */
    {
        "_id" : "intro_tamil_v1",
        "count" : 598
    },
    
    /* 101 */
    {
        "_id" : "intro_flc_tamil_v1",
        "count" : 556
    },
    
    /* 102 */
    {
        "_id" : "intro_flc_marathi_v1",
        "count" : 540
    },
    
    /* 103 */
    {
        "_id" : "ibcc_dccc_tamil_v2",
        "count" : 522
    },
    
    /* 104 */
    {
        "_id" : "into_ivr_api_mcq_survey_tamil_v1",
        "count" : 501
    },
    
    /* 105 */
    {
        "_id" : "chat_verification_alternate_final",
        "count" : 492
    },
    
    /* 106 */
    {
        "_id" : "sanchar_not_my_number",
        "count" : 484
    },
    
    /* 107 */
    {
        "_id" : "into_ivr_api_mcq_survey_marathi_v1",
        "count" : 454
    },
    
    /* 108 */
    {
        "_id" : "qr_paymentt_d28_v2",
        "count" : 442
    },
    
    /* 109 */
    {
        "_id" : "intro_nflc_hindi_v1",
        "count" : 421
    },
    
    /* 110 */
    {
        "_id" : "p2p_bengali_v1",
        "count" : 400
    },
    
    /* 111 */
    {
        "_id" : "intro_flc_malayalam_v1",
        "count" : 396
    },
    
    /* 112 */
    {
        "_id" : "into_ivr_api_mcq_survey_gujarati_v1",
        "count" : 393
    },
    
    /* 113 */
    {
        "_id" : "vic_bill_due_push",
        "count" : 374
    },
    
    /* 114 */
    {
        "_id" : "safe_custody_activation_submitted",
        "count" : 358
    },
    
    /* 115 */
    {
        "_id" : "intro_malayalam_v1",
        "count" : 357
    },
    
    /* 116 */
    {
        "_id" : "safe_custody_activation_resolved",
        "count" : 356
    },
    
    /* 117 */
    {
        "_id" : "ibcc_dccc_malayalam_v2",
        "count" : 334
    },
    
    /* 118 */
    {
        "_id" : "into_ivr_api_mcq_survey_malayalam_v1",
        "count" : 333
    },
    
    /* 119 */
    {
        "_id" : "intro_bengali_v1",
        "count" : 312
    },
    
    /* 120 */
    {
        "_id" : "safe_custody_reminder_15",
        "count" : 280
    },
    
    /* 121 */
    {
        "_id" : "intro_marathi_v1",
        "count" : 252
    },
    
    /* 122 */
    {
        "_id" : "intro_flc_bengali_v1",
        "count" : 244
    },
    
    /* 123 */
    {
        "_id" : "ir_proactive_greetings",
        "count" : 235
    },
    
    /* 124 */
    {
        "_id" : "intro_kannada_v1",
        "count" : 234
    },
    
    /* 125 */
    {
        "_id" : "p2p_gujarati_v1",
        "count" : 230
    },
    
    /* 126 */
    {
        "_id" : "mnp_marathi_v1",
        "count" : 209
    },
    
    /* 127 */
    {
        "_id" : "not_required_1",
        "count" : 200
    },
    
    /* 128 */
    {
        "_id" : "chat_verification_billing_final",
        "count" : 199
    },
    
    /* 129 */
    {
        "_id" : "into_ivr_api_mcq_survey_telugu_v1",
        "count" : 199
    },
    
    /* 130 */
    {
        "_id" : "p2p_marathi_v1",
        "count" : 198
    },
    
    /* 131 */
    {
        "_id" : "ibcc_dccc_bengali_v1",
        "count" : 181
    },
    
    /* 132 */
    {
        "_id" : "ibcc_dccc_punjabi_v1",
        "count" : 157
    },
    
    /* 133 */
    {
        "_id" : "pre_suspension_tamil_v2",
        "count" : 155
    },
    
    /* 134 */
    {
        "_id" : "intro_flc_punjabi_v1",
        "count" : 149
    },
    
    /* 135 */
    {
        "_id" : "ibcc_dccc_telugu_v2",
        "count" : 143
    },
    
    /* 136 */
    {
        "_id" : "socio_postpaid_v1",
        "count" : 143
    },
    
    /* 137 */
    {
        "_id" : "sanchar_not_required",
        "count" : 141
    },
    
    /* 138 */
    {
        "_id" : "into_ivr_api_mcq_survey_punjabi_v1",
        "count" : 121
    },
    
    /* 139 */
    {
        "_id" : "ibcc_dccc_kannada_v2",
        "count" : 114
    },
    
    /* 140 */
    {
        "_id" : "mnp_bengali_v1",
        "count" : 114
    },
    
    /* 141 */
    {
        "_id" : "intro_nflc_marathi_v1",
        "count" : 107
    },
    
    /* 142 */
    {
        "_id" : "intro_telugu_v1",
        "count" : 103
    },
    
    /* 143 */
    {
        "_id" : "intro_flc_telugu_v1",
        "count" : 98
    },
    
    /* 144 */
    {
        "_id" : "safe_custody_expired",
        "count" : 94
    },
    
    /* 145 */
    {
        "_id" : "intro_nflc_tamil_v1",
        "count" : 92
    },
    
    /* 146 */
    {
        "_id" : "into_ivr_api_mcq_survey_kannada_v1",
        "count" : 87
    },
    
    /* 147 */
    {
        "_id" : "intro_nflc_gujarati_v1",
        "count" : 77
    },
    
    /* 148 */
    {
        "_id" : "intro_minglish_v1",
        "count" : 74
    },
    
    /* 149 */
    {
        "_id" : "qr_predue_ben_v1",
        "count" : 67
    },
    
    /* 150 */
    {
        "_id" : "intro_flc_kannada_v1",
        "count" : 65
    },
    
    /* 151 */
    {
        "_id" : "pre_suspension_kannada_v2",
        "count" : 44
    },
    
    /* 152 */
    {
        "_id" : "intro_hinglish_v1",
        "count" : 42
    },
    
    /* 153 */
    {
        "_id" : "intro_nflc_malayalam_v1",
        "count" : 42
    },
    
    /* 154 */
    {
        "_id" : "intro_punjabi_v1",
        "count" : 37
    },
    
    /* 155 */
    {
        "_id" : "intro_nflc_bengali_v1",
        "count" : 29
    },
    
    /* 156 */
    {
        "_id" : "safe_custody_extension_closure",
        "count" : 28
    },
    
    /* 157 */
    {
        "_id" : "safe_custody_extension_submitted",
        "count" : 28
    },
    
    /* 158 */
    {
        "_id" : "intro_nflc_punjabi_v1",
        "count" : 26
    },
    
    /* 159 */
    {
        "_id" : "intro_flc_assinglish_v1",
        "count" : 22
    },
    
    /* 160 */
    {
        "_id" : "intro_nflc_telugu_v1",
        "count" : 16
    },
    
    /* 161 */
    {
        "_id" : "qr_predue_ben_30_plus",
        "count" : 13
    },
    
    /* 162 */
    {
        "_id" : "intro_onglish_v1",
        "count" : 13
    },
    
    /* 163 */
    {
        "_id" : "prebarring_wa1_bn",
        "count" : 12
    },
    
    /* 164 */
    {
        "_id" : "prebarring_wa1_ml",
        "count" : 10
    },
    
    /* 165 */
    {
        "_id" : "intro_flc_onglish_v1",
        "count" : 10
    },
    
    /* 166 */
    {
        "_id" : "intro_nflc_kannada_v1",
        "count" : 9
    },
    
    /* 167 */
    {
        "_id" : "intro_assinglish_v1",
        "count" : 9
    },
    
    /* 168 */
    {
        "_id" : "prebarring_wa1_kn",
        "count" : 5
    },
    
    /* 169 */
    {
        "_id" : "prebarring_wa1_gu",
        "count" : 5
    },
    
    /* 170 */
    {
        "_id" : "presus_wa_gu",
        "count" : 5
    },
    
    /* 171 */
    {
        "_id" : "prebarring_wa1_mr",
        "count" : 5
    },
    
    /* 172 */
    {
        "_id" : "presus_wa_bn",
        "count" : 5
    },
    
    /* 173 */
    {
        "_id" : "prebarring_wa1_hindi",
        "count" : 5
    },
    
    /* 174 */
    {
        "_id" : "prebarring_wa1_Guj",
        "count" : 5
    },
    
    /* 175 */
    {
        "_id" : "presus_wa_hindi",
        "count" : 5
    },
    
    /* 176 */
    {
        "_id" : "ibcc_dccc_assinglish_v2",
        "count" : 4
    },
    
    /* 177 */
    {
        "_id" : "esim_cancelled_journey",
        "count" : 2
    },
    
    /* 178 */
    {
        "_id" : "ibcc_dccc_onglish_v2",
        "count" : 2
    },
    
    /* 179 */
    {
        "_id" : "intro_nflc_onglish_v1",
        "count" : 1
    },
    
    /* 180 */
    {
        "_id" : "intro_flc_tinglish_v1",
        "count" : 1
    },
    
    /* 181 */
    {
        "_id" : "intro_nflc_assinglish_v1",
        "count" : 1
    },
    /* 1 */
    {
        "_id" : "upi_autopay1",
        "count" : 620918
    },
    
    /* 2 */
    {
        "_id" : "qr_payment_reminder_new_alt",
        "count" : 353535
    },
    
    /* 3 */
    {
        "_id" : "qr_vic_bill_notify_5",
        "count" : 210912
    },
    
    /* 4 */
    {
        "_id" : "vic_mnp_hindi_eng2",
        "count" : 192656
    },
    
    /* 5 */
    {
        "_id" : "qr_predue_hindi_v1",
        "count" : 170644
    },
    
    /* 6 */
    {
        "_id" : "qr_due_date_english_v2",
        "count" : 135180
    },
    
    /* 7 */
    {
        "_id" : "vi_9dec_invoice",
        "count" : 117708
    },
    
    /* 8 */
    {
        "_id" : "chat_verify_final",
        "count" : 114983
    },
    
    /* 9 */
    {
        "_id" : "qr_predue_guj_v1",
        "count" : 113011
    },
    
    /* 10 */
    {
        "_id" : "vini_callconnected_morethan15_final",
        "count" : 96983
    },
    
    /* 11 */
    {
        "_id" : "auto_debit_1",
        "count" : 90508
    },
    
    /* 12 */
    {
        "_id" : "iwd_east",
        "count" : 84427
    },
    
    /* 13 */
    {
        "_id" : "qr_due_date_alert",
        "count" : 82122
    },
    
    /* 14 */
    {
        "_id" : "pre_due_connect",
        "count" : 80766
    },
    
    /* 15 */
    {
        "_id" : "upi_autopay_template",
        "count" : 76675
    },
    
    /* 16 */
    {
        "_id" : "telco",
        "count" : 66160
    },
    
    /* 17 */
    {
        "_id" : "qr_vic_bill_due_push",
        "count" : 60703
    },
    
    /* 18 */
    {
        "_id" : "mnp_hindi_eng_mar",
        "count" : 45092
    },
    
    /* 19 */
    {
        "_id" : "qr_predue_marathi_v1",
        "count" : 41993
    },
    
    /* 20 */
    {
        "_id" : "post_barring_english",
        "count" : 39966
    },
    
    /* 21 */
    {
        "_id" : "pre_cycle_change_eng",
        "count" : 38361
    },
    
    /* 22 */
    {
        "_id" : "qr_predue_tam_v1",
        "count" : 36933
    },
    
    /* 23 */
    {
        "_id" : "qr_predue_ben_v1",
        "count" : 36827
    },
    
    /* 24 */
    {
        "_id" : "mnp_hindi_eng_guj",
        "count" : 32263
    },
    
    /* 25 */
    {
        "_id" : "qr_vic_suspended2",
        "count" : 27290
    },
    
    /* 26 */
    {
        "_id" : "vic_deactive2",
        "count" : 20557
    },
    
    /* 27 */
    {
        "_id" : "fotm_j2",
        "count" : 20308
    },
    
    /* 28 */
    {
        "_id" : "guj_pre",
        "count" : 20144
    },
    
    /* 29 */
    {
        "_id" : "qr_priority_1",
        "count" : 20086
    },
    
    /* 30 */
    {
        "_id" : "vic_ban",
        "count" : 19258
    },
    
    /* 31 */
    {
        "_id" : "intro_flc_english_v1",
        "count" : 19255
    },
    
    /* 32 */
    {
        "_id" : "qr_vic_bill_notify_5_alt",
        "count" : 18482
    },
    
    /* 33 */
    {
        "_id" : "qr_predue_kan_v1",
        "count" : 17421
    },
    
    /* 34 */
    {
        "_id" : "ir_proactive_utility",
        "count" : 17282
    },
    
    /* 35 */
    {
        "_id" : "ir_usa_utility",
        "count" : 17023
    },
    
    /* 36 */
    {
        "_id" : "simex",
        "count" : 16855
    },
    
    /* 37 */
    {
        "_id" : "vic_ban1",
        "count" : 14956
    },
    
    /* 38 */
    {
        "_id" : "pre_barring_hindi_v2",
        "count" : 14272
    },
    
    /* 39 */
    {
        "_id" : "mnp_hindi_eng_punj",
        "count" : 13129
    },
    
    /* 40 */
    {
        "_id" : "esim_trigger",
        "count" : 13093
    },
    
    /* 41 */
    {
        "_id" : "mnp_hindi_eng_tam",
        "count" : 13024
    },
    
    /* 42 */
    {
        "_id" : "pre_suspension_hindi_v2",
        "count" : 12824
    },
    
    /* 43 */
    {
        "_id" : "ir_troubleshoot",
        "count" : 12573
    },
    
    /* 44 */
    {
        "_id" : "ir_usa_email",
        "count" : 12489
    },
    
    /* 45 */
    {
        "_id" : "update_email_app",
        "count" : 11938
    },
    
    /* 46 */
    {
        "_id" : "qr_paymentt_d14",
        "count" : 11708
    },
    
    /* 47 */
    {
        "_id" : "mnp_hindi_eng_tel",
        "count" : 11116
    },
    
    /* 48 */
    {
        "_id" : "qr_paymentt_d24_v2",
        "count" : 10774
    },
    
    /* 49 */
    {
        "_id" : "fotm_j3",
        "count" : 10154
    },
    
    /* 50 */
    {
        "_id" : "mnp_hindi_eng_mang",
        "count" : 9696
    },
    
    /* 51 */
    {
        "_id" : "qr_predue_hindi_30_plus_v1",
        "count" : 9122
    },
    
    /* 52 */
    {
        "_id" : "qr_paymentt_d18",
        "count" : 8903
    },
    
    /* 53 */
    {
        "_id" : "qr_predue_mal_v1",
        "count" : 8657
    },
    
    /* 54 */
    {
        "_id" : "into_ivr_api_mcq_survey_hindi_v1",
        "count" : 8525
    },
    
    /* 55 */
    {
        "_id" : "pre_barring_malayalam_v2",
        "count" : 7661
    },
    
    /* 56 */
    {
        "_id" : "family_delinking_ibcc_and_others",
        "count" : 7281
    },
    
    /* 57 */
    {
        "_id" : "intro_english_v1",
        "count" : 7188
    },
    
    /* 58 */
    {
        "_id" : "pre_barring_marathi_v2",
        "count" : 6797
    },
    
    /* 59 */
    {
        "_id" : "mnp_hindi_eng_kan",
        "count" : 6379
    },
    
    /* 60 */
    {
        "_id" : "chat_verification_family_last",
        "count" : 6363
    },
    
    /* 61 */
    {
        "_id" : "ibcc_dccc_english_v1",
        "count" : 6130
    },
    
    /* 62 */
    {
        "_id" : "pre_suspension_marathi_v2",
        "count" : 5986
    },
    
    /* 63 */
    {
        "_id" : "qr_priority_2",
        "count" : 5641
    },
    
    /* 64 */
    {
        "_id" : "prebarring_wa1",
        "count" : 5415
    },
    
    /* 65 */
    {
        "_id" : "mnp_hindi_eng_beng",
        "count" : 5302
    },
    
    /* 66 */
    {
        "_id" : "due_date_alert_english_30",
        "count" : 4218
    },
    
    /* 67 */
    {
        "_id" : "presus_wa",
        "count" : 3977
    },
    
    /* 68 */
    {
        "_id" : "ibcc_dccc_hindi_v1",
        "count" : 3974
    },
    
    /* 69 */
    {
        "_id" : "pre_barring_tamil_v2",
        "count" : 3955
    },
    
    /* 70 */
    {
        "_id" : "family_delinking_vi_app",
        "count" : 3912
    },
    
    /* 71 */
    {
        "_id" : "intro_flc_hindi_v1",
        "count" : 3781
    },
    
    /* 72 */
    {
        "_id" : "intro_nflc_english_v1",
        "count" : 3761
    },
    
    /* 73 */
    {
        "_id" : "mnp_hindi_v1",
        "count" : 3575
    },
    
    /* 74 */
    {
        "_id" : "pre_barring_gujarati_v2",
        "count" : 3463
    },
    
    /* 75 */
    {
        "_id" : "qr_predue_guj_30_plus_v1",
        "count" : 3199
    },
    
    /* 76 */
    {
        "_id" : "pre_suspension_kannada_v2",
        "count" : 3051
    },
    
    /* 77 */
    {
        "_id" : "family_delinking_retail_obcc",
        "count" : 3028
    },
    
    /* 78 */
    {
        "_id" : "email_bounce_1",
        "count" : 2921
    },
    
    /* 79 */
    {
        "_id" : "esim_faulty",
        "count" : 2877
    },
    
    /* 80 */
    {
        "_id" : "vic_refund_conversion5",
        "count" : 2787
    },
    
    /* 81 */
    {
        "_id" : "vic_bill_due_push",
        "count" : 2782
    },
    
    /* 82 */
    {
        "_id" : "vic_due_refund7",
        "count" : 2645
    },
    
    /* 83 */
    {
        "_id" : "qr_predue_marathi_30_plus",
        "count" : 2345
    },
    
    /* 84 */
    {
        "_id" : "ir_usa_utitlity",
        "count" : 2308
    },
    
    /* 85 */
    {
        "_id" : "esim_trigger_1",
        "count" : 2283
    },
    
    /* 86 */
    {
        "_id" : "intro_hindi_v1",
        "count" : 2079
    },
    
    /* 87 */
    {
        "_id" : "p2p_hindi_v1",
        "count" : 1787
    },
    
    /* 88 */
    {
        "_id" : "qr_predue_tam_30_plus",
        "count" : 1609
    },
    
    /* 89 */
    {
        "_id" : "update_email",
        "count" : 1583
    },
    
    /* 90 */
    {
        "_id" : "incomplete_chat",
        "count" : 1339
    },
    
    /* 91 */
    {
        "_id" : "qr_predue_ben_30_plus",
        "count" : 1316
    },
    
    /* 92 */
    {
        "_id" : "mnp_gujarati_v1",
        "count" : 1312
    },
    
    /* 93 */
    {
        "_id" : "ibcc_dccc_gujarati_v1",
        "count" : 1299
    },
    
    /* 94 */
    {
        "_id" : "into_ivr_api_mcq_survey_english_v1",
        "count" : 1297
    },
    
    /* 95 */
    {
        "_id" : "pre_barring_kannada_v2",
        "count" : 1219
    },
    
    /* 96 */
    {
        "_id" : "chat_verification_plan_final",
        "count" : 1159
    },
    
    /* 97 */
    {
        "_id" : "intro_gujrati_v1",
        "count" : 1075
    },
    
    /* 98 */
    {
        "_id" : "mnp_hindi_eng_oriya",
        "count" : 1022
    },
    
    /* 99 */
    {
        "_id" : "into_ivr_api_mcq_survey_bengali_v1",
        "count" : 1015
    },
    
    /* 100 */
    {
        "_id" : "ibcc_dccc_marathi_v2",
        "count" : 997
    },
    
    /* 101 */
    {
        "_id" : "intro_flc_gujrati_v1",
        "count" : 953
    },
    
    /* 102 */
    {
        "_id" : "email_bounce_3",
        "count" : 942
    },
    
    /* 103 */
    {
        "_id" : "qr_paymentt_d28_v2",
        "count" : 929
    },
    
    /* 104 */
    {
        "_id" : "p2p_bengali_v1",
        "count" : 878
    },
    
    /* 105 */
    {
        "_id" : "frequent_traveller",
        "count" : 843
    },
    
    /* 106 */
    {
        "_id" : "intro_tamil_v1",
        "count" : 802
    },
    
    /* 107 */
    {
        "_id" : "pre_suspension_tamil_v2",
        "count" : 789
    },
    
    /* 108 */
    {
        "_id" : "incomplete_chat_user",
        "count" : 787
    },
    
    /* 109 */
    {
        "_id" : "intro_flc_tamil_v1",
        "count" : 737
    },
    
    /* 110 */
    {
        "_id" : "intro_flc_marathi_v1",
        "count" : 731
    },
    
    /* 111 */
    {
        "_id" : "qr_predue_kan_30_plus",
        "count" : 686
    },
    
    /* 112 */
    {
        "_id" : "into_ivr_api_mcq_survey_tamil_v1",
        "count" : 673
    },
    
    /* 113 */
    {
        "_id" : "chat_verification_alternate_final",
        "count" : 663
    },
    
    /* 114 */
    {
        "_id" : "pre_suspension_gujarati_v2",
        "count" : 655
    },
    
    /* 115 */
    {
        "_id" : "ibcc_dccc_tamil_v2",
        "count" : 621
    },
    
    /* 116 */
    {
        "_id" : "sanchar_not_my_number",
        "count" : 580
    },
    
    /* 117 */
    {
        "_id" : "into_ivr_api_mcq_survey_marathi_v1",
        "count" : 528
    },
    
    /* 118 */
    {
        "_id" : "intro_flc_malayalam_v1",
        "count" : 505
    },
    
    /* 119 */
    {
        "_id" : "intro_nflc_hindi_v1",
        "count" : 485
    },
    
    /* 120 */
    {
        "_id" : "into_ivr_api_mcq_survey_malayalam_v1",
        "count" : 452
    },
    
    /* 121 */
    {
        "_id" : "pre_suspension_bengali_v2",
        "count" : 442
    },
    
    /* 122 */
    {
        "_id" : "into_ivr_api_mcq_survey_gujarati_v1",
        "count" : 437
    },
    
    /* 123 */
    {
        "_id" : "mnp_marathi_v1",
        "count" : 416
    },
    
    /* 124 */
    {
        "_id" : "safe_custody_activation_resolved",
        "count" : 416
    },
    
    /* 125 */
    {
        "_id" : "safe_custody_activation_submitted",
        "count" : 416
    },
    
    /* 126 */
    {
        "_id" : "p2p_gujarati_v1",
        "count" : 389
    },
    
    /* 127 */
    {
        "_id" : "intro_malayalam_v1",
        "count" : 375
    },
    
    /* 128 */
    {
        "_id" : "intro_bengali_v1",
        "count" : 375
    },
    
    /* 129 */
    {
        "_id" : "safe_custody_reminder_15",
        "count" : 363
    },
    
    /* 130 */
    {
        "_id" : "p2p_marathi_v1",
        "count" : 351
    },
    
    /* 131 */
    {
        "_id" : "ir_proactive_greetings",
        "count" : 331
    },
    
    /* 132 */
    {
        "_id" : "not_my_no",
        "count" : 331
    },
    
    /* 133 */
    {
        "_id" : "not_my_number_1",
        "count" : 331
    },
    
    /* 134 */
    {
        "_id" : "intro_marathi_v1",
        "count" : 320
    },
    
    /* 135 */
    {
        "_id" : "intro_flc_bengali_v1",
        "count" : 310
    },
    
    /* 136 */
    {
        "_id" : "qr_predue_mal_30_plus",
        "count" : 297
    },
    
    /* 137 */
    {
        "_id" : "mnp_bengali_v1",
        "count" : 294
    },
    
    /* 138 */
    {
        "_id" : "ibcc_dccc_malayalam_v2",
        "count" : 294
    },
    
    /* 139 */
    {
        "_id" : "intro_kannada_v1",
        "count" : 280
    },
    
    /* 140 */
    {
        "_id" : "into_ivr_api_mcq_survey_telugu_v1",
        "count" : 261
    },
    
    /* 141 */
    {
        "_id" : "chat_verification_billing_final",
        "count" : 242
    },
    
    /* 142 */
    {
        "_id" : "intro_flc_punjabi_v1",
        "count" : 228
    },
    
    /* 143 */
    {
        "_id" : "ibcc_dccc_bengali_v1",
        "count" : 206
    },
    
    /* 144 */
    {
        "_id" : "ibcc_dccc_telugu_v2",
        "count" : 194
    },
    
    /* 145 */
    {
        "_id" : "ibcc_dccc_punjabi_v1",
        "count" : 167
    },
    
    /* 146 */
    {
        "_id" : "socio_postpaid_v1",
        "count" : 167
    },
    
    /* 147 */
    {
        "_id" : "intro_nflc_tamil_v1",
        "count" : 154
    },
    
    /* 148 */
    {
        "_id" : "intro_telugu_v1",
        "count" : 152
    },
    
    /* 149 */
    {
        "_id" : "intro_nflc_marathi_v1",
        "count" : 149
    },
    
    /* 150 */
    {
        "_id" : "ibcc_dccc_kannada_v2",
        "count" : 139
    },
    
    /* 151 */
    {
        "_id" : "intro_flc_telugu_v1",
        "count" : 136
    },
    
    /* 152 */
    {
        "_id" : "into_ivr_api_mcq_survey_kannada_v1",
        "count" : 133
    },
    
    /* 153 */
    {
        "_id" : "into_ivr_api_mcq_survey_punjabi_v1",
        "count" : 133
    },
    
    /* 154 */
    {
        "_id" : "pre_suspension_malayalam_v2",
        "count" : 114
    },
    
    /* 155 */
    {
        "_id" : "intro_flc_kannada_v1",
        "count" : 109
    },
    
    /* 156 */
    {
        "_id" : "intro_minglish_v1",
        "count" : 109
    },
    
    /* 157 */
    {
        "_id" : "sanchar_not_required",
        "count" : 105
    },
    
    /* 158 */
    {
        "_id" : "safe_custody_expired",
        "count" : 101
    },
    
    /* 159 */
    {
        "_id" : "intro_nflc_malayalam_v1",
        "count" : 101
    },
    
    /* 160 */
    {
        "_id" : "intro_nflc_gujarati_v1",
        "count" : 98
    },
    
    /* 161 */
    {
        "_id" : "not_required_1",
        "count" : 94
    },
    
    /* 162 */
    {
        "_id" : "intro_hinglish_v1",
        "count" : 81
    },
    
    /* 163 */
    {
        "_id" : "pre_barring_bengali_v2",
        "count" : 64
    },
    
    /* 164 */
    {
        "_id" : "esim_nudge",
        "count" : 62
    },
    
    /* 165 */
    {
        "_id" : "intro_punjabi_v1",
        "count" : 46
    },
    
    /* 166 */
    {
        "_id" : "intro_nflc_punjabi_v1",
        "count" : 40
    },
    
    /* 167 */
    {
        "_id" : "intro_nflc_bengali_v1",
        "count" : 31
    },
    
    /* 168 */
    {
        "_id" : "intro_flc_assinglish_v1",
        "count" : 28
    },
    
    /* 169 */
    {
        "_id" : "safe_custody_extension_submitted",
        "count" : 26
    },
    
    /* 170 */
    {
        "_id" : "safe_custody_extension_closure",
        "count" : 25
    },
    
    /* 171 */
    {
        "_id" : "ibcc_dccc_assinglish_v2",
        "count" : 19
    },
    
    /* 172 */
    {
        "_id" : "intro_nflc_kannada_v1",
        "count" : 18
    },
    
    /* 173 */
    {
        "_id" : "prebarring_wa1_mr",
        "count" : 16
    },
    
    /* 174 */
    {
        "_id" : "intro_nflc_telugu_v1",
        "count" : 14
    },
    
    /* 175 */
    {
        "_id" : "prebarring_wa1_bn",
        "count" : 13
    },
    
    /* 176 */
    {
        "_id" : "prebarring_wa1_gu",
        "count" : 12
    },
    
    /* 177 */
    {
        "_id" : "presus_wa_gu",
        "count" : 12
    },
    
    /* 178 */
    {
        "_id" : "presus_wa_ml",
        "count" : 11
    },
    
    /* 179 */
    {
        "_id" : "presus_wa_ta",
        "count" : 11
    },
    
    /* 180 */
    {
        "_id" : "prebarring_wa1_kn",
        "count" : 11
    },
    
    /* 181 */
    {
        "_id" : "presus_wa_kn",
        "count" : 11
    },
    
    /* 182 */
    {
        "_id" : "presus_wa_mr",
        "count" : 11
    },
    
    /* 183 */
    {
        "_id" : "presus_wa_bn",
        "count" : 11
    },
    
    /* 184 */
    {
        "_id" : "prebarring_wa1_ta",
        "count" : 11
    },
    
    /* 185 */
    {
        "_id" : "intro_onglish_v1",
        "count" : 11
    },
    
    /* 186 */
    {
        "_id" : "prebarring_wa1_ml",
        "count" : 6
    },
    
    /* 187 */
    {
        "_id" : "feedback_google",
        "count" : 6
    },
    
    /* 188 */
    {
        "_id" : "intro_nflc_assinglish_v1",
        "count" : 6
    },
    
    /* 189 */
    {
        "_id" : "prebarring_wa1_hindi",
        "count" : 5
    },
    
    /* 190 */
    {
        "_id" : "presus_wa_hindi",
        "count" : 5
    },
    
    /* 191 */
    {
        "_id" : "intro_assinglish_v1",
        "count" : 5
    },
    
    /* 192 */
    {
        "_id" : "esim_cancelled_journey",
        "count" : 4
    },
    
    /* 193 */
    {
        "_id" : "ibcc_dccc_onglish_v2",
        "count" : 4
    },
    
    /* 194 */
    {
        "_id" : "intro_flc_onglish_v1",
        "count" : 3
    },
    
    /* 195 */
    {
        "_id" : "",
        "count" : 2
    },
    
    /* 196 */
    {
        "_id" : "intro_nflc_onglish_v1",
        "count" : 1
    },
    /* 1 */
    {
        "_id" : "upi_autopay1",
        "count" : 618251
    },
    
    /* 2 */
    {
        "_id" : "qr_payment_reminder_new_alt",
        "count" : 423310
    },
    
    /* 3 */
    {
        "_id" : "qr_vic_bill_notify_5",
        "count" : 253526
    },
    
    /* 4 */
    {
        "_id" : "vic_mnp_hindi_eng2",
        "count" : 169909
    },
    
    /* 5 */
    {
        "_id" : "qr_predue_hindi_v1",
        "count" : 130982
    },
    
    /* 6 */
    {
        "_id" : "qr_due_date_english_v2",
        "count" : 111971
    },
    
    /* 7 */
    {
        "_id" : "chat_verify_final",
        "count" : 107717
    },
    
    /* 8 */
    {
        "_id" : "telco",
        "count" : 102835
    },
    
    /* 9 */
    {
        "_id" : "upi_autopay_template",
        "count" : 96709
    },
    
    /* 10 */
    {
        "_id" : "qr_predue_guj_v1",
        "count" : 78536
    },
    
    /* 11 */
    {
        "_id" : "qr_vic_bill_due_push",
        "count" : 71374
    },
    
    /* 12 */
    {
        "_id" : "update_email_app",
        "count" : 63992
    },
    
    /* 13 */
    {
        "_id" : "vini_callconnected_morethan15_final",
        "count" : 56699
    },
    
    /* 14 */
    {
        "_id" : "qr_due_date_alert",
        "count" : 53222
    },
    
    /* 15 */
    {
        "_id" : "pre_due_connect",
        "count" : 52882
    },
    
    /* 16 */
    {
        "_id" : "qr_predue_marathi_v1",
        "count" : 47072
    },
    
    /* 17 */
    {
        "_id" : "mnp_hindi_eng_mar",
        "count" : 39797
    },
    
    /* 18 */
    {
        "_id" : "prebarring_wa1_hindi",
        "count" : 31507
    },
    
    /* 19 */
    {
        "_id" : "qr_predue_tam_v1",
        "count" : 30712
    },
    
    /* 20 */
    {
        "_id" : "upi_autopay",
        "count" : 28748
    },
    
    /* 21 */
    {
        "_id" : "mnp_hindi_eng_guj",
        "count" : 27905
    },
    
    /* 22 */
    {
        "_id" : "post_barring_english",
        "count" : 27003
    },
    
    /* 23 */
    {
        "_id" : "upi_autopay_v100",
        "count" : 22429
    },
    
    /* 24 */
    {
        "_id" : "intro_flc_english_v1",
        "count" : 18103
    },
    
    /* 25 */
    {
        "_id" : "ir_usa_utility",
        "count" : 17667
    },
    
    /* 26 */
    {
        "_id" : "ir_proactive_utility",
        "count" : 17462
    },
    
    /* 27 */
    {
        "_id" : "qr_paymentt_d14",
        "count" : 17397
    },
    
    /* 28 */
    {
        "_id" : "wa_profile",
        "count" : 17382
    },
    
    /* 29 */
    {
        "_id" : "prebarring_wa1",
        "count" : 17265
    },
    
    /* 30 */
    {
        "_id" : "simex",
        "count" : 16744
    },
    
    /* 31 */
    {
        "_id" : "qr_vic_suspended2",
        "count" : 15678
    },
    
    /* 32 */
    {
        "_id" : "qr_predue_kan_v1",
        "count" : 15439
    },
    
    /* 33 */
    {
        "_id" : "vic_deactive2",
        "count" : 14203
    },
    
    /* 34 */
    {
        "_id" : "ir_troubleshoot",
        "count" : 13827
    },
    
    /* 35 */
    {
        "_id" : "ir_usa_email",
        "count" : 12974
    },
    
    /* 36 */
    {
        "_id" : "mnp_hindi_eng_tam",
        "count" : 12334
    },
    
    /* 37 */
    {
        "_id" : "pre_barring_marathi_v2",
        "count" : 12008
    },
    
    /* 38 */
    {
        "_id" : "mnp_hindi_eng_punj",
        "count" : 11537
    },
    
    /* 39 */
    {
        "_id" : "mnp_hindi_eng_tel",
        "count" : 11168
    },
    
    /* 40 */
    {
        "_id" : "esim_trigger",
        "count" : 10918
    },
    
    /* 41 */
    {
        "_id" : "mnp_hindi_eng_mang",
        "count" : 10588
    },
    
    /* 42 */
    {
        "_id" : "qr_predue_mal_v1",
        "count" : 10511
    },
    
    /* 43 */
    {
        "_id" : "qr_paymentt_d18",
        "count" : 10446
    },
    
    /* 44 */
    {
        "_id" : "presus_wa_hindi",
        "count" : 9672
    },
    
    /* 45 */
    {
        "_id" : "update_email",
        "count" : 9637
    },
    
    /* 46 */
    {
        "_id" : "into_ivr_api_mcq_survey_hindi_v1",
        "count" : 8616
    },
    
    /* 47 */
    {
        "_id" : "qr_priority_2",
        "count" : 8068
    },
    
    /* 48 */
    {
        "_id" : "qr_predue_hindi_30_plus_v1",
        "count" : 7894
    },
    
    /* 49 */
    {
        "_id" : "qr_paymentt_d24_v2",
        "count" : 7822
    },
    
    /* 50 */
    {
        "_id" : "prebarring_wa1_gu",
        "count" : 7203
    },
    
    /* 51 */
    {
        "_id" : "intro_english_v1",
        "count" : 7133
    },
    
    /* 52 */
    {
        "_id" : "vic_bill_due_push",
        "count" : 6876
    },
    
    /* 53 */
    {
        "_id" : "presus_wa",
        "count" : 6840
    },
    
    /* 54 */
    {
        "_id" : "prebarring_wa1_kn",
        "count" : 6731
    },
    
    /* 55 */
    {
        "_id" : "prebarring_wa1_ta",
        "count" : 6433
    },
    
    /* 56 */
    {
        "_id" : "chat_verification_family_last",
        "count" : 6371
    },
    
    /* 57 */
    {
        "_id" : "mnp_hindi_eng_kan",
        "count" : 6312
    },
    
    /* 58 */
    {
        "_id" : "ibcc_dccc_english_v1",
        "count" : 6024
    },
    
    /* 59 */
    {
        "_id" : "esim_nudge",
        "count" : 5795
    },
    
    /* 60 */
    {
        "_id" : "qr_payment_reminder_new",
        "count" : 5447
    },
    
    /* 61 */
    {
        "_id" : "email_bounce_1",
        "count" : 5073
    },
    
    /* 62 */
    {
        "_id" : "mnp_hindi_eng_beng",
        "count" : 4929
    },
    
    /* 63 */
    {
        "_id" : "qr_predue_ben_v1",
        "count" : 4760
    },
    
    /* 64 */
    {
        "_id" : "qr_priority_1",
        "count" : 4704
    },
    
    /* 65 */
    {
        "_id" : "mnp_hindi_v1",
        "count" : 4367
    },
    
    /* 66 */
    {
        "_id" : "family_delinking_ibcc_and_others",
        "count" : 4236
    },
    
    /* 67 */
    {
        "_id" : "intro_nflc_english_v1",
        "count" : 4129
    },
    
    /* 68 */
    {
        "_id" : "presus_wa_ta",
        "count" : 4047
    },
    
    /* 69 */
    {
        "_id" : "intro_flc_hindi_v1",
        "count" : 3559
    },
    
    /* 70 */
    {
        "_id" : "ibcc_dccc_hindi_v1",
        "count" : 3483
    },
    
    /* 71 */
    {
        "_id" : "family_delinking_vi_app",
        "count" : 3335
    },
    
    /* 72 */
    {
        "_id" : "esim_faulty",
        "count" : 2861
    },
    
    /* 73 */
    {
        "_id" : "qr_predue_guj_30_plus_v1",
        "count" : 2778
    },
    
    /* 74 */
    {
        "_id" : "due_date_alert_english_30",
        "count" : 2719
    },
    
    /* 75 */
    {
        "_id" : "presus_wa_gu",
        "count" : 2642
    },
    
    /* 76 */
    {
        "_id" : "prebarring_wa1_ml",
        "count" : 2588
    },
    
    /* 77 */
    {
        "_id" : "family_delinking_retail_obcc",
        "count" : 2497
    },
    
    /* 78 */
    {
        "_id" : "ir_usa_utitlity",
        "count" : 2474
    },
    
    /* 79 */
    {
        "_id" : "presus_wa_ml",
        "count" : 2406
    },
    
    /* 80 */
    {
        "_id" : "qr_predue_marathi_30_plus",
        "count" : 2392
    },
    
    /* 81 */
    {
        "_id" : "vic_due_refund7",
        "count" : 2292
    },
    
    /* 82 */
    {
        "_id" : "prebarring_wa1_bn",
        "count" : 2190
    },
    
    /* 83 */
    {
        "_id" : "vic_refund_conversion5",
        "count" : 2111
    },
    
    /* 84 */
    {
        "_id" : "p2p_hindi_v1",
        "count" : 2044
    },
    
    /* 85 */
    {
        "_id" : "intro_hindi_v1",
        "count" : 1837
    },
    
    /* 86 */
    {
        "_id" : "esim_trigger_1",
        "count" : 1808
    },
    
    /* 87 */
    {
        "_id" : "presus_wa_bn",
        "count" : 1780
    },
    
    /* 88 */
    {
        "_id" : "qr_predue_tam_30_plus",
        "count" : 1568
    },
    
    /* 89 */
    {
        "_id" : "not_my_no",
        "count" : 1519
    },
    
    /* 90 */
    {
        "_id" : "not_my_number_1",
        "count" : 1518
    },
    
    /* 91 */
    {
        "_id" : "email_bounce_3",
        "count" : 1391
    },
    
    /* 92 */
    {
        "_id" : "into_ivr_api_mcq_survey_english_v1",
        "count" : 1379
    },
    
    /* 93 */
    {
        "_id" : "incomplete_chat",
        "count" : 1375
    },
    
    /* 94 */
    {
        "_id" : "into_ivr_api_mcq_survey_bengali_v1",
        "count" : 1341
    },
    
    /* 95 */
    {
        "_id" : "mnp_gujarati_v1",
        "count" : 1300
    },
    
    /* 96 */
    {
        "_id" : "chat_verification_plan_final",
        "count" : 1207
    },
    
    /* 97 */
    {
        "_id" : "mnp_hindi_eng_oriya",
        "count" : 1065
    },
    
    /* 98 */
    {
        "_id" : "ibcc_dccc_gujarati_v1",
        "count" : 1056
    },
    
    /* 99 */
    {
        "_id" : "payment_reminder",
        "count" : 1003
    },
    
    /* 100 */
    {
        "_id" : "intro_gujrati_v1",
        "count" : 998
    },
    
    /* 101 */
    {
        "_id" : "ibcc_dccc_marathi_v2",
        "count" : 997
    },
    
    /* 102 */
    {
        "_id" : "intro_tamil_v1",
        "count" : 951
    },
    
    /* 103 */
    {
        "_id" : "p2p_bengali_v1",
        "count" : 910
    },
    
    /* 104 */
    {
        "_id" : "pre_suspension_marathi_v2",
        "count" : 852
    },
    
    /* 105 */
    {
        "_id" : "frequent_traveller",
        "count" : 836
    },
    
    /* 106 */
    {
        "_id" : "intro_flc_gujrati_v1",
        "count" : 811
    },
    
    /* 107 */
    {
        "_id" : "qr_predue_mal_30_plus",
        "count" : 796
    },
    
    /* 108 */
    {
        "_id" : "sanchar_not_my_number",
        "count" : 785
    },
    
    /* 109 */
    {
        "_id" : "qr_predue_kan_30_plus",
        "count" : 769
    },
    
    /* 110 */
    {
        "_id" : "into_ivr_api_mcq_survey_tamil_v1",
        "count" : 718
    },
    
    /* 111 */
    {
        "_id" : "incomplete_chat_user",
        "count" : 709
    },
    
    /* 112 */
    {
        "_id" : "intro_flc_tamil_v1",
        "count" : 695
    },
    
    /* 113 */
    {
        "_id" : "ibcc_dccc_tamil_v2",
        "count" : 640
    },
    
    /* 114 */
    {
        "_id" : "intro_flc_marathi_v1",
        "count" : 625
    },
    
    /* 115 */
    {
        "_id" : "mnp_marathi_v1",
        "count" : 585
    },
    
    /* 116 */
    {
        "_id" : "intro_flc_malayalam_v1",
        "count" : 546
    },
    
    /* 117 */
    {
        "_id" : "chat_verification_alternate_final",
        "count" : 537
    },
    
    /* 118 */
    {
        "_id" : "intro_malayalam_v1",
        "count" : 520
    },
    
    /* 119 */
    {
        "_id" : "into_ivr_api_mcq_survey_malayalam_v1",
        "count" : 514
    },
    
    /* 120 */
    {
        "_id" : "presus_wa_kn",
        "count" : 510
    },
    
    /* 121 */
    {
        "_id" : "into_ivr_api_mcq_survey_marathi_v1",
        "count" : 509
    },
    
    /* 122 */
    {
        "_id" : "intro_nflc_hindi_v1",
        "count" : 487
    },
    
    /* 123 */
    {
        "_id" : "into_ivr_api_mcq_survey_gujarati_v1",
        "count" : 467
    },
    
    /* 124 */
    {
        "_id" : "safe_custody_activation_resolved",
        "count" : 447
    },
    
    /* 125 */
    {
        "_id" : "safe_custody_activation_submitted",
        "count" : 447
    },
    
    /* 126 */
    {
        "_id" : "p2p_marathi_v1",
        "count" : 447
    },
    
    /* 127 */
    {
        "_id" : "intro_bengali_v1",
        "count" : 429
    },
    
    /* 128 */
    {
        "_id" : "safe_custody_reminder_15",
        "count" : 410
    },
    
    /* 129 */
    {
        "_id" : "ibcc_dccc_malayalam_v2",
        "count" : 399
    },
    
    /* 130 */
    {
        "_id" : "not_required_1",
        "count" : 395
    },
    
    /* 131 */
    {
        "_id" : "mnp_bengali_v1",
        "count" : 388
    },
    
    /* 132 */
    {
        "_id" : "qr_paymentt_d28_v2",
        "count" : 388
    },
    
    /* 133 */
    {
        "_id" : "intro_flc_bengali_v1",
        "count" : 371
    },
    
    /* 134 */
    {
        "_id" : "intro_kannada_v1",
        "count" : 363
    },
    
    /* 135 */
    {
        "_id" : "p2p_gujarati_v1",
        "count" : 361
    },
    
    /* 136 */
    {
        "_id" : "ir_proactive_greetings",
        "count" : 345
    },
    
    /* 137 */
    {
        "_id" : "intro_marathi_v1",
        "count" : 308
    },
    
    /* 138 */
    {
        "_id" : "into_ivr_api_mcq_survey_telugu_v1",
        "count" : 261
    },
    
    /* 139 */
    {
        "_id" : "ibcc_dccc_bengali_v1",
        "count" : 226
    },
    
    /* 140 */
    {
        "_id" : "intro_flc_punjabi_v1",
        "count" : 208
    },
    
    /* 141 */
    {
        "_id" : "ibcc_dccc_kannada_v2",
        "count" : 197
    },
    
    /* 142 */
    {
        "_id" : "ibcc_dccc_telugu_v2",
        "count" : 196
    },
    
    /* 143 */
    {
        "_id" : "sanchar_not_required",
        "count" : 176
    },
    
    /* 144 */
    {
        "_id" : "into_ivr_api_mcq_survey_punjabi_v1",
        "count" : 168
    },
    
    /* 145 */
    {
        "_id" : "chat_verification_billing_final",
        "count" : 165
    },
    
    /* 146 */
    {
        "_id" : "run_mohatsav_wa",
        "count" : 157
    },
    
    /* 147 */
    {
        "_id" : null,
        "count" : 153
    },
    
    /* 148 */
    {
        "_id" : "socio_postpaid_v1",
        "count" : 149
    },
    
    /* 149 */
    {
        "_id" : "intro_nflc_marathi_v1",
        "count" : 149
    },
    
    /* 150 */
    {
        "_id" : "intro_flc_kannada_v1",
        "count" : 146
    },
    
    /* 151 */
    {
        "_id" : "ibcc_dccc_punjabi_v1",
        "count" : 138
    },
    
    /* 152 */
    {
        "_id" : "qr_predue_ben_30_plus",
        "count" : 136
    },
    
    /* 153 */
    {
        "_id" : "intro_nflc_tamil_v1",
        "count" : 132
    },
    
    /* 154 */
    {
        "_id" : "intro_flc_telugu_v1",
        "count" : 125
    },
    
    /* 155 */
    {
        "_id" : "intro_telugu_v1",
        "count" : 121
    },
    
    /* 156 */
    {
        "_id" : "into_ivr_api_mcq_survey_kannada_v1",
        "count" : 120
    },
    
    /* 157 */
    {
        "_id" : "intro_nflc_gujarati_v1",
        "count" : 107
    },
    
    /* 158 */
    {
        "_id" : "safe_custody_expired",
        "count" : 103
    },
    
    /* 159 */
    {
        "_id" : "intro_minglish_v1",
        "count" : 85
    },
    
    /* 160 */
    {
        "_id" : "intro_nflc_malayalam_v1",
        "count" : 72
    },
    
    /* 161 */
    {
        "_id" : "intro_hinglish_v1",
        "count" : 61
    },
    
    /* 162 */
    {
        "_id" : "intro_punjabi_v1",
        "count" : 46
    },
    
    /* 163 */
    {
        "_id" : "intro_flc_assinglish_v1",
        "count" : 43
    },
    
    /* 164 */
    {
        "_id" : "intro_nflc_bengali_v1",
        "count" : 40
    },
    
    /* 165 */
    {
        "_id" : "feedback_google",
        "count" : 34
    },
    
    /* 166 */
    {
        "_id" : "intro_nflc_telugu_v1",
        "count" : 29
    },
    
    /* 167 */
    {
        "_id" : "intro_nflc_kannada_v1",
        "count" : 27
    },
    
    /* 168 */
    {
        "_id" : "intro_nflc_punjabi_v1",
        "count" : 20
    },
    
    /* 169 */
    {
        "_id" : "ibcc_dccc_assinglish_v2",
        "count" : 19
    },
    
    /* 170 */
    {
        "_id" : "",
        "count" : 11
    },
    
    /* 171 */
    {
        "_id" : "intro_onglish_v1",
        "count" : 9
    },
    
    /* 172 */
    {
        "_id" : "intro_flc_onglish_v1",
        "count" : 7
    },
    
    /* 173 */
    {
        "_id" : "safe_custody_extension_closure",
        "count" : 5
    },
    
    /* 174 */
    {
        "_id" : "esim_cancelled_journey",
        "count" : 5
    },
    
    /* 175 */
    {
        "_id" : "safe_custody_extension_submitted",
        "count" : 3
    },
    
    /* 176 */
    {
        "_id" : "intro_nflc_assinglish_v1",
        "count" : 3
    },
    
    /* 177 */
    {
        "_id" : "ibcc_dccc_onglish_v2",
        "count" : 3
    },
    
    /* 178 */
    {
        "_id" : "intro_flc_hinglish_v1",
        "count" : 2
    },
    
    /* 179 */
    {
        "_id" : "vic_upc_reminder",
        "count" : 1
    },
    /* 1 */
    {
        "_id" : "qr_vic_bill_due_push",
        "count" : 408067
    },
    
    /* 2 */
    {
        "_id" : "qr_payment_reminder_new_alt",
        "count" : 353248
    },
    
    /* 3 */
    {
        "_id" : "qr_vic_bill_notify_5",
        "count" : 274137
    },
    
    /* 4 */
    {
        "_id" : "vic_mnp_hindi_eng2",
        "count" : 189694
    },
    
    /* 5 */
    {
        "_id" : "upi_autopay1",
        "count" : 179296
    },
    
    /* 6 */
    {
        "_id" : "vic_ban1",
        "count" : 154568
    },
    
    /* 7 */
    {
        "_id" : "qr_predue_hindi_v1",
        "count" : 146881
    },
    
    /* 8 */
    {
        "_id" : "upi_autopay_template",
        "count" : 140194
    },
    
    /* 9 */
    {
        "_id" : "ipl_ktn",
        "count" : 130231
    },
    
    /* 10 */
    {
        "_id" : "vini_callconnected_morethan15_final",
        "count" : 122951
    },
    
    /* 11 */
    {
        "_id" : "telco",
        "count" : 116784
    },
    
    /* 12 */
    {
        "_id" : "chat_verify_final",
        "count" : 87728
    },
    
    /* 13 */
    {
        "_id" : "qr_due_date_english_v2",
        "count" : 84254
    },
    
    /* 14 */
    {
        "_id" : "pre_due_connect",
        "count" : 78966
    },
    
    /* 15 */
    {
        "_id" : "qr_predue_marathi_v1",
        "count" : 74052
    },
    
    /* 16 */
    {
        "_id" : "post_barring_english",
        "count" : 50869
    },
    
    /* 17 */
    {
        "_id" : "qr_predue_tam_v1",
        "count" : 49213
    },
    
    /* 18 */
    {
        "_id" : null,
        "count" : 48844
    },
    
    /* 19 */
    {
        "_id" : "mnp_hindi_eng_mar",
        "count" : 42832
    },
    
    /* 20 */
    {
        "_id" : "qr_vic_bill_notify_alt",
        "count" : 38553
    },
    
    /* 21 */
    {
        "_id" : "post_cycle_change_eng",
        "count" : 38357
    },
    
    /* 22 */
    {
        "_id" : "mnp_hindi_eng_guj",
        "count" : 34363
    },
    
    /* 23 */
    {
        "_id" : "qr_predue_kan_v1",
        "count" : 31036
    },
    
    /* 24 */
    {
        "_id" : "qr_due_date_alert",
        "count" : 30870
    },
    
    /* 25 */
    {
        "_id" : "qr_predue_ben_v1",
        "count" : 30450
    },
    
    /* 26 */
    {
        "_id" : "auto_debit_1",
        "count" : 28831
    },
    
    /* 27 */
    {
        "_id" : "qr_priority_1",
        "count" : 26792
    },
    
    /* 28 */
    {
        "_id" : "qr_predue_mal_v1",
        "count" : 24119
    },
    
    /* 29 */
    {
        "_id" : "qr_vic_suspended2",
        "count" : 19483
    },
    
    /* 30 */
    {
        "_id" : "qr_paymentt_d18",
        "count" : 18562
    },
    
    /* 31 */
    {
        "_id" : "vic_deactive2",
        "count" : 18373
    },
    
    /* 32 */
    {
        "_id" : "qr_predue_guj_v1",
        "count" : 18063
    },
    
    /* 33 */
    {
        "_id" : "intro_flc_english_v1",
        "count" : 17978
    },
    
    /* 34 */
    {
        "_id" : "ir_usa_utility",
        "count" : 17691
    },
    
    /* 35 */
    {
        "_id" : "ir_proactive_utility",
        "count" : 17363
    },
    
    /* 36 */
    {
        "_id" : "upi_autopay_v100",
        "count" : 14601
    },
    
    /* 37 */
    {
        "_id" : "ir_troubleshoot",
        "count" : 14553
    },
    
    /* 38 */
    {
        "_id" : "mnp_hindi_eng_tam",
        "count" : 13711
    },
    
    /* 39 */
    {
        "_id" : "prebarring_wa1_hindi",
        "count" : 13405
    },
    
    /* 40 */
    {
        "_id" : "ir_usa_email",
        "count" : 12967
    },
    
    /* 41 */
    {
        "_id" : "mnp_hindi_eng_punj",
        "count" : 12241
    },
    
    /* 42 */
    {
        "_id" : "mnp_hindi_eng_tel",
        "count" : 11413
    },
    
    /* 43 */
    {
        "_id" : "esim_trigger",
        "count" : 10794
    },
    
    /* 44 */
    {
        "_id" : "mnp_hindi_eng_mang",
        "count" : 10209
    },
    
    /* 45 */
    {
        "_id" : "into_ivr_api_mcq_survey_hindi_v1",
        "count" : 8601
    },
    
    /* 46 */
    {
        "_id" : "qr_paymentt_d24_v2",
        "count" : 8478
    },
    
    /* 47 */
    {
        "_id" : "pre_cycle_change_eng",
        "count" : 7443
    },
    
    /* 48 */
    {
        "_id" : "prebarring_wa1",
        "count" : 7380
    },
    
    /* 49 */
    {
        "_id" : "intro_english_v1",
        "count" : 6728
    },
    
    /* 50 */
    {
        "_id" : "presus_wa_hindi",
        "count" : 6529
    },
    
    /* 51 */
    {
        "_id" : "qr_predue_hindi_30_plus_v1",
        "count" : 6521
    },
    
    /* 52 */
    {
        "_id" : "mnp_hindi_eng_kan",
        "count" : 6328
    },
    
    /* 53 */
    {
        "_id" : "ibcc_dccc_english_v1",
        "count" : 6092
    },
    
    /* 54 */
    {
        "_id" : "family_delinking_ibcc_and_others",
        "count" : 6041
    },
    
    /* 55 */
    {
        "_id" : "",
        "count" : 5909
    },
    
    /* 56 */
    {
        "_id" : "qr_priority_2",
        "count" : 5784
    },
    
    /* 57 */
    {
        "_id" : "email_bounce_1",
        "count" : 5709
    },
    
    /* 58 */
    {
        "_id" : "mnp_hindi_eng_beng",
        "count" : 5491
    },
    
    /* 59 */
    {
        "_id" : "prebarring_wa1_ta",
        "count" : 5124
    },
    
    /* 60 */
    {
        "_id" : "chat_verification_family_last",
        "count" : 5108
    },
    
    /* 61 */
    {
        "_id" : "qr_paymentt_d14",
        "count" : 5015
    },
    
    /* 62 */
    {
        "_id" : "pre_barring_marathi_v2",
        "count" : 4489
    },
    
    /* 63 */
    {
        "_id" : "mnp_hindi_v1",
        "count" : 3801
    },
    
    /* 64 */
    {
        "_id" : "ibcc_dccc_hindi_v1",
        "count" : 3722
    },
    
    /* 65 */
    {
        "_id" : "intro_flc_hindi_v1",
        "count" : 3559
    },
    
    /* 66 */
    {
        "_id" : "family_delinking_vi_app",
        "count" : 3554
    },
    
    /* 67 */
    {
        "_id" : "intro_nflc_english_v1",
        "count" : 3471
    },
    
    /* 68 */
    {
        "_id" : "qr_predue_marathi_30_plus",
        "count" : 3182
    },
    
    /* 69 */
    {
        "_id" : "presus_wa_ml",
        "count" : 3132
    },
    
    /* 70 */
    {
        "_id" : "ir_usa_utitlity",
        "count" : 2647
    },
    
    /* 71 */
    {
        "_id" : "due_date_alert_english_30",
        "count" : 2626
    },
    
    /* 72 */
    {
        "_id" : "presus_wa",
        "count" : 2591
    },
    
    /* 73 */
    {
        "_id" : "family_delinking_retail_obcc",
        "count" : 2591
    },
    
    /* 74 */
    {
        "_id" : "vic_refund_conversion5",
        "count" : 2473
    },
    
    /* 75 */
    {
        "_id" : "update_email",
        "count" : 2313
    },
    
    /* 76 */
    {
        "_id" : "vic_bill_due_push",
        "count" : 2307
    },
    
    /* 77 */
    {
        "_id" : "prebarring_wa1_gu",
        "count" : 2250
    },
    
    /* 78 */
    {
        "_id" : "vic_due_refund7",
        "count" : 2182
    },
    
    /* 79 */
    {
        "_id" : "esim_trigger_1",
        "count" : 2058
    },
    
    /* 80 */
    {
        "_id" : "intro_hindi_v1",
        "count" : 1908
    },
    
    /* 81 */
    {
        "_id" : "presus_wa_mr",
        "count" : 1868
    },
    
    /* 82 */
    {
        "_id" : "qr_predue_tam_30_plus",
        "count" : 1864
    },
    
    /* 83 */
    {
        "_id" : "presus_wa_gu",
        "count" : 1857
    },
    
    /* 84 */
    {
        "_id" : "qr_predue_kan_30_plus",
        "count" : 1787
    },
    
    /* 85 */
    {
        "_id" : "p2p_hindi_v1",
        "count" : 1672
    },
    
    /* 86 */
    {
        "_id" : "email_bounce_3",
        "count" : 1640
    },
    
    /* 87 */
    {
        "_id" : "into_ivr_api_mcq_survey_english_v1",
        "count" : 1353
    },
    
    /* 88 */
    {
        "_id" : "incomplete_chat",
        "count" : 1348
    },
    
    /* 89 */
    {
        "_id" : "prebarring_wa1_kn",
        "count" : 1245
    },
    
    /* 90 */
    {
        "_id" : "into_ivr_api_mcq_survey_bengali_v1",
        "count" : 1207
    },
    
    /* 91 */
    {
        "_id" : "ibcc_dccc_gujarati_v1",
        "count" : 1195
    },
    
    /* 92 */
    {
        "_id" : "qr_predue_mal_30_plus",
        "count" : 1146
    },
    
    /* 93 */
    {
        "_id" : "not_my_no",
        "count" : 1134
    },
    
    /* 94 */
    {
        "_id" : "not_my_number_1",
        "count" : 1134
    },
    
    /* 95 */
    {
        "_id" : "prebarring_wa1_ml",
        "count" : 1074
    },
    
    /* 96 */
    {
        "_id" : "mnp_gujarati_v1",
        "count" : 1071
    },
    
    /* 97 */
    {
        "_id" : "presus_wa_ta",
        "count" : 1010
    },
    
    /* 98 */
    {
        "_id" : "intro_gujrati_v1",
        "count" : 1010
    },
    
    /* 99 */
    {
        "_id" : "chat_verification_plan_final",
        "count" : 965
    },
    
    /* 100 */
    {
        "_id" : "ibcc_dccc_marathi_v2",
        "count" : 908
    },
    
    /* 101 */
    {
        "_id" : "mnp_hindi_eng_oriya",
        "count" : 892
    },
    
    /* 102 */
    {
        "_id" : "pre_suspension_marathi_v2",
        "count" : 877
    },
    
    /* 103 */
    {
        "_id" : "intro_tamil_v1",
        "count" : 872
    },
    
    /* 104 */
    {
        "_id" : "qr_paymentt_d28_v2",
        "count" : 809
    },
    
    /* 105 */
    {
        "_id" : "intro_flc_gujrati_v1",
        "count" : 806
    },
    
    /* 106 */
    {
        "_id" : "intro_flc_tamil_v1",
        "count" : 777
    },
    
    /* 107 */
    {
        "_id" : "qr_predue_ben_30_plus",
        "count" : 777
    },
    
    /* 108 */
    {
        "_id" : "p2p_bengali_v1",
        "count" : 731
    },
    
    /* 109 */
    {
        "_id" : "into_ivr_api_mcq_survey_tamil_v1",
        "count" : 700
    },
    
    /* 110 */
    {
        "_id" : "incomplete_chat_user",
        "count" : 679
    },
    
    /* 111 */
    {
        "_id" : "esim_nudge",
        "count" : 649
    },
    
    /* 112 */
    {
        "_id" : "presus_wa_kn",
        "count" : 617
    },
    
    /* 113 */
    {
        "_id" : "sanchar_not_my_number",
        "count" : 602
    },
    
    /* 114 */
    {
        "_id" : "intro_flc_marathi_v1",
        "count" : 589
    },
    
    /* 115 */
    {
        "_id" : "into_ivr_api_mcq_survey_marathi_v1",
        "count" : 553
    },
    
    /* 116 */
    {
        "_id" : "safe_custody_reminder_15",
        "count" : 541
    },
    
    /* 117 */
    {
        "_id" : "ibcc_dccc_tamil_v2",
        "count" : 521
    },
    
    /* 118 */
    {
        "_id" : "chat_verification_alternate_final",
        "count" : 496
    },
    
    /* 119 */
    {
        "_id" : "intro_nflc_hindi_v1",
        "count" : 494
    },
    
    /* 120 */
    {
        "_id" : "qr_predue_guj_30_plus_v1",
        "count" : 468
    },
    
    /* 121 */
    {
        "_id" : "intro_malayalam_v1",
        "count" : 466
    },
    
    /* 122 */
    {
        "_id" : "into_ivr_api_mcq_survey_gujarati_v1",
        "count" : 460
    },
    
    /* 123 */
    {
        "_id" : "safe_custody_activation_resolved",
        "count" : 443
    },
    
    /* 124 */
    {
        "_id" : "mnp_marathi_v1",
        "count" : 439
    },
    
    /* 125 */
    {
        "_id" : "safe_custody_activation_submitted",
        "count" : 439
    },
    
    /* 126 */
    {
        "_id" : "prebarring_wa1_bn",
        "count" : 436
    },
    
    /* 127 */
    {
        "_id" : "intro_flc_malayalam_v1",
        "count" : 433
    },
    
    /* 128 */
    {
        "_id" : "into_ivr_api_mcq_survey_malayalam_v1",
        "count" : 424
    },
    
    /* 129 */
    {
        "_id" : "ir_proactive_greetings",
        "count" : 416
    },
    
    /* 130 */
    {
        "_id" : "p2p_gujarati_v1",
        "count" : 384
    },
    
    /* 131 */
    {
        "_id" : "not_required_1",
        "count" : 351
    },
    
    /* 132 */
    {
        "_id" : "intro_bengali_v1",
        "count" : 338
    },
    
    /* 133 */
    {
        "_id" : "mnp_bengali_v1",
        "count" : 316
    },
    
    /* 134 */
    {
        "_id" : "p2p_marathi_v1",
        "count" : 309
    },
    
    /* 135 */
    {
        "_id" : "intro_marathi_v1",
        "count" : 306
    },
    
    /* 136 */
    {
        "_id" : "intro_flc_bengali_v1",
        "count" : 291
    },
    
    /* 137 */
    {
        "_id" : "into_ivr_api_mcq_survey_telugu_v1",
        "count" : 291
    },
    
    /* 138 */
    {
        "_id" : "ibcc_dccc_bengali_v1",
        "count" : 253
    },
    
    /* 139 */
    {
        "_id" : "intro_flc_punjabi_v1",
        "count" : 246
    },
    
    /* 140 */
    {
        "_id" : "ibcc_dccc_malayalam_v2",
        "count" : 237
    },
    
    /* 141 */
    {
        "_id" : "intro_kannada_v1",
        "count" : 234
    },
    
    /* 142 */
    {
        "_id" : "run_mohatsavwinner_reminder",
        "count" : 199
    },
    
    /* 143 */
    {
        "_id" : "socio_postpaid_v1",
        "count" : 180
    },
    
    /* 144 */
    {
        "_id" : "ibcc_dccc_punjabi_v1",
        "count" : 171
    },
    
    /* 145 */
    {
        "_id" : "sanchar_not_required",
        "count" : 163
    },
    
    /* 146 */
    {
        "_id" : "chat_verification_billing_final",
        "count" : 157
    },
    
    /* 147 */
    {
        "_id" : "into_ivr_api_mcq_survey_punjabi_v1",
        "count" : 154
    },
    
    /* 148 */
    {
        "_id" : "run_mohatsav_wa",
        "count" : 148
    },
    
    /* 149 */
    {
        "_id" : "intro_nflc_marathi_v1",
        "count" : 145
    },
    
    /* 150 */
    {
        "_id" : "intro_telugu_v1",
        "count" : 131
    },
    
    /* 151 */
    {
        "_id" : "ibcc_dccc_telugu_v2",
        "count" : 127
    },
    
    /* 152 */
    {
        "_id" : "intro_flc_telugu_v1",
        "count" : 117
    },
    
    /* 153 */
    {
        "_id" : "ibcc_dccc_kannada_v2",
        "count" : 111
    },
    
    /* 154 */
    {
        "_id" : "intro_nflc_tamil_v1",
        "count" : 111
    },
    
    /* 155 */
    {
        "_id" : "safe_custody_expired",
        "count" : 105
    },
    
    /* 156 */
    {
        "_id" : "into_ivr_api_mcq_survey_kannada_v1",
        "count" : 105
    },
    
    /* 157 */
    {
        "_id" : "presus_wa_bn",
        "count" : 103
    },
    
    /* 158 */
    {
        "_id" : "intro_minglish_v1",
        "count" : 97
    },
    
    /* 159 */
    {
        "_id" : "intro_hinglish_v1",
        "count" : 90
    },
    
    /* 160 */
    {
        "_id" : "intro_nflc_malayalam_v1",
        "count" : 82
    },
    
    /* 161 */
    {
        "_id" : "intro_nflc_gujarati_v1",
        "count" : 78
    },
    
    /* 162 */
    {
        "_id" : "intro_punjabi_v1",
        "count" : 64
    },
    
    /* 163 */
    {
        "_id" : "intro_flc_kannada_v1",
        "count" : 58
    },
    
    /* 164 */
    {
        "_id" : "intro_flc_assinglish_v1",
        "count" : 36
    },
    
    /* 165 */
    {
        "_id" : "intro_nflc_kannada_v1",
        "count" : 28
    },
    
    /* 166 */
    {
        "_id" : "intro_nflc_punjabi_v1",
        "count" : 28
    },
    
    /* 167 */
    {
        "_id" : "intro_nflc_bengali_v1",
        "count" : 25
    },
    
    /* 168 */
    {
        "_id" : "intro_nflc_telugu_v1",
        "count" : 19
    },
    
    /* 169 */
    {
        "_id" : "ibcc_dccc_assinglish_v2",
        "count" : 18
    },
    
    /* 170 */
    {
        "_id" : "intro_onglish_v1",
        "count" : 10
    },
    
    /* 171 */
    {
        "_id" : "qr_vic_bill_notify_5_alt",
        "count" : 6
    },
    
    /* 172 */
    {
        "_id" : "esim_cancelled_journey",
        "count" : 4
    },
    
    /* 173 */
    {
        "_id" : "prebarring_wa1_mr",
        "count" : 3
    },
    
    /* 174 */
    {
        "_id" : "intro_nflc_assinglish_v1",
        "count" : 3
    },
    
    /* 175 */
    {
        "_id" : "intro_flc_onglish_v1",
        "count" : 1
    },
    
    /* 176 */
    {
        "_id" : "safe_custody_extension_closure",
        "count" : 1
    },
    
    /* 177 */
    {
        "_id" : "safe_custody_extension_submitted",
        "count" : 1
    },
    
    /* 178 */
    {
        "_id" : "intro_assinglish_v1",
        "count" : 1
    },
    /* 1 */
    {
        "_id" : "qr_vic_bill_due_push",
        "count" : 603013
    },
    
    /* 2 */
    {
        "_id" : "upi_autopay1",
        "count" : 541824
    },
    
    /* 3 */
    {
        "_id" : "qr_vic_bill_notify_5",
        "count" : 340521
    },
    
    /* 4 */
    {
        "_id" : "qr_payment_reminder_new_alt",
        "count" : 256664
    },
    
    /* 5 */
    {
        "_id" : "qr_vic_suspended2",
        "count" : 207135
    },
    
    /* 6 */
    {
        "_id" : "vic_mnp_hindi_eng2",
        "count" : 190098
    },
    
    /* 7 */
    {
        "_id" : "upi_autopay_template",
        "count" : 150409
    },
    
    /* 8 */
    {
        "_id" : "vi_9dec_invoice",
        "count" : 150377
    },
    
    /* 9 */
    {
        "_id" : "chat_verify_final",
        "count" : 123884
    },
    
    /* 10 */
    {
        "_id" : "vini_callconnected_morethan15_final",
        "count" : 105744
    },
    
    /* 11 */
    {
        "_id" : "telco",
        "count" : 96777
    },
    
    /* 12 */
    {
        "_id" : "qr_predue_hindi_v1",
        "count" : 95558
    },
    
    /* 13 */
    {
        "_id" : "qr_due_date_alert",
        "count" : 91668
    },
    
    /* 14 */
    {
        "_id" : "qr_due_date_english_v2",
        "count" : 79687
    },
    
    /* 15 */
    {
        "_id" : "pre_due_connect",
        "count" : 78114
    },
    
    /* 16 */
    {
        "_id" : "pre_cycle_change_eng",
        "count" : 62846
    },
    
    /* 17 */
    {
        "_id" : "mnp_hindi_eng_mar",
        "count" : 44243
    },
    
    /* 18 */
    {
        "_id" : "qr_predue_guj_v1",
        "count" : 36246
    },
    
    /* 19 */
    {
        "_id" : "mnp_hindi_eng_guj",
        "count" : 34340
    },
    
    /* 20 */
    {
        "_id" : "post_barring_english",
        "count" : 26607
    },
    
    /* 21 */
    {
        "_id" : "qr_predue_ben_v1",
        "count" : 25947
    },
    
    /* 22 */
    {
        "_id" : "prebarring_wa1_hindi",
        "count" : 20400
    },
    
    /* 23 */
    {
        "_id" : "intro_flc_english_v1",
        "count" : 17808
    },
    
    /* 24 */
    {
        "_id" : "simex",
        "count" : 16650
    },
    
    /* 25 */
    {
        "_id" : "ir_proactive_utility",
        "count" : 16035
    },
    
    /* 26 */
    {
        "_id" : "qr_paymentt_d24_v2",
        "count" : 15669
    },
    
    /* 27 */
    {
        "_id" : "ir_usa_utility",
        "count" : 15477
    },
    
    /* 28 */
    {
        "_id" : "mnp_hindi_eng_tam",
        "count" : 14965
    },
    
    /* 29 */
    {
        "_id" : "qr_priority_1",
        "count" : 14501
    },
    
    /* 30 */
    {
        "_id" : "qr_predue_mal_v1",
        "count" : 14319
    },
    
    /* 31 */
    {
        "_id" : "vic_deactive2",
        "count" : 13974
    },
    
    /* 32 */
    {
        "_id" : "qr_paymentt_d14",
        "count" : 13166
    },
    
    /* 33 */
    {
        "_id" : "upi_autopay_v100",
        "count" : 13082
    },
    
    /* 34 */
    {
        "_id" : "ir_troubleshoot",
        "count" : 12973
    },
    
    /* 35 */
    {
        "_id" : "mnp_hindi_eng_punj",
        "count" : 11895
    },
    
    /* 36 */
    {
        "_id" : "prebarring_wa1_mr",
        "count" : 11735
    },
    
    /* 37 */
    {
        "_id" : "ir_usa_email",
        "count" : 11571
    },
    
    /* 38 */
    {
        "_id" : "mnp_hindi_eng_tel",
        "count" : 11166
    },
    
    /* 39 */
    {
        "_id" : "mnp_hindi_eng_mang",
        "count" : 10905
    },
    
    /* 40 */
    {
        "_id" : "qr_predue_marathi_v1",
        "count" : 10372
    },
    
    /* 41 */
    {
        "_id" : "esim_trigger",
        "count" : 10308
    },
    
    /* 42 */
    {
        "_id" : "into_ivr_api_mcq_survey_hindi_v1",
        "count" : 9632
    },
    
    /* 43 */
    {
        "_id" : "qr_predue_tam_v1",
        "count" : 7867
    },
    
    /* 44 */
    {
        "_id" : "high_valued_numbers_v5",
        "count" : 7760
    },
    
    /* 45 */
    {
        "_id" : "chat_verification_family_last",
        "count" : 7716
    },
    
    /* 46 */
    {
        "_id" : "upi_autopay",
        "count" : 7326
    },
    
    /* 47 */
    {
        "_id" : "presus_wa_hindi",
        "count" : 6789
    },
    
    /* 48 */
    {
        "_id" : "ibcc_dccc_english_v1",
        "count" : 6703
    },
    
    /* 49 */
    {
        "_id" : "mnp_hindi_eng_kan",
        "count" : 6508
    },
    
    /* 50 */
    {
        "_id" : "intro_english_v1",
        "count" : 6375
    },
    
    /* 51 */
    {
        "_id" : "presus_wa_mr",
        "count" : 6324
    },
    
    /* 52 */
    {
        "_id" : "prebarring_wa1_gu",
        "count" : 5576
    },
    
    /* 53 */
    {
        "_id" : "presus_wa",
        "count" : 5449
    },
    
    /* 54 */
    {
        "_id" : "prebarring_wa1_kn",
        "count" : 5429
    },
    
    /* 55 */
    {
        "_id" : "mnp_hindi_eng_beng",
        "count" : 5406
    },
    
    /* 56 */
    {
        "_id" : "family_delinking_ibcc_and_others",
        "count" : 5304
    },
    
    /* 57 */
    {
        "_id" : "prebarring_wa1",
        "count" : 5236
    },
    
    /* 58 */
    {
        "_id" : "qr_predue_hindi_30_plus_v1",
        "count" : 4789
    },
    
    /* 59 */
    {
        "_id" : "intro_nflc_english_v1",
        "count" : 4209
    },
    
    /* 60 */
    {
        "_id" : "intro_flc_hindi_v1",
        "count" : 3503
    },
    
    /* 61 */
    {
        "_id" : "family_delinking_vi_app",
        "count" : 3484
    },
    
    /* 62 */
    {
        "_id" : "mnp_hindi_v1",
        "count" : 3391
    },
    
    /* 63 */
    {
        "_id" : "due_date_alert_english_30",
        "count" : 3245
    },
    
    /* 64 */
    {
        "_id" : "presus_wa_kn",
        "count" : 3194
    },
    
    /* 65 */
    {
        "_id" : "presus_wa_ta",
        "count" : 3099
    },
    
    /* 66 */
    {
        "_id" : "ibcc_dccc_hindi_v1",
        "count" : 2966
    },
    
    /* 67 */
    {
        "_id" : "esim_faulty",
        "count" : 2845
    },
    
    /* 68 */
    {
        "_id" : "qr_paymentt_d18",
        "count" : 2832
    },
    
    /* 69 */
    {
        "_id" : "family_delinking_retail_obcc",
        "count" : 2602
    },
    
    /* 70 */
    {
        "_id" : "vic_refund_conversion5",
        "count" : 2355
    },
    
    /* 71 */
    {
        "_id" : "ir_usa_utitlity",
        "count" : 2346
    },
    
    /* 72 */
    {
        "_id" : "email_bounce_1",
        "count" : 2306
    },
    
    /* 73 */
    {
        "_id" : "intro_hindi_v1",
        "count" : 2026
    },
    
    /* 74 */
    {
        "_id" : "esim_trigger_1",
        "count" : 1894
    },
    
    /* 75 */
    {
        "_id" : "vic_due_refund7",
        "count" : 1868
    },
    
    /* 76 */
    {
        "_id" : "vic_bill_due_push",
        "count" : 1810
    },
    
    /* 77 */
    {
        "_id" : "p2p_hindi_v1",
        "count" : 1540
    },
    
    /* 78 */
    {
        "_id" : "chat_verification_plan_final",
        "count" : 1467
    },
    
    /* 79 */
    {
        "_id" : "qr_predue_guj_30_plus_v1",
        "count" : 1434
    },
    
    /* 80 */
    {
        "_id" : "not_my_no",
        "count" : 1343
    },
    
    /* 81 */
    {
        "_id" : "presus_wa_gu",
        "count" : 1298
    },
    
    /* 82 */
    {
        "_id" : "into_ivr_api_mcq_survey_english_v1",
        "count" : 1290
    },
    
    /* 83 */
    {
        "_id" : "update_email",
        "count" : 1253
    },
    
    /* 84 */
    {
        "_id" : "incomplete_chat",
        "count" : 1119
    },
    
    /* 85 */
    {
        "_id" : "ibcc_dccc_gujarati_v1",
        "count" : 1098
    },
    
    /* 86 */
    {
        "_id" : "mnp_hindi_eng_oriya",
        "count" : 1043
    },
    
    /* 87 */
    {
        "_id" : "into_ivr_api_mcq_survey_bengali_v1",
        "count" : 1029
    },
    
    /* 88 */
    {
        "_id" : "intro_flc_gujrati_v1",
        "count" : 975
    },
    
    /* 89 */
    {
        "_id" : "mnp_gujarati_v1",
        "count" : 973
    },
    
    /* 90 */
    {
        "_id" : "not_my_number_1",
        "count" : 970
    },
    
    /* 91 */
    {
        "_id" : "email_bounce_3",
        "count" : 930
    },
    
    /* 92 */
    {
        "_id" : "intro_gujrati_v1",
        "count" : 926
    },
    
    /* 93 */
    {
        "_id" : "ibcc_dccc_marathi_v2",
        "count" : 894
    },
    
    /* 94 */
    {
        "_id" : "presus_wa_ml",
        "count" : 859
    },
    
    /* 95 */
    {
        "_id" : "prebarring_wa1_ta",
        "count" : 859
    },
    
    /* 96 */
    {
        "_id" : "qr_predue_ben_30_plus",
        "count" : 852
    },
    
    /* 97 */
    {
        "_id" : "chat_verification_alternate_final",
        "count" : 852
    },
    
    /* 98 */
    {
        "_id" : "intro_tamil_v1",
        "count" : 850
    },
    
    /* 99 */
    {
        "_id" : "frequent_traveller",
        "count" : 832
    },
    
    /* 100 */
    {
        "_id" : "into_ivr_api_mcq_survey_tamil_v1",
        "count" : 781
    },
    
    /* 101 */
    {
        "_id" : "qr_predue_mal_30_plus",
        "count" : 748
    },
    
    /* 102 */
    {
        "_id" : "qr_paymentt_d28_v2",
        "count" : 684
    },
    
    /* 103 */
    {
        "_id" : "presus_wa_bn",
        "count" : 679
    },
    
    /* 104 */
    {
        "_id" : "p2p_bengali_v1",
        "count" : 667
    },
    
    /* 105 */
    {
        "_id" : "safe_custody_reminder_15",
        "count" : 612
    },
    
    /* 106 */
    {
        "_id" : "sanchar_not_my_number",
        "count" : 611
    },
    
    /* 107 */
    {
        "_id" : "intro_flc_tamil_v1",
        "count" : 608
    },
    
    /* 108 */
    {
        "_id" : "intro_flc_marathi_v1",
        "count" : 604
    },
    
    /* 109 */
    {
        "_id" : "incomplete_chat_user",
        "count" : 601
    },
    
    /* 110 */
    {
        "_id" : "intro_nflc_hindi_v1",
        "count" : 577
    },
    
    /* 111 */
    {
        "_id" : "ibcc_dccc_tamil_v2",
        "count" : 568
    },
    
    /* 112 */
    {
        "_id" : "into_ivr_api_mcq_survey_marathi_v1",
        "count" : 555
    },
    
    /* 113 */
    {
        "_id" : "intro_malayalam_v1",
        "count" : 540
    },
    
    /* 114 */
    {
        "_id" : "into_ivr_api_mcq_survey_malayalam_v1",
        "count" : 503
    },
    
    /* 115 */
    {
        "_id" : "into_ivr_api_mcq_survey_gujarati_v1",
        "count" : 491
    },
    
    /* 116 */
    {
        "_id" : "qr_predue_tam_30_plus",
        "count" : 446
    },
    
    /* 117 */
    {
        "_id" : "qr_predue_marathi_30_plus",
        "count" : 444
    },
    
    /* 118 */
    {
        "_id" : "intro_flc_malayalam_v1",
        "count" : 442
    },
    
    /* 119 */
    {
        "_id" : "p2p_gujarati_v1",
        "count" : 438
    },
    
    /* 120 */
    {
        "_id" : "mnp_marathi_v1",
        "count" : 395
    },
    
    /* 121 */
    {
        "_id" : "ir_proactive_greetings",
        "count" : 386
    },
    
    /* 122 */
    {
        "_id" : "intro_bengali_v1",
        "count" : 346
    },
    
    /* 123 */
    {
        "_id" : "intro_flc_bengali_v1",
        "count" : 327
    },
    
    /* 124 */
    {
        "_id" : "not_required_1",
        "count" : 317
    },
    
    /* 125 */
    {
        "_id" : "qr_predue_kan_v1",
        "count" : 307
    },
    
    /* 126 */
    {
        "_id" : "p2p_marathi_v1",
        "count" : 307
    },
    
    /* 127 */
    {
        "_id" : "ibcc_dccc_malayalam_v2",
        "count" : 298
    },
    
    /* 128 */
    {
        "_id" : "mnp_bengali_v1",
        "count" : 293
    },
    
    /* 129 */
    {
        "_id" : "chat_verification_billing_final",
        "count" : 285
    },
    
    /* 130 */
    {
        "_id" : "safe_custody_activation_resolved",
        "count" : 282
    },
    
    /* 131 */
    {
        "_id" : "safe_custody_activation_submitted",
        "count" : 282
    },
    
    /* 132 */
    {
        "_id" : "into_ivr_api_mcq_survey_telugu_v1",
        "count" : 263
    },
    
    /* 133 */
    {
        "_id" : "intro_kannada_v1",
        "count" : 257
    },
    
    /* 134 */
    {
        "_id" : "intro_marathi_v1",
        "count" : 245
    },
    
    /* 135 */
    {
        "_id" : "intro_flc_punjabi_v1",
        "count" : 234
    },
    
    /* 136 */
    {
        "_id" : "into_ivr_api_mcq_survey_punjabi_v1",
        "count" : 190
    },
    
    /* 137 */
    {
        "_id" : "ibcc_dccc_bengali_v1",
        "count" : 178
    },
    
    /* 138 */
    {
        "_id" : "socio_postpaid_v1",
        "count" : 173
    },
    
    /* 139 */
    {
        "_id" : "qr_priority_2",
        "count" : 172
    },
    
    /* 140 */
    {
        "_id" : "sanchar_not_required",
        "count" : 166
    },
    
    /* 141 */
    {
        "_id" : "intro_nflc_marathi_v1",
        "count" : 153
    },
    
    /* 142 */
    {
        "_id" : "run_mohatsav_wa",
        "count" : 125
    },
    
    /* 143 */
    {
        "_id" : "into_ivr_api_mcq_survey_kannada_v1",
        "count" : 121
    },
    
    /* 144 */
    {
        "_id" : "intro_nflc_tamil_v1",
        "count" : 113
    },
    
    /* 145 */
    {
        "_id" : "intro_flc_telugu_v1",
        "count" : 111
    },
    
    /* 146 */
    {
        "_id" : "intro_telugu_v1",
        "count" : 111
    },
    
    /* 147 */
    {
        "_id" : "ibcc_dccc_telugu_v2",
        "count" : 106
    },
    
    /* 148 */
    {
        "_id" : "ibcc_dccc_punjabi_v1",
        "count" : 102
    },
    
    /* 149 */
    {
        "_id" : "safe_custody_expired",
        "count" : 99
    },
    
    /* 150 */
    {
        "_id" : "intro_flc_kannada_v1",
        "count" : 92
    },
    
    /* 151 */
    {
        "_id" : "intro_nflc_gujarati_v1",
        "count" : 88
    },
    
    /* 152 */
    {
        "_id" : "ibcc_dccc_kannada_v2",
        "count" : 81
    },
    
    /* 153 */
    {
        "_id" : "intro_hinglish_v1",
        "count" : 77
    },
    
    /* 154 */
    {
        "_id" : "intro_minglish_v1",
        "count" : 72
    },
    
    /* 155 */
    {
        "_id" : "intro_nflc_malayalam_v1",
        "count" : 70
    },
    
    /* 156 */
    {
        "_id" : "prebarring_wa1_bn",
        "count" : 61
    },
    
    /* 157 */
    {
        "_id" : "intro_nflc_bengali_v1",
        "count" : 43
    },
    
    /* 158 */
    {
        "_id" : "qr_predue_kan_30_plus",
        "count" : 37
    },
    
    /* 159 */
    {
        "_id" : "intro_nflc_punjabi_v1",
        "count" : 36
    },
    
    /* 160 */
    {
        "_id" : "intro_punjabi_v1",
        "count" : 32
    },
    
    /* 161 */
    {
        "_id" : "intro_nflc_telugu_v1",
        "count" : 23
    },
    
    /* 162 */
    {
        "_id" : "intro_flc_assinglish_v1",
        "count" : 22
    },
    
    /* 163 */
    {
        "_id" : "feedback_google",
        "count" : 14
    },
    
    /* 164 */
    {
        "_id" : "ibcc_dccc_assinglish_v2",
        "count" : 13
    },
    
    /* 165 */
    {
        "_id" : "intro_flc_onglish_v1",
        "count" : 12
    },
    
    /* 166 */
    {
        "_id" : "intro_nflc_kannada_v1",
        "count" : 9
    },
    
    /* 167 */
    {
        "_id" : "intro_onglish_v1",
        "count" : 7
    },
    
    /* 168 */
    {
        "_id" : "safe_custody_extension_closure",
        "count" : 4
    },
    
    /* 169 */
    {
        "_id" : "safe_custody_extension_submitted",
        "count" : 4
    },
    
    /* 170 */
    {
        "_id" : "ibcc_dccc_onglish_v2",
        "count" : 4
    },
    
    /* 171 */
    {
        "_id" : "intro_assinglish_v1",
        "count" : 4
    },
    
    /* 172 */
    {
        "_id" : "qr_vic_bill_notify_alt",
        "count" : 3
    },
    
    /* 173 */
    {
        "_id" : "",
        "count" : 1
    },
    
    /* 174 */
    {
        "_id" : "esim_cancelled_journey",
        "count" : 1
    },
    
    /* 175 */
    {
        "_id" : "intro_nflc_assinglish_v1",
        "count" : 1
    },
    /* 1 */
    {
        "_id" : "qr_vic_suspended2",
        "count" : 1009502
    },
    
    /* 2 */
    {
        "_id" : "qr_vic_bill_due_push",
        "count" : 775419
    },
    
    /* 3 */
    {
        "_id" : "qr_payment_reminder_new_alt",
        "count" : 578195
    },
    
    /* 4 */
    {
        "_id" : "qr_vic_bill_notify_5",
        "count" : 242189
    },
    
    /* 5 */
    {
        "_id" : "upi_autopay_template",
        "count" : 214743
    },
    
    /* 6 */
    {
        "_id" : "vic_mnp_hindi_eng2",
        "count" : 172751
    },
    
    /* 7 */
    {
        "_id" : "upi_autopay1",
        "count" : 154819
    },
    
    /* 8 */
    {
        "_id" : "chat_verify_final",
        "count" : 118010
    },
    
    /* 9 */
    {
        "_id" : "vi_9dec_invoice",
        "count" : 99977
    },
    
    /* 10 */
    {
        "_id" : "prepaid",
        "count" : 99973
    },
    
    /* 11 */
    {
        "_id" : "postpaid",
        "count" : 99963
    },
    
    /* 12 */
    {
        "_id" : "rad_bill",
        "count" : 99955
    },
    
    /* 13 */
    {
        "_id" : "telco",
        "count" : 79247
    },
    
    /* 14 */
    {
        "_id" : "qr_due_date_english_v2",
        "count" : 79003
    },
    
    /* 15 */
    {
        "_id" : "post_cycle_change_eng",
        "count" : 70302
    },
    
    /* 16 */
    {
        "_id" : "qr_predue_hindi_v1",
        "count" : 66778
    },
    
    /* 17 */
    {
        "_id" : "vini_callconnected_morethan15_final",
        "count" : 66311
    },
    
    /* 18 */
    {
        "_id" : "pre_cycle_change_eng",
        "count" : 66231
    },
    
    /* 19 */
    {
        "_id" : "pre_due_connect",
        "count" : 59589
    },
    
    /* 20 */
    {
        "_id" : "update_email_app",
        "count" : 49987
    },
    
    /* 21 */
    {
        "_id" : "post_barring_english",
        "count" : 46508
    },
    
    /* 22 */
    {
        "_id" : "qr_predue_guj_v1",
        "count" : 43104
    },
    
    /* 23 */
    {
        "_id" : "qr_predue_marathi_v1",
        "count" : 42583
    },
    
    /* 24 */
    {
        "_id" : "mnp_hindi_eng_mar",
        "count" : 41861
    },
    
    /* 25 */
    {
        "_id" : "mnp_hindi_eng_guj",
        "count" : 34403
    },
    
    /* 26 */
    {
        "_id" : "prebarring_wa1_hindi",
        "count" : 34254
    },
    
    /* 27 */
    {
        "_id" : "qr_predue_mal_v1",
        "count" : 33541
    },
    
    /* 28 */
    {
        "_id" : "intro_flc_english_v1",
        "count" : 21551
    },
    
    /* 29 */
    {
        "_id" : "simex",
        "count" : 18692
    },
    
    /* 30 */
    {
        "_id" : "prebarring_wa1",
        "count" : 18204
    },
    
    /* 31 */
    {
        "_id" : "qr_predue_tam_v1",
        "count" : 17588
    },
    
    /* 32 */
    {
        "_id" : "qr_paymentt_d14",
        "count" : 16649
    },
    
    /* 33 */
    {
        "_id" : "ir_usa_utility",
        "count" : 15411
    },
    
    /* 34 */
    {
        "_id" : "ir_proactive_utility",
        "count" : 15271
    },
    
    /* 35 */
    {
        "_id" : "mnp_hindi_eng_tam",
        "count" : 14682
    },
    
    /* 36 */
    {
        "_id" : "upi_autopay_v100",
        "count" : 14292
    },
    
    /* 37 */
    {
        "_id" : "prebarring_wa1_gu",
        "count" : 13921
    },
    
    /* 38 */
    {
        "_id" : "qr_paymentt_d18",
        "count" : 13835
    },
    
    /* 39 */
    {
        "_id" : "vic_deactive2",
        "count" : 13224
    },
    
    /* 40 */
    {
        "_id" : "qr_priority_1",
        "count" : 12154
    },
    
    /* 41 */
    {
        "_id" : "mnp_hindi_eng_mang",
        "count" : 12114
    },
    
    /* 42 */
    {
        "_id" : "qr_priority_2",
        "count" : 12096
    },
    
    /* 43 */
    {
        "_id" : "mnp_hindi_eng_punj",
        "count" : 11963
    },
    
    /* 44 */
    {
        "_id" : "ir_troubleshoot",
        "count" : 11561
    },
    
    /* 45 */
    {
        "_id" : "ir_usa_email",
        "count" : 11417
    },
    
    /* 46 */
    {
        "_id" : "prebarring_wa1_ta",
        "count" : 10797
    },
    
    /* 47 */
    {
        "_id" : "mnp_hindi_eng_tel",
        "count" : 10668
    },
    
    /* 48 */
    {
        "_id" : "presus_wa_hindi",
        "count" : 10416
    },
    
    /* 49 */
    {
        "_id" : "esim_trigger",
        "count" : 10052
    },
    
    /* 50 */
    {
        "_id" : "qr_paymentt_d24_v2",
        "count" : 9952
    },
    
    /* 51 */
    {
        "_id" : "qr_predue_kan_v1",
        "count" : 9446
    },
    
    /* 52 */
    {
        "_id" : "into_ivr_api_mcq_survey_hindi_v1",
        "count" : 9362
    },
    
    /* 53 */
    {
        "_id" : "prebarring_wa1_ml",
        "count" : 8714
    },
    
    /* 54 */
    {
        "_id" : "qr_payment_reminder_new",
        "count" : 8289
    },
    
    /* 55 */
    {
        "_id" : "high_valued_numbers_v5",
        "count" : 7579
    },
    
    /* 56 */
    {
        "_id" : "ibcc_dccc_english_v1",
        "count" : 7246
    },
    
    /* 57 */
    {
        "_id" : "intro_english_v1",
        "count" : 6913
    },
    
    /* 58 */
    {
        "_id" : "chat_verification_family_last",
        "count" : 6695
    },
    
    /* 59 */
    {
        "_id" : "mnp_hindi_eng_kan",
        "count" : 6189
    },
    
    /* 60 */
    {
        "_id" : "qr_due_date_alert",
        "count" : 5451
    },
    
    /* 61 */
    {
        "_id" : "mnp_hindi_eng_beng",
        "count" : 5314
    },
    
    /* 62 */
    {
        "_id" : "family_delinking_ibcc_and_others",
        "count" : 5012
    },
    
    /* 63 */
    {
        "_id" : "intro_nflc_english_v1",
        "count" : 4986
    },
    
    /* 64 */
    {
        "_id" : "qr_predue_ben_v1",
        "count" : 4848
    },
    
    /* 65 */
    {
        "_id" : "mnp_hindi_v1",
        "count" : 4446
    },
    
    /* 66 */
    {
        "_id" : "auto_debit_1",
        "count" : 4432
    },
    
    /* 67 */
    {
        "_id" : "presus_wa_gu",
        "count" : 4387
    },
    
    /* 68 */
    {
        "_id" : "prebarring_wa1_mr",
        "count" : 4339
    },
    
    /* 69 */
    {
        "_id" : "vic_refund_conversion5",
        "count" : 3984
    },
    
    /* 70 */
    {
        "_id" : "intro_flc_hindi_v1",
        "count" : 3981
    },
    
    /* 71 */
    {
        "_id" : "qr_predue_hindi_30_plus_v1",
        "count" : 3940
    },
    
    /* 72 */
    {
        "_id" : "due_date_alert_english_30",
        "count" : 3595
    },
    
    /* 73 */
    {
        "_id" : "family_delinking_vi_app",
        "count" : 3491
    },
    
    /* 74 */
    {
        "_id" : "presus_wa",
        "count" : 3324
    },
    
    /* 75 */
    {
        "_id" : "esim_faulty",
        "count" : 3161
    },
    
    /* 76 */
    {
        "_id" : "vic_due_refund7",
        "count" : 3099
    },
    
    /* 77 */
    {
        "_id" : "family_delinking_retail_obcc",
        "count" : 2861
    },
    
    /* 78 */
    {
        "_id" : "ibcc_dccc_hindi_v1",
        "count" : 2853
    },
    
    /* 79 */
    {
        "_id" : "email_bounce_1",
        "count" : 2784
    },
    
    /* 80 */
    {
        "_id" : "update_email",
        "count" : 2337
    },
    
    /* 81 */
    {
        "_id" : "presus_wa_ta",
        "count" : 2291
    },
    
    /* 82 */
    {
        "_id" : "ir_usa_utitlity",
        "count" : 2083
    },
    
    /* 83 */
    {
        "_id" : "intro_hindi_v1",
        "count" : 1997
    },
    
    /* 84 */
    {
        "_id" : "p2p_hindi_v1",
        "count" : 1983
    },
    
    /* 85 */
    {
        "_id" : "qr_predue_guj_30_plus_v1",
        "count" : 1968
    },
    
    /* 86 */
    {
        "_id" : "esim_trigger_1",
        "count" : 1958
    },
    
    /* 87 */
    {
        "_id" : "presus_wa_mr",
        "count" : 1852
    },
    
    /* 88 */
    {
        "_id" : "prebarring_wa1_kn",
        "count" : 1763
    },
    
    /* 89 */
    {
        "_id" : "qr_predue_marathi_30_plus",
        "count" : 1753
    },
    
    /* 90 */
    {
        "_id" : "prebarring_wa1_bn",
        "count" : 1720
    },
    
    /* 91 */
    {
        "_id" : "vic_bill_due_push",
        "count" : 1708
    },
    
    /* 92 */
    {
        "_id" : "qr_predue_mal_30_plus",
        "count" : 1657
    },
    
    /* 93 */
    {
        "_id" : "presus_wa_bn",
        "count" : 1538
    },
    
    /* 94 */
    {
        "_id" : "qr_paymentt_d28_v2",
        "count" : 1441
    },
    
    /* 95 */
    {
        "_id" : "into_ivr_api_mcq_survey_english_v1",
        "count" : 1364
    },
    
    /* 96 */
    {
        "_id" : "into_ivr_api_mcq_survey_bengali_v1",
        "count" : 1294
    },
    
    /* 97 */
    {
        "_id" : "incomplete_chat",
        "count" : 1255
    },
    
    /* 98 */
    {
        "_id" : "ibcc_dccc_gujarati_v1",
        "count" : 1242
    },
    
    /* 99 */
    {
        "_id" : "intro_flc_gujrati_v1",
        "count" : 1169
    },
    
    /* 100 */
    {
        "_id" : "chat_verification_plan_final",
        "count" : 1149
    },
    
    /* 101 */
    {
        "_id" : "mnp_gujarati_v1",
        "count" : 1110
    },
    
    /* 102 */
    {
        "_id" : "intro_gujrati_v1",
        "count" : 1042
    },
    
    /* 103 */
    {
        "_id" : "mnp_hindi_eng_oriya",
        "count" : 1003
    },
    
    /* 104 */
    {
        "_id" : "ibcc_dccc_marathi_v2",
        "count" : 989
    },
    
    /* 105 */
    {
        "_id" : "email_bounce_3",
        "count" : 912
    },
    
    /* 106 */
    {
        "_id" : "intro_tamil_v1",
        "count" : 890
    },
    
    /* 107 */
    {
        "_id" : "frequent_traveller",
        "count" : 887
    },
    
    /* 108 */
    {
        "_id" : "not_my_number_1",
        "count" : 842
    },
    
    /* 109 */
    {
        "_id" : "not_my_no",
        "count" : 842
    },
    
    /* 110 */
    {
        "_id" : "intro_flc_tamil_v1",
        "count" : 769
    },
    
    /* 111 */
    {
        "_id" : "safe_custody_reminder_15",
        "count" : 757
    },
    
    /* 112 */
    {
        "_id" : "incomplete_chat_user",
        "count" : 712
    },
    
    /* 113 */
    {
        "_id" : "intro_flc_marathi_v1",
        "count" : 691
    },
    
    /* 114 */
    {
        "_id" : "mnp_marathi_v1",
        "count" : 688
    },
    
    /* 115 */
    {
        "_id" : "p2p_bengali_v1",
        "count" : 681
    },
    
    /* 116 */
    {
        "_id" : "p2p_marathi_v1",
        "count" : 676
    },
    
    /* 117 */
    {
        "_id" : "into_ivr_api_mcq_survey_tamil_v1",
        "count" : 668
    },
    
    /* 118 */
    {
        "_id" : "chat_verification_alternate_final",
        "count" : 658
    },
    
    /* 119 */
    {
        "_id" : "sanchar_not_my_number",
        "count" : 636
    },
    
    /* 120 */
    {
        "_id" : "intro_nflc_hindi_v1",
        "count" : 574
    },
    
    /* 121 */
    {
        "_id" : "intro_flc_malayalam_v1",
        "count" : 568
    },
    
    /* 122 */
    {
        "_id" : "p2p_gujarati_v1",
        "count" : 539
    },
    
    /* 123 */
    {
        "_id" : "into_ivr_api_mcq_survey_marathi_v1",
        "count" : 536
    },
    
    /* 124 */
    {
        "_id" : "intro_malayalam_v1",
        "count" : 532
    },
    
    /* 125 */
    {
        "_id" : "ibcc_dccc_tamil_v2",
        "count" : 517
    },
    
    /* 126 */
    {
        "_id" : "into_ivr_api_mcq_survey_gujarati_v1",
        "count" : 515
    },
    
    /* 127 */
    {
        "_id" : "qr_predue_tam_30_plus",
        "count" : 480
    },
    
    /* 128 */
    {
        "_id" : "into_ivr_api_mcq_survey_malayalam_v1",
        "count" : 478
    },
    
    /* 129 */
    {
        "_id" : "intro_flc_bengali_v1",
        "count" : 446
    },
    
    /* 130 */
    {
        "_id" : "intro_bengali_v1",
        "count" : 374
    },
    
    /* 131 */
    {
        "_id" : "ir_proactive_greetings",
        "count" : 369
    },
    
    /* 132 */
    {
        "_id" : "ibcc_dccc_malayalam_v2",
        "count" : 330
    },
    
    /* 133 */
    {
        "_id" : "safe_custody_activation_submitted",
        "count" : 326
    },
    
    /* 134 */
    {
        "_id" : "safe_custody_activation_resolved",
        "count" : 324
    },
    
    /* 135 */
    {
        "_id" : "mnp_bengali_v1",
        "count" : 314
    },
    
    /* 136 */
    {
        "_id" : "not_required_1",
        "count" : 309
    },
    
    /* 137 */
    {
        "_id" : "into_ivr_api_mcq_survey_telugu_v1",
        "count" : 304
    },
    
    /* 138 */
    {
        "_id" : "intro_kannada_v1",
        "count" : 289
    },
    
    /* 139 */
    {
        "_id" : "intro_marathi_v1",
        "count" : 270
    },
    
    /* 140 */
    {
        "_id" : "intro_flc_punjabi_v1",
        "count" : 255
    },
    
    /* 141 */
    {
        "_id" : "qr_predue_kan_30_plus",
        "count" : 249
    },
    
    /* 142 */
    {
        "_id" : "chat_verification_billing_final",
        "count" : 228
    },
    
    /* 143 */
    {
        "_id" : "run_mohatsavwinner_reminder",
        "count" : 201
    },
    
    /* 144 */
    {
        "_id" : "ibcc_dccc_bengali_v1",
        "count" : 194
    },
    
    /* 145 */
    {
        "_id" : "sanchar_not_required",
        "count" : 185
    },
    
    /* 146 */
    {
        "_id" : "intro_flc_telugu_v1",
        "count" : 151
    },
    
    /* 147 */
    {
        "_id" : "safe_custody_expired",
        "count" : 148
    },
    
    /* 148 */
    {
        "_id" : "socio_postpaid_v1",
        "count" : 147
    },
    
    /* 149 */
    {
        "_id" : "intro_telugu_v1",
        "count" : 142
    },
    
    /* 150 */
    {
        "_id" : "qr_predue_ben_30_plus",
        "count" : 137
    },
    
    /* 151 */
    {
        "_id" : "ibcc_dccc_telugu_v2",
        "count" : 135
    },
    
    /* 152 */
    {
        "_id" : "intro_nflc_marathi_v1",
        "count" : 135
    },
    
    /* 153 */
    {
        "_id" : "into_ivr_api_mcq_survey_punjabi_v1",
        "count" : 132
    },
    
    /* 154 */
    {
        "_id" : "intro_hinglish_v1",
        "count" : 120
    },
    
    /* 155 */
    {
        "_id" : "intro_flc_kannada_v1",
        "count" : 119
    },
    
    /* 156 */
    {
        "_id" : "into_ivr_api_mcq_survey_kannada_v1",
        "count" : 116
    },
    
    /* 157 */
    {
        "_id" : "intro_nflc_tamil_v1",
        "count" : 114
    },
    
    /* 158 */
    {
        "_id" : "ibcc_dccc_kannada_v2",
        "count" : 102
    },
    
    /* 159 */
    {
        "_id" : "intro_nflc_gujarati_v1",
        "count" : 97
    },
    
    /* 160 */
    {
        "_id" : "ibcc_dccc_punjabi_v1",
        "count" : 82
    },
    
    /* 161 */
    {
        "_id" : "intro_nflc_malayalam_v1",
        "count" : 80
    },
    
    /* 162 */
    {
        "_id" : "intro_minglish_v1",
        "count" : 71
    },
    
    /* 163 */
    {
        "_id" : "presus_wa_ml",
        "count" : 62
    },
    
    /* 164 */
    {
        "_id" : "intro_punjabi_v1",
        "count" : 58
    },
    
    /* 165 */
    {
        "_id" : "intro_nflc_bengali_v1",
        "count" : 58
    },
    
    /* 166 */
    {
        "_id" : "run_mahotsav_luck",
        "count" : 45
    },
    
    /* 167 */
    {
        "_id" : "intro_flc_assinglish_v1",
        "count" : 35
    },
    
    /* 168 */
    {
        "_id" : "intro_nflc_punjabi_v1",
        "count" : 28
    },
    
    /* 169 */
    {
        "_id" : "presus_wa_kn",
        "count" : 27
    },
    
    /* 170 */
    {
        "_id" : "ibcc_dccc_assinglish_v2",
        "count" : 23
    },
    
    /* 171 */
    {
        "_id" : "intro_nflc_kannada_v1",
        "count" : 18
    },
    
    /* 172 */
    {
        "_id" : "intro_nflc_telugu_v1",
        "count" : 17
    },
    
    /* 173 */
    {
        "_id" : "run_bangalore",
        "count" : 13
    },
    
    /* 174 */
    {
        "_id" : "intro_flc_onglish_v1",
        "count" : 11
    },
    
    /* 175 */
    {
        "_id" : "intro_onglish_v1",
        "count" : 9
    },
    
    /* 176 */
    {
        "_id" : "bill_communication",
        "count" : 8
    },
    
    /* 177 */
    {
        "_id" : "safe_custody_extension_closure",
        "count" : 6
    },
    
    /* 178 */
    {
        "_id" : "safe_custody_extension_submitted",
        "count" : 6
    },
    
    /* 179 */
    {
        "_id" : "intro_assinglish_v1",
        "count" : 5
    },
    
    /* 180 */
    {
        "_id" : "feedback_google",
        "count" : 4
    },
    
    /* 181 */
    {
        "_id" : "ibcc_dccc_onglish_v2",
        "count" : 4
    },
    
    /* 182 */
    {
        "_id" : "esim_cancelled_journey",
        "count" : 2
    },
    
    /* 183 */
    {
        "_id" : "intro_nflc_assinglish_v1",
        "count" : 2
    },
    
    /* 184 */
    {
        "_id" : "intro_nflc_onglish_v1",
        "count" : 1
    },
    
    /* 185 */
    {
        "_id" : "run_mohatsav_reminder",
        "count" : 1
    },
    
    /* 186 */
    {
        "_id" : "bill_commnication",
        "count" : 1
    },
    
    /* 187 */
    {
        "_id" : "intro_flc_pinglish_v1",
        "count" : 1
    },
    
    /* 188 */
    {
        "_id" : "bill_due",
        "count" : 1
    },
    
    /* 189 */
    {
        "_id" : null,
        "count" : 1
    },
    /* 1 */
{
	"_id" : "upi_autopay1",
	"count" : 227939
},

/* 2 */
{
	"_id" : "qr_vic_suspended2",
	"count" : 181231
},

/* 3 */
{
	"_id" : "qr_payment_reminder_new_alt",
	"count" : 114357
},

/* 4 */
{
	"_id" : "qr_vic_bill_due_push",
	"count" : 58351
},

/* 5 */
{
	"_id" : "qr_vic_bill_notify_5",
	"count" : 58324
},

/* 6 */
{
	"_id" : "chat_verify_final",
	"count" : 52388
},

/* 7 */
{
	"_id" : "qr_predue_hindi_v1",
	"count" : 50181
},

/* 8 */
{
	"_id" : "vic_mnp_hindi_eng2",
	"count" : 37489
},

/* 9 */
{
	"_id" : "vini_callconnected_morethan15_final",
	"count" : 33557
},

/* 10 */
{
	"_id" : "upi_autopay_template",
	"count" : 27019
},

/* 11 */
{
	"_id" : "qr_due_date_alert",
	"count" : 23737
},

/* 12 */
{
	"_id" : "vic_deactive2",
	"count" : 11378
},

/* 13 */
{
	"_id" : "mnp_hindi_eng_mar",
	"count" : 8955
},

/* 14 */
{
	"_id" : "pre_due_connect",
	"count" : 8842
},

/* 15 */
{
	"_id" : "mnp_hindi_eng_guj",
	"count" : 6829
},

/* 16 */
{
	"_id" : "ir_usa_utility",
	"count" : 6046
},

/* 17 */
{
	"_id" : "intro_flc_english_v1",
	"count" : 5944
},

/* 18 */
{
	"_id" : "ir_proactive_utility",
	"count" : 5893
},

/* 19 */
{
	"_id" : "qr_paymentt_d24_v2",
	"count" : 5405
},

/* 20 */
{
	"_id" : "ir_troubleshoot",
	"count" : 4391
},

/* 21 */
{
	"_id" : "ir_usa_email",
	"count" : 4371
},

/* 22 */
{
	"_id" : "qr_priority_1",
	"count" : 4263
},

/* 23 */
{
	"_id" : "esim_trigger",
	"count" : 3910
},

/* 24 */
{
	"_id" : "into_ivr_api_mcq_survey_hindi_v1",
	"count" : 3470
},

/* 25 */
{
	"_id" : "chat_verification_family_last",
	"count" : 2977
},

/* 26 */
{
	"_id" : "mnp_hindi_eng_tam",
	"count" : 2852
},

/* 27 */
{
	"_id" : "mnp_hindi_eng_punj",
	"count" : 2702
},

/* 28 */
{
	"_id" : "ibcc_dccc_english_v1",
	"count" : 2579
},

/* 29 */
{
	"_id" : "qr_paymentt_d18",
	"count" : 2056
},

/* 30 */
{
	"_id" : "mnp_hindi_eng_tel",
	"count" : 1945
},

/* 31 */
{
	"_id" : "intro_nflc_english_v1",
	"count" : 1930
},

/* 32 */
{
	"_id" : "post_barring_english",
	"count" : 1830
},

/* 33 */
{
	"_id" : "qr_predue_hindi_30_plus_v1",
	"count" : 1742
},

/* 34 */
{
	"_id" : "intro_english_v1",
	"count" : 1385
},

/* 35 */
{
	"_id" : "mnp_hindi_eng_mang",
	"count" : 1291
},

/* 36 */
{
	"_id" : "mnp_hindi_eng_kan",
	"count" : 1247
},

/* 37 */
{
	"_id" : "mnp_hindi_eng_beng",
	"count" : 1109
},

/* 38 */
{
	"_id" : "intro_flc_hindi_v1",
	"count" : 1089
},

/* 39 */
{
	"_id" : "family_delinking_vi_app",
	"count" : 1020
},

/* 40 */
{
	"_id" : "ibcc_dccc_hindi_v1",
	"count" : 1008
},

/* 41 */
{
	"_id" : "qr_paymentt_d14",
	"count" : 989
},

/* 42 */
{
	"_id" : "family_delinking_ibcc_and_others",
	"count" : 901
},

/* 43 */
{
	"_id" : "esim_trigger_1",
	"count" : 819
},

/* 44 */
{
	"_id" : "family_delinking_retail_obcc",
	"count" : 723
},

/* 45 */
{
	"_id" : "qr_priority_2",
	"count" : 719
},

/* 46 */
{
	"_id" : "ir_usa_utitlity",
	"count" : 646
},

/* 47 */
{
	"_id" : "chat_verification_plan_final",
	"count" : 557
},

/* 48 */
{
	"_id" : "ibcc_dccc_gujarati_v1",
	"count" : 529
},

/* 49 */
{
	"_id" : "into_ivr_api_mcq_survey_english_v1",
	"count" : 466
},

/* 50 */
{
	"_id" : "esim_nudge",
	"count" : 446
},

/* 51 */
{
	"_id" : "incomplete_chat",
	"count" : 389
},

/* 52 */
{
	"_id" : "intro_hindi_v1",
	"count" : 373
},

/* 53 */
{
	"_id" : "into_ivr_api_mcq_survey_bengali_v1",
	"count" : 368
},

/* 54 */
{
	"_id" : "chat_verification_alternate_final",
	"count" : 360
},

/* 55 */
{
	"_id" : "ibcc_dccc_marathi_v2",
	"count" : 341
},

/* 56 */
{
	"_id" : "prebarring_wa1_hindi",
	"count" : 339
},

/* 57 */
{
	"_id" : "safe_custody_reminder_15",
	"count" : 336
},

/* 58 */
{
	"_id" : "presus_wa",
	"count" : 307
},

/* 59 */
{
	"_id" : "intro_flc_gujrati_v1",
	"count" : 297
},

/* 60 */
{
	"_id" : "into_ivr_api_mcq_survey_tamil_v1",
	"count" : 255
},

/* 61 */
{
	"_id" : "intro_flc_tamil_v1",
	"count" : 242
},

/* 62 */
{
	"_id" : "mnp_hindi_eng_oriya",
	"count" : 232
},

/* 63 */
{
	"_id" : "into_ivr_api_mcq_survey_marathi_v1",
	"count" : 218
},

/* 64 */
{
	"_id" : "sanchar_not_my_number",
	"count" : 212
},

/* 65 */
{
	"_id" : "incomplete_chat_user",
	"count" : 210
},

/* 66 */
{
	"_id" : "intro_gujrati_v1",
	"count" : 210
},

/* 67 */
{
	"_id" : "ibcc_dccc_tamil_v2",
	"count" : 196
},

/* 68 */
{
	"_id" : "intro_nflc_hindi_v1",
	"count" : 195
},

/* 69 */
{
	"_id" : "email_bounce_1",
	"count" : 178
},

/* 70 */
{
	"_id" : "email_bounce_3",
	"count" : 174
},

/* 71 */
{
	"_id" : "intro_flc_marathi_v1",
	"count" : 165
},

/* 72 */
{
	"_id" : "ir_proactive_greetings",
	"count" : 161
},

/* 73 */
{
	"_id" : "into_ivr_api_mcq_survey_gujarati_v1",
	"count" : 159
},

/* 74 */
{
	"_id" : "intro_tamil_v1",
	"count" : 137
},

/* 75 */
{
	"_id" : "into_ivr_api_mcq_survey_malayalam_v1",
	"count" : 134
},

/* 76 */
{
	"_id" : "chat_verification_billing_final",
	"count" : 128
},

/* 77 */
{
	"_id" : "into_ivr_api_mcq_survey_telugu_v1",
	"count" : 114
},

/* 78 */
{
	"_id" : "intro_flc_bengali_v1",
	"count" : 110
},

/* 79 */
{
	"_id" : "ibcc_dccc_malayalam_v2",
	"count" : 104
},

/* 80 */
{
	"_id" : "safe_custody_expired",
	"count" : 95
},

/* 81 */
{
	"_id" : "intro_malayalam_v1",
	"count" : 85
},

/* 82 */
{
	"_id" : "intro_flc_malayalam_v1",
	"count" : 81
},

/* 83 */
{
	"_id" : "intro_nflc_marathi_v1",
	"count" : 64
},

/* 84 */
{
	"_id" : "intro_marathi_v1",
	"count" : 63
},

/* 85 */
{
	"_id" : "qr_paymentt_d28_v2",
	"count" : 59
},

/* 86 */
{
	"_id" : "socio_postpaid_v1",
	"count" : 56
},

/* 87 */
{
	"_id" : "intro_nflc_tamil_v1",
	"count" : 53
},

/* 88 */
{
	"_id" : "intro_kannada_v1",
	"count" : 53
},

/* 89 */
{
	"_id" : "ibcc_dccc_bengali_v1",
	"count" : 53
},

/* 90 */
{
	"_id" : "intro_bengali_v1",
	"count" : 52
},

/* 91 */
{
	"_id" : "into_ivr_api_mcq_survey_punjabi_v1",
	"count" : 50
},

/* 92 */
{
	"_id" : "intro_flc_punjabi_v1",
	"count" : 47
},

/* 93 */
{
	"_id" : "into_ivr_api_mcq_survey_kannada_v1",
	"count" : 42
},

/* 94 */
{
	"_id" : "sanchar_not_required",
	"count" : 41
},

/* 95 */
{
	"_id" : "ibcc_dccc_telugu_v2",
	"count" : 38
},

/* 96 */
{
	"_id" : "presus_wa_hindi",
	"count" : 38
},

/* 97 */
{
	"_id" : "ibcc_dccc_punjabi_v1",
	"count" : 32
},

/* 98 */
{
	"_id" : "ibcc_dccc_kannada_v2",
	"count" : 31
},

/* 99 */
{
	"_id" : "intro_flc_telugu_v1",
	"count" : 30
},

/* 100 */
{
	"_id" : "safe_custody_activation_submitted",
	"count" : 27
},

/* 101 */
{
	"_id" : "safe_custody_activation_resolved",
	"count" : 27
},

/* 102 */
{
	"_id" : "intro_nflc_gujarati_v1",
	"count" : 24
},

/* 103 */
{
	"_id" : "intro_telugu_v1",
	"count" : 23
},

/* 104 */
{
	"_id" : "intro_hinglish_v1",
	"count" : 19
},

/* 105 */
{
	"_id" : "intro_flc_kannada_v1",
	"count" : 19
},

/* 106 */
{
	"_id" : "intro_nflc_malayalam_v1",
	"count" : 18
},

/* 107 */
{
	"_id" : "intro_minglish_v1",
	"count" : 18
},

/* 108 */
{
	"_id" : "intro_flc_assinglish_v1",
	"count" : 8
},

/* 109 */
{
	"_id" : "intro_nflc_bengali_v1",
	"count" : 8
},

/* 110 */
{
	"_id" : "intro_nflc_punjabi_v1",
	"count" : 8
},

/* 111 */
{
	"_id" : "intro_nflc_telugu_v1",
	"count" : 7
},

/* 112 */
{
	"_id" : "intro_nflc_kannada_v1",
	"count" : 6
},

/* 113 */
{
	"_id" : "esim_cancelled_journey",
	"count" : 4
},

/* 114 */
{
	"_id" : "ibcc_dccc_assinglish_v2",
	"count" : 4
},

/* 115 */
{
	"_id" : "bill_communication",
	"count" : 3
},

/* 116 */
{
	"_id" : "safe_custody_extension_closure",
	"count" : 2
},

/* 117 */
{
	"_id" : "safe_custody_extension_submitted",
	"count" : 2
},

/* 118 */
{
	"_id" : "intro_punjabi_v1",
	"count" : 1
},

/* 119 */
{
	"_id" : "intro_flc_onglish_v1",
	"count" : 1
},

/* 120 */
{
	"_id" : "intro_nflc_onglish_v1",
	"count" : 1
},

/* 121 */
{
	"_id" : "ibcc_dccc_onglish_v2",
	"count" : 1
}

    // Add all your data here
];

// Step 1: Group by _id and sum counts
const grouped = data.reduce((acc, curr) => {
    if (!acc[curr._id]) {
        acc[curr._id] = { _id: curr._id, count: 0 };
    }
    acc[curr._id].count += curr.count;
    return acc;
}, {});

const aggregatedData = Object.values(grouped);

// Step 2: Export to Excel using ExcelJS
const workbook = new ExcelJS.Workbook();
const worksheet = workbook.addWorksheet('Aggregated Data');

// Add headers
worksheet.columns = [
    { header: '_id', key: '_id', width: 30 },
    { header: 'count', key: 'count', width: 15 }
];

// Add rows
worksheet.addRows(aggregatedData);

// Write to file
const outputFilePath = join(__dirname, 'output.xlsx');
workbook.xlsx.writeFile(outputFilePath)
    .then(() => {
        console.log(`Excel file created successfully: ${outputFilePath}`);
    })
    .catch(err => {
        console.error('Error writing Excel file:', err);
    });