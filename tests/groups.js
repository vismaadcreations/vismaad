// Which test files belong to which page. Used by run.js --small. Every test file must be in at least one list (run.js checks).
// Names are the part between "test_" and ".js" without the version.
exports.main='runner timing two_pays bill_simple bill_sync cancel split split_fix payments_page pay_pick paise_quiet exchange sup_return ds_split sync quick_sync reel_dates review gaps audit base_gs changes_gs'; // bills, payments, stock, sync: always run
exports.pages={
  bill:'dup_waits bill_look bill_search bill_hsn online_simple pay_date going_back minus_ship no_voice small white_page pdf_pages exchange',
  sales:'design_rows calm_rows unfinished_first sales_ship find_phones came_from_row going_back icons_calm small ds_button ds_sec',
  home:'home_badges pending_ship design_rows calm_rows unfinished_first icons_calm small came_from_row ds_sec ip_missed',
  tracking:'step_words import_changes ip_missed ip_notice ip_sheet ip_shortcut journey_map unfinished_first calm_rows design_rows came_from_row find_phones',
  payments:'payments_page pay_pick pay_date paise_quiet username utr_zero utr_zero_gs home_badges cpn_min_qr find_phones',
  inventory:'photo_prompt sold_to unsold_photos inv_tabs letters_photos stock_age icons_calm small ds_articles reel_dates sup_return came_from_row catalogue_app',
  dropship:'supplier_link ds_articles ds_button ds_disc ds_filters ds_missing ds_nosup ds_owed ds_payall ds_profit ds_sec ds_ship50 ds_shipping ds_split ds_void_stock ds_void same_style came_from_row',
  suppliers:'design_money supid_purdate sup_return came_from_row same_style design_small',
  purchases:'same_style design_small supid_purdate dates',
  reports:'pl_returns pl_laptop laptop_pages design_money design_small wtb_interest gst_pack v790 xlsx_sri',
  coupons:'cpn_sync cpn_min_qr special design_money links_app',
  outreach:'same_style design_small never_reset year find_phones username',
  messages:'dispatch_msg links_app name_links never_reset year username',
  salesbook:'sb_pages sb_two_phones white_page home_badges',
  print:'slip white_page pdf_pages bill_look home_badges',
  gst:'gst_pack v790 xlsx_sri bill_hsn pdf_pages',
  catalogue:'photo_prompt catalogue catalogue_app catalogue_gs catsuits_gs wtb_interest',
  links:'supplier_link step_words links_pages links_gs links_app name_links journey_map',
  widget:'widget widget_gs',
  backup:'backup_app backup_gs storage speed',
  more:'going_back came_from_row back_iphone same_style storage backup_app',
  look:'laptop_pages icons_calm letters_photos design_small calm_rows same_style back_iphone going_back small speed'
};
