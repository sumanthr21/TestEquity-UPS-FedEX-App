Private DATA repo for the tracking masters. Put the two workbooks in `master/` with these exact names:
  master/UPS_Tracking_Master.xlsx
  master/FedEx_Tracking_Master.xlsx
The Streamlit app commits the updated masters here and archives each day's EOD files under eod/processed/.
The weekly "Squash history" workflow keeps this repo small.
