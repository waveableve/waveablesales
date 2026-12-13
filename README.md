# WaveAble sales ticker

Once an hour this logs into the VE Hub, downloads the Store Manager sales
export, adds it up, and publishes two files:

- `sales.png`  a 64x32 image for the Glance ("WAVEABLE / SALES / $44,655")
- `sales.json` the same numbers as data

Buyer names and emails are read to do the math and then thrown away. Only the
totals are published.

## Set up (about 10 minutes)

1. Make a free GitHub account for the firm and create a new **public**
   repository. Upload every file in this folder, keeping the `.github` folder.
2. In the repository: **Settings > Secrets and variables > Actions > New
   repository secret**. Add three secrets:
   - `VE_USERNAME`  the Hub username or email
   - `VE_PASSWORD`  the Hub password
   - `VE_STORE_ID`  the long code in the Store Manager address, between
     `/storemanager/` and `/salestransactions/`
3. **Settings > Pages > Source: GitHub Actions**.
4. **Actions > Update sales ticker > Run workflow**. A green check means it
   worked. Your image is then at
   `https://<account>.github.io/<repository>/sales.png`.
5. In the GLANCE Setup App: **Apps > Private Apps > +**. Enter that image
   address, width 64, and a refresh interval.

## Options

Add these under **Settings > Secrets and variables > Actions > Variables**:

- `START_DATE` first day to count, as mm/dd/yyyy (default 07/01/2026)
- `METRIC` `total` (what buyers paid, with shipping and tax) or `net_sales`
  (products only, after discounts)

## Try the math without logging in

    pip install openpyxl pillow
    python sales_core.py path/to/downloaded-export.xlsx

## If a run fails

The ticker keeps showing the last good number. Open the failed run under
**Actions** to read the message: it says whether the login was refused or the
portal did not hand over the file.
