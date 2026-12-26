# E-commerce Bulk Content Generator

A Python tool that creates product photo posts and reels in bulk from a product database, saving the time of designing each one by hand.

## Features
- Reads product data from Excel or CSV files
- Downloads product images from Google Drive
- Generates photo posts in bulk
- Creates short video reels with the `--reel` option

## Tech Stack
- Python
- Pillow (image design)
- openpyxl (Excel)
- gdown (Google Drive download)
- imageio-ffmpeg (video)

## Run
```
pip install -r requirements.txt
python kickbazar_content.py --reel
```
