# Hubitat

Custom Hubitat Elevation drivers and related code.

## Layout

```
drivers/
  <driver-name>/
    *.groovy          # driver source
    README.md         # install and setup for that driver
```

Each driver lives in its own folder under `drivers/` with a README for configuration details.

## Drivers

| Driver | Description |
|--------|-------------|
| [graph-mail](drivers/graph-mail/) | Send email through Microsoft Graph (Office 365) from Hubitat |

## Installing a driver

1. Open your Hubitat hub UI.
2. Go to **Drivers Code** → **New Driver**.
3. Paste the contents of the driver’s `.groovy` file and save.
4. Create a virtual device that uses the new driver, then follow that driver’s README for preferences and setup.

## License

Unless a driver folder says otherwise, treat code here as provided as-is for personal use.
