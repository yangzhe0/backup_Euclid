#!/usr/bin/env python3
"""Create scientific quicklooks from the locally downloaded Euclid samples."""

from __future__ import annotations

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from astropy.io import fits
from astropy.visualization import AsinhStretch, ImageNormalize, PercentileInterval


ROOT = Path(__file__).resolve().parent.parent.parent
Q1 = ROOT / "data" / "09_样例数据" / "Q1_representative"
Q2 = ROOT / "data" / "09_样例数据" / "Q2_EGBS_extractor_and_cutouts"
OUT = ROOT / "support" / "研究分析" / "图表"


def first_fits(group: str) -> Path:
    return next((Q1 / group).glob("*.fits"))


def image_from_hdu(path: Path, hdu_name=0, step=1) -> np.ndarray:
    with fits.open(path, memmap=True) as hdul:
        data = np.asarray(hdul[hdu_name].data[::step, ::step], dtype=np.float32)
    return data


def show_asinh(ax, data, title: str, mask_zero=False, cmap="gray"):
    finite = np.isfinite(data)
    if mask_zero:
        finite &= data != 0
    values = data[finite]
    if values.size:
        lo, hi = np.percentile(values, [0.5, 99.5])
        norm = ImageNormalize(vmin=lo, vmax=hi, stretch=AsinhStretch(0.03), clip=True)
    else:
        norm = None
    shown = np.where(finite, data, np.nan)
    ax.imshow(shown, origin="lower", cmap=cmap, norm=norm, aspect="auto")
    ax.set_title(title, fontsize=10)
    ax.set_xticks([])
    ax.set_yticks([])


def make_montage() -> None:
    vis = image_from_hdu(first_fits("MER_VIS_science_mosaic"), 0, step=12)
    occupied = np.argwhere(np.isfinite(vis) & (vis != 0))
    if occupied.size:
        y0, x0 = occupied.min(axis=0)
        y1, x1 = occupied.max(axis=0) + 1
        padding = 12
        vis = vis[max(0, y0 - padding):min(vis.shape[0], y1 + padding),
                  max(0, x0 - padding):min(vis.shape[1], x1 + padding)]
    nir = image_from_hdu(first_fits("NIR_calibrated_H_image"), "DET31.SCI", step=2)
    sir = image_from_hdu(first_fits("SIR_calibrated_2D_spectrum"), "DET31.SCI", step=2)
    psf = image_from_hdu(first_fits("VIS_PSF_model"), "1-1.E")

    q2_sci_path = next((Q2 / "EuclidExtractor" / "cutouts").rglob("*_sci.fits"))
    q2_bkg_path = q2_sci_path.with_name(q2_sci_path.name.replace("_sci.fits", "_bkg.fits"))
    q2_sci = image_from_hdu(q2_sci_path, 0)
    q2_bkg = image_from_hdu(q2_bkg_path, 0)

    fig, axes = plt.subplots(2, 3, figsize=(15, 9), constrained_layout=True)
    show_asinh(axes[0, 0], vis, "Q1 VIS science mosaic (full tile, 12× sampled)", mask_zero=True)
    show_asinh(axes[0, 1], nir, "Q1 NISP H calibrated image — DET31.SCI")
    show_asinh(axes[0, 2], sir, "Q1 NISP slitless 2-D spectrum — DET31.SCI")
    show_asinh(axes[1, 0], psf, "Q1 VIS PSF model — detector quadrant 1-1.E", cmap="magma")
    show_asinh(axes[1, 1], q2_sci, "Q2 Galactic bulge cutout — SCI")
    show_asinh(axes[1, 2], q2_sci - q2_bkg, "Q2 cutout — SCI minus BKG")
    fig.suptitle("Euclid local data products: image → calibration → spectrum → PSF → cutout", fontsize=15)
    fig.savefig(OUT / "euclid_data_product_montage.png", dpi=180)
    plt.close(fig)


def make_photoz_plot() -> None:
    path = next((Q1 / "catalog_PHZ_PF_OUTPUT_FOR_L3").glob("*PHYSPARAM__*.fits"))
    with fits.open(path, memmap=True) as hdul:
        table = hdul[1].data
        redshift = np.asarray(table["PHZ_PP_MEDIAN_REDSHIFT"], dtype=float)
        mode = np.asarray(table["PHZ_PP_MODE_REDSHIFT"], dtype=float)
    valid = np.isfinite(redshift) & (redshift >= 0) & (redshift <= 8)
    values = redshift[valid]

    fig, ax = plt.subplots(figsize=(10, 5.5), constrained_layout=True)
    bins = np.linspace(0, min(8, np.percentile(values, 99.8)), 80)
    ax.hist(values, bins=bins, color="#3b82f6", alpha=0.85, edgecolor="none")
    ax.axvline(np.median(values), color="#ef4444", linestyle="--", linewidth=1.5,
               label=f"median z = {np.median(values):.2f}")
    ax.set(xlabel="PHZ median photometric redshift", ylabel="Number of catalog objects",
           title=f"Q1 photometric-redshift product ({values.size:,} valid rows)")
    ax.grid(alpha=0.2)
    ax.legend()
    ax.text(
        0.99, 0.96,
        f"mode–median |Δz| median: {np.nanmedian(np.abs(mode[valid] - redshift[valid])):.3f}",
        transform=ax.transAxes, ha="right", va="top", fontsize=9,
    )
    fig.savefig(OUT / "q1_photometric_redshift_distribution.png", dpi=180)
    plt.close(fig)


def make_catalog_map() -> None:
    ras, decs, fluxes = [], [], []
    for path in sorted((Q1 / "catalog_MER_FINAL_CATALOG").glob("*.fits")):
        with fits.open(path, memmap=True) as hdul:
            catalog_hdu = next((
                hdu for hdu in hdul
                if isinstance(hdu, fits.BinTableHDU)
                and "RIGHT_ASCENSION" in (hdu.columns.names or [])
                and any(name.startswith("FLUX_VIS_") for name in (hdu.columns.names or []))
            ), None)
            if catalog_hdu is None:
                continue
            table = catalog_hdu.data
            flux_name = next(
                (name for name in catalog_hdu.columns.names if name == "FLUX_VIS_2FWHM_APER"),
                next(name for name in catalog_hdu.columns.names if name.startswith("FLUX_VIS_")),
            )
            ras.append(np.asarray(table["RIGHT_ASCENSION"], dtype=float))
            decs.append(np.asarray(table["DECLINATION"], dtype=float))
            fluxes.append(np.asarray(table[flux_name], dtype=float))
    ra = np.concatenate(ras)
    dec = np.concatenate(decs)
    flux = np.concatenate(fluxes)
    valid = np.isfinite(ra) & np.isfinite(dec) & np.isfinite(flux) & (flux > 0)
    color = np.log10(flux[valid])

    fig, ax = plt.subplots(figsize=(8, 7), constrained_layout=True)
    scatter = ax.scatter(ra[valid], dec[valid], c=color, s=7, cmap="viridis", alpha=0.75)
    ax.invert_xaxis()
    ax.set_aspect("equal", adjustable="datalim")
    ax.set(xlabel="Right ascension (deg)", ylabel="Declination (deg)",
           title=f"Q1 MER source catalog sample ({valid.sum():,} positive-VIS-flux sources)")
    ax.grid(alpha=0.2)
    colorbar = fig.colorbar(scatter, ax=ax)
    colorbar.set_label("log10 VIS aperture flux")
    fig.savefig(OUT / "q1_mer_catalog_sky_map.png", dpi=180)
    plt.close(fig)


def main() -> None:
    OUT.mkdir(parents=True, exist_ok=True)
    make_montage()
    make_photoz_plot()
    make_catalog_map()
    print(f"Wrote quicklooks to {OUT}")


if __name__ == "__main__":
    main()
