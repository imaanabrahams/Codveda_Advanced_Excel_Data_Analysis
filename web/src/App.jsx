import React, { useEffect, useMemo, useRef, useState } from "react";
import {
  navLinks, kpis, taskNav, projects, datasets,
  galleryFilters, galleryCharts, deliverables,
} from "./data.jsx";

const workbookDownloads = deliverables.filter((item) => item.type.startsWith("Excel"));

function ChartTile({ src, alt, caption, title, topic, onOpen }) {
  return (
    <figure className="chart-tile" data-topic={topic}>
      <img src={src} alt={alt} data-caption={caption} onClick={() => onOpen(src, caption, alt)} />
      {title && <figcaption>{title}</figcaption>}
    </figure>
  );
}

export default function App() {
  const [navOpen, setNavOpen] = useState(false);
  const [activeSection, setActiveSection] = useState("");
  const [filter, setFilter] = useState("all");
  const [lightbox, setLightbox] = useState(null);
  const lightboxRef = useRef(null);

  const visibleGallery = useMemo(
    () => galleryCharts.filter((c) => filter === "all" || c.topic === filter),
    [filter]
  );

  const allCaptioned = useMemo(() => {
    const hero = { src: "charts/linkedin_dashboard.png", alt: "Executive dashboard with KPI cards and charts for churn, sentiment, house prices and iris", caption: "Executive dashboard — headline findings across all four datasets" };
    const projectCharts = projects.flatMap((p) => p.charts);
    return [hero, ...projectCharts, ...galleryCharts];
  }, []);

  useEffect(() => {
    const sections = navLinks
      .filter((l) => l.href.startsWith("#"))
      .map((l) => document.querySelector(l.href))
      .filter(Boolean);
    if (!("IntersectionObserver" in window) || !sections.length) return undefined;
    const observer = new IntersectionObserver(
      (entries) => {
        entries.forEach((entry) => {
          if (entry.isIntersecting) setActiveSection("#" + entry.target.id);
        });
      },
      { rootMargin: "-25% 0px -65% 0px" }
    );
    sections.forEach((s) => observer.observe(s));
    return () => observer.disconnect();
  }, []);

  useEffect(() => {
    if (!lightbox) return undefined;
    document.body.style.overflow = "hidden";
    lightboxRef.current?.querySelector(".close")?.focus();
    const onKey = (event) => {
      if (event.key === "Escape") setLightbox(null);
      if (event.key === "ArrowLeft" || event.key === "ArrowRight") {
        setLightbox((current) => {
          if (!current) return current;
          const step = event.key === "ArrowRight" ? 1 : -1;
          const list = current.list;
          const index = (current.index + step + list.length) % list.length;
          return { ...current, index };
        });
      }
    };
    document.addEventListener("keydown", onKey);
    return () => {
      document.body.style.overflow = "";
      document.removeEventListener("keydown", onKey);
    };
  }, [Boolean(lightbox)]);

  function openLightbox(src, caption, alt) {
    const list = filter === "all"
      ? allCaptioned
      : [
          allCaptioned[0],
          ...projects.flatMap((p) => p.charts),
          ...visibleGallery,
        ];
    const index = list.findIndex((item) => item.src === src);
    setLightbox({ list: index >= 0 ? list : [{ src, caption, alt }], index: Math.max(index, 0) });
  }

  function stepLightbox(step) {
    setLightbox((current) => {
      if (!current) return current;
      const index = (current.index + step + current.list.length) % current.list.length;
      return { ...current, index };
    });
  }

  const currentImage = lightbox?.list?.[lightbox.index];

  return (
    <>
      <a className="skip-link" href="#main">Skip to content</a>

      <header className="site-header">
        <div className="container nav-bar">
          <a className="brand" href="#top"><span className="brand-mark">IA</span> Excel &amp; Data Analysis Portfolio</a>
          <button
            className="nav-toggle"
            type="button"
            aria-label="Toggle navigation"
            aria-expanded={navOpen}
            onClick={() => setNavOpen((v) => !v)}
          >&#9776;</button>
          <nav aria-label="Main navigation">
            <ul className={`nav-links${navOpen ? " open" : ""}`} id="nav-links">
              {navLinks.map((link) => (
                <li key={link.href}>
                  <a
                    href={link.href}
                    className={`${activeSection === link.href ? "active" : ""}${link.action ? " nav-download" : ""}`}
                    onClick={() => setNavOpen(false)}
                  >{link.label}</a>
                </li>
              ))}
            </ul>
          </nav>
        </div>
      </header>

      <main id="main">
        <section className="hero" id="top">
          <div className="container">
            <div className="hero-grid">
              <div>
                <span className="eyebrow">Codveda Technology · Data Analysis Internship</span>
                <h1>Advanced Excel &amp; <span>Data Analysis</span> Portfolio</h1>
                <p className="lead">Four real datasets, 4,696 clean records, 21 Excel sheets, 9 native PivotTables,
                  a full statistical workbench and a live what-if model — organised as four accessible
                  projects with transparent methods, charts and interpretations.</p>
                <div className="cta-row">
                  <a className="btn btn-primary" href="#projects">Explore the 4 projects →</a>
                  <a className="btn btn-secondary" href="deliverables/Codveda_Advanced_Excel_Data_Analysis.xlsx?v=2">Download formatted workbook</a>
                  <a className="btn btn-secondary" href="deliverables/Codveda_Advanced_Excel_Data_Analysis_Report.pdf">Read report (PDF)</a>
                </div>
                <div className="quick-downloads" aria-label="Download Excel workbooks">
                  <div className="quick-downloads-heading">
                    <strong>Download the Excel files</strong>
                    <span>Formatted workbooks, ready to open</span>
                  </div>
                  <div className="quick-download-grid">
                    {workbookDownloads.map((item) => (
                      <a className="quick-download" href={item.href} download key={item.href}>
                        <span>
                          <small>{item.type}</small>
                          <strong>{item.title}</strong>
                        </span>
                        <span className="download-icon" aria-hidden="true">↓</span>
                      </a>
                    ))}
                  </div>
                  <a className="quick-download-more" href="#deliverables">View all project files and downloads ↓</a>
                </div>
                <p className="meta">By <strong>Imaan Abrahams</strong> · December 2026 ·
                  <a href="projects/DATASETS.md">Dataset sources</a> ·
                  <a href="How_To_Recreate_This_Project.md">Reproducibility guide</a></p>
                <p className="meta">All Excel deliverables have been refreshed with <strong>clear styled headings,
                  sized columns and readable layouts</strong> — the downloads below point to the updated files.</p>
              </div>
              <figure className="hero-visual">
                <img
                  src="charts/linkedin_dashboard.png"
                  alt="Executive dashboard with KPI cards and charts for churn, sentiment, house prices and iris"
                  data-caption="Executive dashboard — headline findings across all four datasets"
                  onClick={() => openLightbox("charts/linkedin_dashboard.png", "Executive dashboard — headline findings across all four datasets", "Executive dashboard")}
                />
                <figcaption>Executive dashboard · click to enlarge</figcaption>
              </figure>
            </div>
            <div className="kpi-strip" id="overview">
              {kpis.map((kpi) => (
                <div className="kpi" key={kpi.label}><strong>{kpi.value}</strong><span>{kpi.label}</span></div>
              ))}
            </div>
          </div>
        </section>

        <section className="block" id="projects">
          <div className="container">
            <div className="section-head">
              <h2>Projects organised by task</h2>
              <p>Each task has its own folder with an objective, dataset sources, formulas, analysis steps,
                charts, interpretation and key findings. Start with a card below or jump straight into its
                full write-up.</p>
            </div>

            <div className="task-nav">
              {taskNav.map((task) => (
                <a className="task-card" href={task.href} key={task.id || task.href}>
                  <span className={`task-tag${task.bonus ? " bonus" : ""}`}>{task.tag}</span>
                  <h3>{task.title}</h3>
                  <p>{task.text}</p>
                  <span className="more">View project →</span>
                </a>
              ))}
            </div>

            {projects.map((project) => (
              <article className="project-panel" id={project.id} key={project.id}>
                <div className="project-top">
                  <div>
                    <span className={`task-tag${project.bonus ? " bonus" : ""}`}>{project.tag}</span>
                    <h3>{project.title}</h3>
                    <p className="objective">{project.objective}</p>
                  </div>
                  <div className="project-links">
                    {project.links.map((link) => (
                      <a className="chip" href={link.href} key={link.href}>{link.label}</a>
                    ))}
                  </div>
                </div>
                <div className="detail-grid">
                  {project.boxes.map((box) => (
                    <div className="detail-box" key={box.title}>
                      <h4>{box.title}</h4>
                      {box.body}
                    </div>
                  ))}
                </div>
                <div className="chart-row">
                  {project.charts.map((chart) => (
                    <ChartTile {...chart} key={chart.src} onOpen={openLightbox} />
                  ))}
                </div>
                <div className="findings">
                  <h4>Key findings &amp; insights</h4>
                  <ul>
                    {project.findings.map((item, i) => <li key={i}>{item}</li>)}
                  </ul>
                </div>
              </article>
            ))}
          </div>
        </section>

        <section className="block alt" id="datasets">
          <div className="container">
            <div className="section-head">
              <h2>Datasets &amp; sources</h2>
              <p>Every dataset was supplied as part of the Codveda assignment. Raw and cleaned copies are
                committed so any number in this site can be traced back to source rows.</p>
            </div>
            <div className="dataset-grid">
              {datasets.map((dataset) => (
                <div className="dataset-card" key={dataset.title}>
                  <h3>{dataset.title}</h3>
                  <p className="source">{dataset.source}</p>
                  <div className="stat-line">
                    {dataset.pills.map((pill) => <span className="stat-pill" key={pill}>{pill}</span>)}
                  </div>
                  <div className="file-links">
                    {dataset.links.map((link, i) => (
                      <React.Fragment key={link.href}>
                        {i > 0 && " · "}
                        <a href={link.href}>{link.label}</a>
                      </React.Fragment>
                    ))}
                  </div>
                </div>
              ))}
            </div>
            <p style={{ marginTop: "22px" }}><a href="projects/DATASETS.md">Full dataset catalogue &amp; provenance →</a></p>
          </div>
        </section>

        <section className="block" id="charts">
          <div className="container">
            <div className="section-head">
              <h2>Chart gallery</h2>
              <p>All 18 charts used in the workbook, report and dashboards. Filter by dataset and click any
                chart to enlarge it.</p>
            </div>
            <div className="filter-bar" role="group" aria-label="Filter charts by dataset">
              {galleryFilters.map((item) => (
                <button
                  className={`filter-btn${filter === item.key ? " active" : ""}`}
                  type="button"
                  key={item.key}
                  onClick={() => setFilter(item.key)}
                >{item.label}</button>
              ))}
            </div>
            <div className="chart-row" id="gallery">
              {visibleGallery.map((chart) => (
                <ChartTile {...chart} key={chart.src} onOpen={openLightbox} />
              ))}
            </div>
          </div>
        </section>

        <section className="block alt" id="deliverables">
          <div className="container">
            <div className="section-head">
              <h2>Downloads &amp; deliverables</h2>
              <p>Every file is committed to this repository and directly accessible from here. All four Excel
                files have been updated with clear headings, bold white-on-teal header bands, 32pt header rows
                and explicit column widths on every used column — with all 9 native PivotTables preserved.</p>
            </div>
            <div className="notice">
              <strong>Updated Excel layout:</strong> bold styled headers, auto-sized columns, frozen header
              rows on data tables, and tidy summary sheets. Verify any download with
              <a href="scripts/08_verify_site_and_docs.py">scripts/08_verify_site_and_docs.py</a> or rebuild
              the formatting with <a href="scripts/09_polish_excel.py">scripts/09_polish_excel.py</a>.
            </div>
            <div className="deliverable-grid">
              {deliverables.map((item) => (
                <a className="deliverable" href={item.href} key={item.href}>
                  <span className="type">{item.type}</span>
                  <strong>{item.title}</strong>
                  <span>{item.text}</span>
                </a>
              ))}
            </div>
          </div>
        </section>
      </main>

      <footer>
        <div className="container footer-inner">
          <div><strong>Imaan Abrahams</strong> · Codveda Technology Data Analysis Internship · December 2026</div>
          <div>
            <a href="index.html">Website</a>
            <a href="projects/DATASETS.md">Sources</a>
            <a href="projects/README.md">Projects</a>
            <a href="scripts/08_verify_site_and_docs.py">Verification script</a>
          </div>
        </div>
      </footer>

      <div className={`lightbox${lightbox ? " open" : ""}`} role="dialog" aria-modal="true" aria-label="Chart viewer" ref={lightboxRef}>
        <button className="close" type="button" aria-label="Close" onClick={() => setLightbox(null)}>&times;</button>
        <button className="prev" type="button" aria-label="Previous chart" onClick={() => stepLightbox(-1)}>&#8249;</button>
        {currentImage && <img src={currentImage.src} alt={currentImage.alt || ""} />}
        <button className="next" type="button" aria-label="Next chart" onClick={() => stepLightbox(1)}>&#8250;</button>
        <div className="caption">{currentImage?.caption || ""}</div>
      </div>
    </>
  );
}
