import * as React from "react";
import { useEffect,useState } from "react";
//import { Nav, Card, Row, Col, Form } from "react-bootstrap";
import { Card, Form } from "react-bootstrap";
import styles from "./CorporateGoverance.module.scss";
import "bootstrap/dist/css/bootstrap.min.css";
//import "@fontsource/inter";
import "@fontsource/inter/500.css";
import "@fontsource/inter/600.css";
import "@fontsource/inter/700.css";
import { ICorporateGoveranceProps } from "./ICorporateGoveranceProps";
// import { Swiper, SwiperSlide } from "swiper/react";
// import { Autoplay, Navigation } from "swiper/modules";
// import "swiper/css";
// import "swiper/css/navigation";
import "swiper/swiper-bundle.css"; 

import { spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

import 'bootstrap-icons/font/bootstrap-icons.css';

// interface ISPItem {
//   Id: number;
//   Title: string;
//   Category: string;
//   DocumentUrl: {
//     Url: string;
//     Description: string;
//   };
//   DocumentViewCount: number;
//   Created: string;
//   CoverImages?: string;
// }
interface IBUEntityItem {
  Id: number;
  Section: string;
  TeamName: string;
  Category: string;
  FolderUrl: {
    Url: string;
    Description: string;
  };
  CoverImage?: string;
}
interface ICardLink {
  label: string;
  href: string;
}

interface ICardItem {
  title: string;
  icon: string;
  links: ICardLink[];
}


const CorporateGovernance: React.FC<ICorporateGoveranceProps> = (props) => {
  // Section 2 tabs
//const [featuredDocs, setFeaturedDocs] = useState<ISPItem[]>([]);
//const [categories, setCategories] = useState<string[]>([]);
//const [allDocs, setAllDocs] = useState<ISPItem[]>([]);
// const [categoryDocs, setCategoryDocs] = useState<ISPItem[]>([]);
// const [activeTab1, setActiveTab1] = useState<string>("");

const [businesscards, setBusinessCards] = useState<ICardItem[]>([]);
const [entitycards, setEntityCards] = useState<ICardItem[]>([]);
const [buSearch, setBuSearch] = useState<string>("");
const [entitySearch, setEntitySearch] = useState<string>("");

const sp = spfi().using(SPFx(props.context));

  // helper function to fetch cover Image for Corp Policies and procedure
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
// const getImageUrl = (imageField: any, itemId?: number): string => {
//   if (!imageField) return "";

//   try {
//     const img =
//       typeof imageField === "string"
//         ? JSON.parse(imageField)
//         : imageField;

//     // Case 1: Modern Image column
//     if (img.serverRelativeUrl) {
//       return img.serverRelativeUrl;
//     }

//     // Case 2: Attachment-style image
//     if (img.fileName && itemId) {
//       return `${props.context.pageContext.web.absoluteUrl}/Lists/Corp_PoliciesAndProcedure/Attachments/${itemId}/${img.fileName}`;
//     }

//     return "";
//   } catch {
//     return "";
//   }
// };
 // helper function to fetch cover Image for Corp BU and Entity
 // eslint-disable-next-line @typescript-eslint/no-explicit-any
const getBuEntityImageUrl = (imageField: any, itemId?: number): string => {
  if (!imageField) return "";

  try {
    const img =
      typeof imageField === "string"
        ? JSON.parse(imageField)
        : imageField;

    // Case 1: Modern image column
    if (img.serverRelativeUrl) {
      return img.serverRelativeUrl;
    }

    // Case 2: Attachment fallback (for Corp_BuAndEntity list)
    if (img.fileName && itemId) {
      return `${props.context.pageContext.web.absoluteUrl}/Lists/Corp_BuAndEntity/Attachments/${itemId}/${img.fileName}`;
    }

    return "";
  } catch {
    return "";
  }
};

useEffect(() => {
  const loadData = async ():Promise<void> => {
    try {
            // const items: ISPItem[] = await sp.web.lists
            //   .getByTitle("Corp_PoliciesAndProcedure")
            //   .items.select(
            //     "Id",
            //     "Title",
            //     "Category",
            //     "DocumentUrl",
            //     "DocumentViewCount",
            //     "Created",
            //     "CoverImages" 
            //   )();

            // //  Top 8 Most Viewed
            // const topItems = [...items]
            //   .sort((a, b) => (b.DocumentViewCount || 0) - (a.DocumentViewCount || 0))
            //   .slice(0, 8);
            // setFeaturedDocs(topItems);

            // // 🔹 Unique Categories
            // const uniqueCategories = Array.from(
            // new Set(items.map((item) => item.Category))
            // );
            // setCategories(uniqueCategories);
            // setAllDocs(items);

            // if (uniqueCategories.length > 0) {
            //   setActiveTab1(uniqueCategories[0]);
            //   setCategoryDocs(items.filter((item) => item.Category === uniqueCategories[0]));
            // }
     
    // ===== Fetch BU & Entity Data =====
  const buEntityItems: IBUEntityItem[] = await sp.web.lists
    .getByTitle("Corp_BuAndEntity")
    .items.select(
      "Id",
      "Section",
      "TeamName",
      "Category",
      "FolderUrl",
      "CoverImage"
    )
    .top(5000)();

// 🔹 Helper function to group by TeamName
const groupByTeam = (items: IBUEntityItem[]): ICardItem[] => {
  const grouped: { [key: string]: ICardItem } = {};

    items.forEach((item) => {
      if (!grouped[item.TeamName]) {
        grouped[item.TeamName] = {
          title: item.TeamName,
          icon:  getBuEntityImageUrl(item.CoverImage, item.Id) || "https://cdn-icons-png.freepik.com/512/10614/10614524.png",
          links: [],
        };
      }

      grouped[item.TeamName].links.push({
        label: item.Category,
        href: item.FolderUrl?.Url,
      });
    });

    return Object.values(grouped);
  };

  //  Section 3 → BU
  const buItems = buEntityItems.filter(
    (item) => item.Section === "BU"
  );
  setBusinessCards(groupByTeam(buItems));

  // Section 4 → Entity
  const entityItems = buEntityItems.filter(
    (item) => item.Section === "Entity"
  );
  setEntityCards(groupByTeam(entityItems));
    
      } catch {
        console.error("Failed to load BU & Entity data");
      }
    };
    
  loadData().catch(() => console.error("Error: loadData execution failed"));

  }, []);

// const incrementViewCount = async (itemId: number, currentCount?: number): Promise<void> => {
//   try {
//     await sp.web.lists
//       .getByTitle("Corp_PoliciesAndProcedure")
//       .items.getById(itemId)
//       .update({
//         DocumentViewCount: (currentCount || 0) + 1,
//       });
//   } catch (error) {
//     console.error("Error updating view count:", error);
//   }
// };
 
  return (
    <section>
      {/* Section 1: Featured Documents */}
      <div className={styles.section1}>
        <h3 className={`${styles.mainTitle} text-white`}>Corporate Governance & Documentation Hub</h3>
        <div className="col-12 col-lg-6">
          <p className="text-white">
            Your centralized hub for all policies, standard operating procedures, manuals and guidelines.
          </p>
        </div>

          {/* 
          <div className="mt-4">
          <h5 className="text-white mb-3">Featured Documents</h5>
            <div className={styles.sliderRow}>
              <button className={styles.prevBtn1}>
                <i className="bi bi-chevron-left"/>
              </button>

            <Swiper
              observer={true}
              observeParents={true}
              modules={[Autoplay, Navigation]}
              spaceBetween={20}
              slidesPerView={4}
              // loop={true}
              loop={featuredDocs.length > 4}
              navigation={{
                prevEl: `.${styles.prevBtn1}`,
                nextEl: `.${styles.nextBtn1}`,
              }}
              autoplay={{ delay: 2500, disableOnInteraction: false }}
              breakpoints={{
                0: { slidesPerView: 1 },
                576: { slidesPerView: 2 },
                768: { slidesPerView: 3 },
                1200: { slidesPerView: 4 },
              }}
              className="w-100"
            >
                {featuredDocs.map((card) => (
                <SwiperSlide key={card.Id}>
                  <Card className={styles.cardSwiperslider}>
                   <img
                         src={
                            getImageUrl(card.CoverImages, card.Id) ||
                            "https://cdn-icons-png.flaticon.com/512/1055/1055687.png"
                          }
                        alt={card.Title}
                        style={{ width: "80px", height: "80px", objectFit: "contain" }}
                      />

                      <h5 className={`${styles.cardTitle} mt-3`} title={card.DocumentUrl?.Description || card.Title}>
                        <a
                          href="#"
                          style={{ textDecoration: "none", color: "inherit" }}
                          onClick={(e) => {
                            e.preventDefault();
                            e.stopPropagation();

                            if (card.DocumentUrl?.Url) {
                              incrementViewCount(card.Id, card.DocumentViewCount);
                              window.open(card.DocumentUrl.Url, "_blank");
                            }
                          }}
                        >
                          {card.DocumentUrl?.Description || card.Title}
                        </a>
                      </h5>
                  </Card>
                </SwiperSlide>
              ))}
            </Swiper>

            <button className={styles.nextBtn1}>
              <i className="bi bi-chevron-right"/>
            </button>
          </div>
        </div> */}

         {/* Section 3: Bu policy */}
      <div>
        <Card className={styles.businessUnit}>
          <div className="d-flex justify-content-between align-items-center">
            <h4 className={`${styles.buTitle} mb-0`}>Business Unit</h4>

           <Form.Control
            type="text"
            placeholder="Search..."
            value={buSearch}
            onChange={(e) => setBuSearch(e.target.value)}
            style={{ maxWidth: "300px", height: "36px", fontSize: "14px" }}
          />
          </div>
          {/* </Card.Header> */}
          <Card.Body className="px-0 py-3">
            {/* <div> */}
            <div className="row g-4 align-items-start">
              {/* {businesscards.map((card, idx) => ( */}
              {businesscards.filter((card) =>card.title.toLowerCase().includes(buSearch.toLowerCase()))
               .map((card, idx) => (
                <div
                  key={idx}
                  className="col-12 col-sm-6 col-md-4 col-lg-3 pt-0 colFix"
                >
                  <div className={`${styles.policyCard} card`}>
                    <div className={styles.cardInner}>
                      <div className="card-body d-flex align-items-center">
                        <img
                          src={card.icon}
                          className="me-3 img-fluid"
                          style={{
                            width: "60px",
                            height: "60px",
                            objectFit: "contain",
                          }}
                        />
                        <h6
                          className={`${styles.policyTitle} mb-0 fw-semibold`}
                        >
                          {card.title}
                        </h6>
                      </div>

                      <div className={styles.hoverContent}>
                        {card.links.map((link, i) => (
                          // <a
                          //       key={i}
                          //       href={link.href}
                          //       target="_blank"
                          //       rel="noopener noreferrer"
                          //       className={styles.tag}
                          //     >
                             <a
                              key={i}
                              href="#"
                              onClick={(e) => {
                                e.preventDefault();
                                if (link.href) {
                                  window.open(link.href, "_blank");
                                }
                              }}
                              className={styles.tag}
                            >
                            {link.label}
                          </a>
                        ))}
                      </div>
                    </div>
                  </div>
                </div>
              ))}
            </div>
            {/* </div> */}
          </Card.Body>
        </Card>
      </div>
      
      </div>

      {/* Section 2: Policies & Procedures */}
      {/* <div className={styles.section2}>
        <h4 className="text-white mb-4">Policies & Procedures </h4>
        <Row className="mb-5">
          <Col md={3} sm={12}>
            <div className={styles.sidebarNav}>
               <Nav
                variant="pills"
                className="flex-column gap-1"
                activeKey={activeTab1}
                onSelect={(selectedKey) => {
                  if (selectedKey) {
                    setActiveTab1(selectedKey);
                    setCategoryDocs(
                      allDocs.filter((item) => item.Category === selectedKey)
                    );
                  }
                }}
              >
                {categories.map((cat) => (
                  <Nav.Item key={cat}>
                    <Nav.Link eventKey={cat}>{cat}</Nav.Link>
                  </Nav.Item>
                ))}
              </Nav>
            </div>
          </Col>

          <Col
            md={9}
            sm={12}
           className={`${styles.sliderRow} d-flex align-items-center justify-content-center`}
          >
            <button className={styles.prevBtn2}>
              <i className="bi bi-chevron-left" />
            </button>

            <Swiper
              key={activeTab1}
              modules={[Autoplay, Navigation]}
              spaceBetween={20}
              slidesPerView={3}
              loop={true}
              navigation={{
                prevEl: `.${styles.prevBtn2}`,
                nextEl: `.${styles.nextBtn2}`,
              }}
              autoplay={{ delay: 2500, disableOnInteraction: false }}
              breakpoints={{
                0: { slidesPerView: 1 },
                576: { slidesPerView: 2 },
                768: { slidesPerView: 3 },
              }}
            >
               {categoryDocs
                  .filter((item) => item.Category === activeTab1)
                  .map((item) => (
                <SwiperSlide key={item.Id}>
                  <Card className={styles.cardSwiperslider}>
                    <img
                          src={
                            getImageUrl(item.CoverImages, item.Id) ||
                            "https://cdn-icons-png.flaticon.com/512/1055/1055687.png"
                          }
                          alt={item.DocumentUrl?.Description || item.Title}
                          style={{ width: "80px", height: "80px", objectFit: "contain" }}
                        />

                        <h5 className={`${styles.cardTitle} mt-3`}>
                          <a
                              href="#"
                              style={{ textDecoration: "none", color: "inherit" }}
                              onClick={(e) => {
                                e.preventDefault();
                                e.stopPropagation();

                                if (item.DocumentUrl?.Url) {
                                  incrementViewCount(item.Id, item.DocumentViewCount);
                                  window.open(item.DocumentUrl.Url, "_blank");
                                }
                              }}
                            >
                            {item.DocumentUrl?.Description || item.Title}
                          </a>
                        </h5>
                  </Card>
                </SwiperSlide>
              ))}
            </Swiper>

            <button className={styles.nextBtn2}>
              <i className="bi bi-chevron-right" />
            </button>
          </Col>
        </Row>
      </div> */}

     

      {/* Section 4: Entity policy */}
      <div className={styles.section5}>
        <Card className={styles.entity}>
          {/* <Card.Header className={`${styles.tableCardHeader} p-3`}> */}
          <div className="d-flex justify-content-between align-items-center">
            <h4 className={`${styles.buTitle} mb-0`}>Entity</h4>

            <Form.Control
              type="text"
              placeholder="Search..."
              value={entitySearch}
              onChange={(e) => setEntitySearch(e.target.value)}
              style={{ maxWidth: "300px", height: "36px", fontSize: "14px" }}
            />
          </div>
          {/* </Card.Header> */}
          <Card.Body className="px-0 py-3">
            {/* <div> */}
            <div className="row g-4">
              {/* {entitycards.map((card, idx) => ( */}
              {entitycards
                .filter((card) =>
                  card.title.toLowerCase().includes(entitySearch.toLowerCase())
                )
                .map((card, idx) => (
                <div
                  key={idx}
                  className="col-12 col-sm-6 col-md-4 col-lg-3 pt-0"
                >
                  <div className={`${styles.policyCard} card`}>
                    <div className={styles.cardInner}>
                      <div className="card-body d-flex align-items-center">
                        <img
                          src={card.icon}
                          className="me-3 img-fluid"
                          style={{
                            width: "60px",
                            height: "60px",
                            objectFit: "contain",
                          }}
                        />
                        <h6
                          className={`${styles.policyTitle} mb-0 fw-semibold`}
                        >
                          {card.title}
                        </h6>
                      </div>

                      <div className={styles.hoverContent}>
                        {card.links.map((link, i) => (
                          // <a
                          //     key={i}
                          //     href={link.href}
                          //     target="_blank"
                          //     rel="noopener noreferrer"
                          //     className={styles.tag}
                          //   >
                              <a
                                key={i}
                                href="#"
                                onClick={(e) => {
                                  e.preventDefault();
                                  if (link.href) {
                                    window.open(link.href, "_blank");
                                  }
                                }}
                                className={styles.tag}
                              >
                            {link.label}
                          </a>
                        ))}
                      </div>
                    </div>
                  </div>
                </div>
              ))}
            </div>
            {/* </div> */}
          </Card.Body>
         
        </Card>
      </div>
    </section>
  );
};

export default CorporateGovernance;
