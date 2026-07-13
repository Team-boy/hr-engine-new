import { useState } from "react";
import DatabaseMode from "./components/DatabaseMode";
import TemplateMode from "./components/TemplateMode";
import EmployeeManager from "./components/EmployeeManager";

const TABS = [
  { key: "payroll", label: "工资计算 · 数据库模式" },
  { key: "template", label: "工资计算 · UR 版本" },
  { key: "employees", label: "人员档案" },
];

export default function App() {
  const [activeTab, setActiveTab] = useState("template");

  let content;
  if (activeTab === "payroll") {
    content = <DatabaseMode />;
  } else if (activeTab === "template") {
    content = <TemplateMode />;
  } else {
    content = <EmployeeManager />;
  }

  return (
    <div
      style={{
        minHeight: "100vh",
        background: "#f5f6f8",
        color: "#1f2933",
        fontFamily:
          '"SF Pro Display","PingFang SC","Microsoft YaHei",Arial,sans-serif',
      }}
    >
      <header
        style={{
          background: "#102033",
          color: "#fff",
          borderBottom: "1px solid rgba(255,255,255,0.12)",
        }}
      >
        <div
          style={{
            maxWidth: 1240,
            margin: "0 auto",
            padding: "18px 24px",
            display: "flex",
            alignItems: "center",
            justifyContent: "space-between",
            gap: 20,
          }}
        >
          <div>
            <div style={{ fontSize: 20, fontWeight: 700 }}>薪税智算引擎</div>
            <div style={{ marginTop: 4, fontSize: 13, color: "rgba(255,255,255,0.68)" }}>
              数据库模式 · 工资导入、批次管理、计算导出  |  UR 版本 · 主数据驱动拆表
            </div>
          </div>

          <nav
            style={{
              display: "flex",
              gap: 6,
              padding: 4,
              background: "rgba(255,255,255,0.08)",
              borderRadius: 8,
            }}
          >
            {TABS.map((tab) => (
              <button
                key={tab.key}
                type="button"
                onClick={() => setActiveTab(tab.key)}
                style={{
                  minWidth: 92,
                  padding: "8px 14px",
                  border: "none",
                  borderRadius: 6,
                  background: activeTab === tab.key ? "#f59f00" : "transparent",
                  color: "#fff",
                  fontSize: 14,
                  fontWeight: 700,
                  cursor: "pointer",
                  whiteSpace: "nowrap",
                }}
              >
                {tab.label}
              </button>
            ))}
          </nav>
        </div>
      </header>

      <main style={{ maxWidth: 1240, margin: "0 auto", padding: "24px" }}>{content}</main>
    </div>
  );
}
