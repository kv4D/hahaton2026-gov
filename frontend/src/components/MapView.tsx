import { useEffect, useMemo, useRef, useState } from "react";
import L from "leaflet";
import {
  ArrowRight,
  ArrowsClockwise,
  Buildings,
  Funnel,
  MagnifyingGlass,
  MapPin,
  Path as PathIcon,
  Radio,
  RoadHorizon,
  WarningCircle,
  X,
} from "@phosphor-icons/react";
import { api } from "../api";
import type { MapCorridor, MapPayload, MapRouteItem, RouteMapStatus } from "../types";
import { fmtDateRu, fmtPct, HitlBadge, RiskBadge, ROUTE_STATUS_META, RouteStatusBadge } from "./StatusBadges";

interface MapViewProps {
  mapData: MapPayload | null;
  loading: boolean;
  darkMode: boolean;
  onOpenCase: (caseId: number) => void;
  onMapReload?: () => void;
}

type BasemapId = "2gis" | "osm_de" | "arcgis";

const BASEMAPS: Record<
  BasemapId,
  { label: string; url: string; subdomains?: string[] }
> = {
  "2gis": {
    label: "2ГИС",
    url: "https://tile{s}.maps.2gis.com/tiles?x={x}&y={y}&z={z}",
    subdomains: ["0", "1", "2", "3"],
  },
  osm_de: {
    label: "OSM Дороги",
    url: "https://{s}.tile.openstreetmap.de/{z}/{x}/{y}.png",
    subdomains: ["a", "b", "c"],
  },
  arcgis: {
    label: "Схема",
    url: "https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile/{z}/{y}/{x}",
  },
};

type StatusFilter =
  | "all"
  | "violations"
  | "violation_b"
  | "violation_v"
  | "borderline"
  | "clean"
  | "unassigned";

const STATUS_FILTER_OPTIONS: Array<{ id: StatusFilter; label: string }> = [
  { id: "all", label: "Все" },
  { id: "violations", label: "Нарушения" },
  { id: "violation_b", label: "Срыв >10%" },
  { id: "violation_v", label: "ГЛОНАСС" },
  { id: "borderline", label: "9–11%" },
  { id: "clean", label: "Норма" },
  { id: "unassigned", label: "Без ИП" },
];

function matchesStatusFilter(status: RouteMapStatus, filter: StatusFilter): boolean {
  if (filter === "all") return true;
  if (filter === "violations") {
    return status === "violation_both" || status === "violation_b" || status === "violation_v";
  }
  if (filter === "violation_b") {
    return status === "violation_both" || status === "violation_b";
  }
  if (filter === "violation_v") {
    return status === "violation_both" || status === "violation_v";
  }
  return status === filter;
}

export function MapView({ mapData, loading, darkMode, onOpenCase, onMapReload }: MapViewProps) {
  const mapContainerRef = useRef<HTMLDivElement | null>(null);
  const mapRef = useRef<L.Map | null>(null);
  const tileLayerRef = useRef<L.TileLayer | null>(null);
  const routesLayerRef = useRef<L.LayerGroup | null>(null);
  const waypointsLayerRef = useRef<L.LayerGroup | null>(null);

  const [basemap, setBasemap] = useState<BasemapId>("2gis");
  const [rebuildingGeo, setRebuildingGeo] = useState(false);
  const [selectedCarrierId, setSelectedCarrierId] = useState<number | "all">("all");
  const [statusFilter, setStatusFilter] = useState<StatusFilter>("all");
  const [searchQuery, setSearchQuery] = useState("");
  const [selectedCorridorKey, setSelectedCorridorKey] = useState<string | null>(null);
  const [selectedRouteNum, setSelectedRouteNum] = useState<string | null>(null);
  const [showAllStops, setShowAllStops] = useState(false);

  // Фильтрованные маршруты
  const filteredRoutes = useMemo(() => {
    if (!mapData) return [];
    const q = searchQuery.trim().toLowerCase();
    return mapData.routes.filter((r) => {
      if (selectedCarrierId !== "all" && r.carrier_id !== selectedCarrierId) {
        return false;
      }
      if (!matchesStatusFilter(r.status, statusFilter)) {
        return false;
      }
      if (q) {
        const hay = [
          r.route_number,
          r.route_name,
          r.carrier_name || "",
          r.carrier_inn || "",
          ...r.stops.slice(0, 20),
        ]
          .join(" ")
          .toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [mapData, selectedCarrierId, statusFilter, searchQuery]);

  // Пересборка видимых коридоров из отфильтрованных маршрутов
  const visibleCorridors = useMemo(() => {
    const groups = new Map<string, MapCorridor>();
    const prio: Record<RouteMapStatus, number> = {
      violation_both: 5,
      violation_b: 4,
      violation_v: 3,
      borderline: 2,
      clean: 1,
      unassigned: 0,
      no_data: 0,
    };
    for (const r of filteredRoutes) {
      const existing = groups.get(r.corridor_key);
      if (!existing) {
        groups.set(r.corridor_key, {
          corridor_key: r.corridor_key,
          base_number: r.base_number,
          route_name: r.route_name,
          length_km: r.length_km,
          coordinates: r.coordinates,
          waypoints: r.waypoints,
          stops: r.stops,
          worst_status: r.status,
          route_numbers: [r.route_number],
          routes: [r],
        });
      } else {
        existing.routes.push(r);
        existing.route_numbers.push(r.route_number);
        if (r.coordinates.length > existing.coordinates.length) {
          existing.coordinates = r.coordinates;
          existing.waypoints = r.waypoints;
        }
        if (r.stops.length > existing.stops.length) {
          existing.stops = r.stops;
        }
        if (prio[r.status] > prio[existing.worst_status]) {
          existing.worst_status = r.status;
        }
      }
    }
    return Array.from(groups.values());
  }, [filteredRoutes]);

  // Текущий выбранный коридор и конкретный маршрут
  const activeCorridor = useMemo(() => {
    if (!selectedCorridorKey) return null;
    return (
      visibleCorridors.find((c) => c.corridor_key === selectedCorridorKey) ||
      mapData?.corridors.find((c) => c.corridor_key === selectedCorridorKey) ||
      null
    );
  }, [selectedCorridorKey, visibleCorridors, mapData]);

  const activeRoute: MapRouteItem | null = useMemo(() => {
    if (!activeCorridor) return null;
    if (selectedRouteNum) {
      const exact = activeCorridor.routes.find((r) => r.route_number === selectedRouteNum);
      if (exact) return exact;
    }
    return activeCorridor.routes[0] || null;
  }, [activeCorridor, selectedRouteNum]);

  // Инициализация карты Leaflet один раз
  useEffect(() => {
    if (!mapContainerRef.current || mapRef.current) return;
    const map = L.map(mapContainerRef.current, {
      center: [56.35, 93.4],
      zoom: 7,
      zoomControl: true,
      attributionControl: false,
      preferCanvas: true,
    });
    routesLayerRef.current = L.layerGroup().addTo(map);
    waypointsLayerRef.current = L.layerGroup().addTo(map);
    mapRef.current = map;

    return () => {
      map.remove();
      mapRef.current = null;
      tileLayerRef.current = null;
      routesLayerRef.current = null;
      waypointsLayerRef.current = null;
    };
  }, []);

  // Подложка карты (переключатель 2ГИС / OSM Дороги / Схема ArcGIS — все бесплатные, без API-ключей)
  useEffect(() => {
    const map = mapRef.current;
    if (!map) return;
    if (tileLayerRef.current) {
      map.removeLayer(tileLayerRef.current);
    }
    const cfg = BASEMAPS[basemap];
    tileLayerRef.current = L.tileLayer(cfg.url, {
      ...(cfg.subdomains ? { subdomains: cfg.subdomains } : {}),
      maxZoom: 18,
    }).addTo(map);
  }, [basemap]);

  // Отрисовка коридоров, маршрутов и хабов
  useEffect(() => {
    const map = mapRef.current;
    const layer = routesLayerRef.current;
    const wpLayer = waypointsLayerRef.current;
    if (!map || !layer || !wpLayer) return;

    layer.clearLayers();
    wpLayer.clearLayers();

    const boundsPoints: [number, number][] = [];

    for (const corridor of visibleCorridors) {
      if (corridor.coordinates.length < 2) continue;
      const isSelected = corridor.corridor_key === selectedCorridorKey;
      const meta = ROUTE_STATUS_META[corridor.worst_status];
      const isDashed =
        corridor.worst_status === "unassigned" || corridor.worst_status === "no_data";

      // Невидимая широкая зона клика для удобного попадания мышью
      const hitLine = L.polyline(corridor.coordinates, {
        color: "transparent",
        weight: 16,
        opacity: 0,
      });

      // Подложка-обводка для выбранной трассы, чтобы реальная дорожная линия чётко читалась поверх карты
      if (isSelected) {
        L.polyline(corridor.coordinates, {
          color: darkMode ? "#0f172a" : "#ffffff",
          weight: 9,
          opacity: 0.9,
          lineJoin: "round",
          lineCap: "round",
        }).addTo(layer);
      }

      const visibleLine = L.polyline(corridor.coordinates, {
        color: meta.color,
        weight: isSelected ? 5 : selectedCorridorKey ? 2.5 : 3.4,
        opacity: isSelected ? 1 : selectedCorridorKey ? 0.3 : 0.86,
        dashArray: isDashed ? "6 6" : undefined,
        lineJoin: "round",
        lineCap: "round",
      });

      const carriersSummary = corridor.routes
        .map((r) => `№ ${r.route_number} (${r.carrier_name || "без перевозчика"})`)
        .join("<br/>");

      const tooltipHtml = `<div style="line-height:1.35">
        <strong>${corridor.route_name}</strong><br/>
        <span style="opacity:0.8">${carriersSummary}</span>
      </div>`;

      visibleLine.bindTooltip(tooltipHtml, { sticky: true });
      hitLine.bindTooltip(tooltipHtml, { sticky: true });

      const onClick = () => {
        setSelectedCorridorKey(corridor.corridor_key);
        setSelectedRouteNum(corridor.routes[0]?.route_number || null);
        setShowAllStops(false);
      };

      visibleLine.on("click", onClick);
      hitLine.on("click", onClick);

      visibleLine.addTo(layer);
      hitLine.addTo(layer);

      // Конечная точка маршрута (кружок с номером)
      const endCoord = corridor.coordinates[corridor.coordinates.length - 1];
      const endMarker = L.circleMarker(endCoord, {
        radius: isSelected ? 7 : 5,
        fillColor: meta.color,
        color: darkMode ? "#0f172a" : "#ffffff",
        weight: 2,
        fillOpacity: isSelected ? 1 : 0.9,
      });
      endMarker.bindTooltip(tooltipHtml);
      endMarker.on("click", onClick);
      endMarker.addTo(layer);

      if (selectedCarrierId !== "all" || isSelected) {
        boundsPoints.push(...corridor.coordinates);
      }
    }

    // Если выбран конкретный коридор — подсвечиваем все его промежуточные населённые пункты
    if (activeCorridor) {
      activeCorridor.waypoints.forEach((wp, idx) => {
        const isTerminal = idx === 0 || idx === activeCorridor.waypoints.length - 1;
        const marker = L.circleMarker([wp.lat, wp.lon], {
          radius: isTerminal ? 8 : 5,
          fillColor: isTerminal ? "#1d4ed8" : "#ffffff",
          color: "#1d4ed8",
          weight: 2.5,
          fillOpacity: 1,
        });
        marker.bindTooltip(`${idx + 1}. ${wp.name}`, {
          direction: "top",
          permanent: isTerminal,
        });
        marker.addTo(wpLayer);
      });
    } else if (mapData) {
      // Главный маркер Красноярска
      const ksk = mapData.hubs.find((h) => h.key === "красноярск");
      if (ksk) {
        L.circleMarker([ksk.lat, ksk.lon], {
          radius: 8,
          fillColor: "#1d4ed8",
          color: darkMode ? "#0f172a" : "#ffffff",
          weight: 2.5,
          fillOpacity: 1,
        })
          .bindTooltip(`Красноярск · ${ksk.routes_count} маршр.`, { direction: "top" })
          .addTo(wpLayer);
      }
    }

    if (boundsPoints.length >= 2) {
      map.fitBounds(L.latLngBounds(boundsPoints), {
        padding: [42, 42],
        maxZoom: 10,
      });
    }
  }, [visibleCorridors, selectedCorridorKey, activeCorridor, selectedCarrierId, darkMode, mapData]);

  const handleSelectRouteFromList = (route: MapRouteItem) => {
    setSelectedCorridorKey(route.corridor_key);
    setSelectedRouteNum(route.route_number);
    setShowAllStops(false);
    if (mapRef.current && route.coordinates.length >= 2) {
      mapRef.current.fitBounds(L.latLngBounds(route.coordinates), {
        padding: [48, 48],
        maxZoom: 10,
      });
    }
  };

  const selectedCarrierObj = useMemo(() => {
    if (selectedCarrierId === "all" || !mapData) return null;
    return mapData.carriers.find((c) => c.id === selectedCarrierId) || null;
  }, [selectedCarrierId, mapData]);

  const monthLabels = mapData?.month_labels || [];

  return (
    <div className="flex flex-col lg:flex-row h-[calc(100dvh-64px)] overflow-hidden bg-[var(--bg-canvas)]">
      {/* Левая панель управления: перевозчики, фильтры, список маршрутов */}
      <aside className="w-full lg:w-[340px] xl:w-[370px] shrink-0 border-b lg:border-b-0 lg:border-r border-[var(--border-hairline)] bg-[var(--bg-surface)] flex flex-col max-h-[44dvh] lg:max-h-none">
        <div className="p-4 border-b border-[var(--border-hairline)] space-y-3">
          <div className="flex items-center justify-between gap-2">
            <h1 className="text-base font-semibold tracking-tight text-[var(--ink-primary)]">
              Карта маршрутов НР
            </h1>
            <div className="flex items-center gap-2">
              <span className="text-xs font-medium text-[var(--ink-muted)] tabular-nums">
                {filteredRoutes.length} из {mapData?.summary.routes_total ?? 0}
              </span>
              <button
                type="button"
                disabled={rebuildingGeo}
                title="Построить/обновить реальные дорожные трассы (OSRM) для новых маршрутов"
                onClick={async () => {
                  setRebuildingGeo(true);
                  try {
                    await api.rebuildRegistryGeometry(false);
                    onMapReload?.();
                  } finally {
                    setRebuildingGeo(false);
                  }
                }}
                className="p-1.5 rounded-md border border-[var(--border-hairline)] hover:bg-[var(--bg-subtle)] text-[var(--ink-secondary)] disabled:opacity-50 cursor-pointer"
              >
                <ArrowsClockwise size={14} weight="bold" className={rebuildingGeo ? "animate-spin" : ""} />
              </button>
            </div>
          </div>

          {/* Выбор перевозчика (ИП / юрлица) */}
          <div className="space-y-1">
            <label
              htmlFor="map-carrier-select"
              className="text-xs font-medium text-[var(--ink-secondary)] flex items-center gap-1.5"
            >
              <Buildings size={14} weight="bold" />
              Перевозчик (ИП / организация)
            </label>
            <select
              id="map-carrier-select"
              value={selectedCarrierId === "all" ? "all" : String(selectedCarrierId)}
              onChange={(e) => {
                const v = e.target.value;
                setSelectedCarrierId(v === "all" ? "all" : Number(v));
                setSelectedCorridorKey(null);
                setSelectedRouteNum(null);
              }}
              className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] px-2.5 py-2 text-sm text-[var(--ink-primary)]"
            >
              <option value="all">
                Все перевозчики ({mapData?.carriers.length ?? 0})
              </option>
              {mapData?.carriers.map((c) => (
                <option key={c.id} value={c.id}>
                  {c.name} — {c.routes_count} м-т
                  {c.violations_count > 0 ? ` (наруш.: ${c.violations_count})` : ""}
                </option>
              ))}
            </select>
          </div>

          {/* Быстрая карточка выбранного перевозчика */}
          {selectedCarrierObj && (
            <div className="rounded-lg bg-[var(--bg-subtle)] p-2.5 flex items-center justify-between gap-2">
              <div className="min-w-0">
                <div className="text-xs font-semibold truncate">{selectedCarrierObj.name}</div>
                <div className="text-[11px] text-[var(--ink-muted)] tabular-nums">
                  ИНН {selectedCarrierObj.inn} · {selectedCarrierObj.routes_count} маршр.
                </div>
              </div>
              {selectedCarrierObj.case_id && (
                <button
                  type="button"
                  onClick={() => onOpenCase(selectedCarrierObj.case_id!)}
                  className="shrink-0 inline-flex items-center gap-1 rounded-md bg-[var(--accent)] hover:bg-[var(--accent-hover)] text-white px-2.5 py-1.5 text-xs font-medium transition-colors cursor-pointer"
                >
                  Дело
                  <ArrowRight size={13} weight="bold" />
                </button>
              )}
            </div>
          )}

          {/* Поиск по номеру маршрута, населённому пункту, остановке или ИНН */}
          <div className="relative">
            <MagnifyingGlass
              size={15}
              className="absolute left-2.5 top-1/2 -translate-y-1/2 text-[var(--ink-muted)]"
            />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              placeholder="Номер маршрута, город, остановка, ИП..."
              className="w-full rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-canvas)] pl-8 pr-8 py-1.5 text-sm text-[var(--ink-primary)] placeholder:text-[var(--ink-muted)]"
            />
            {searchQuery && (
              <button
                type="button"
                aria-label="Очистить поиск"
                onClick={() => setSearchQuery("")}
                className="absolute right-2 top-1/2 -translate-y-1/2 text-[var(--ink-muted)] hover:text-[var(--ink-primary)] cursor-pointer"
              >
                <X size={14} />
              </button>
            )}
          </div>

          {/* Фильтры по статусу */}
          <div className="flex items-center gap-1.5 flex-wrap">
            <Funnel size={13} className="text-[var(--ink-muted)] shrink-0" />
            {STATUS_FILTER_OPTIONS.map((opt) => {
              const active = statusFilter === opt.id;
              return (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => setStatusFilter(opt.id)}
                  className={`px-2 py-1 rounded-md text-xs font-medium transition-colors cursor-pointer ${
                    active
                      ? "bg-[var(--accent)] text-white"
                      : "bg-[var(--bg-subtle)] text-[var(--ink-secondary)] hover:text-[var(--ink-primary)]"
                  }`}
                >
                  {opt.label}
                </button>
              );
            })}
          </div>
        </div>

        {/* Список маршрутов для мгновенного переключения */}
        <div className="flex-1 overflow-y-auto divide-y divide-[var(--border-hairline)]">
          {loading ? (
            <div className="p-6 text-sm text-[var(--ink-muted)]">Загрузка карты и маршрутов...</div>
          ) : filteredRoutes.length === 0 ? (
            <div className="p-6 text-sm text-[var(--ink-muted)]">
              По заданным фильтрам маршруты не найдены.
            </div>
          ) : (
            filteredRoutes.map((route) => {
              const isSelected = activeRoute?.route_number === route.route_number;
              const meta = ROUTE_STATUS_META[route.status];
              return (
                <button
                  key={route.route_number}
                  type="button"
                  onClick={() => handleSelectRouteFromList(route)}
                  className={`w-full text-left px-4 py-3 transition-colors cursor-pointer ${
                    isSelected
                      ? "bg-[var(--accent-tint)]"
                      : "hover:bg-[var(--bg-subtle)]"
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2 min-w-0">
                      <span
                        className="w-2.5 h-2.5 rounded-full shrink-0"
                        style={{ backgroundColor: meta.color }}
                      />
                      <span className="text-sm font-semibold text-[var(--ink-primary)] tabular-nums">
                        № {route.route_number}
                      </span>
                      {route.length_km ? (
                        <span className="text-[11px] text-[var(--ink-muted)] tabular-nums">
                          {route.length_km} км
                        </span>
                      ) : null}
                    </div>
                    <div className="flex items-center gap-1.5 shrink-0">
                      {route.assessment?.q_fail_pct !== null &&
                        route.assessment?.q_fail_pct !== undefined && (
                          <span
                            className={`text-xs font-semibold tabular-nums ${
                              route.assessment.violation_b
                                ? "text-red-600 dark:text-red-400"
                                : route.assessment.is_borderline
                                  ? "text-amber-600 dark:text-amber-400"
                                  : "text-emerald-700 dark:text-emerald-400"
                            }`}
                          >
                            {fmtPct(route.assessment.q_fail_pct)}
                          </span>
                        )}
                      {route.assessment?.violation_v && (
                        <span
                          title={`Нет ГЛОНАСС: ${route.assessment.glonass_missing_days}`}
                          className="inline-flex items-center gap-0.5 text-[11px] font-medium text-amber-700 dark:text-amber-400"
                        >
                          <Radio size={12} weight="bold" />
                          {route.assessment.glonass_missing_days_count}д
                        </span>
                      )}
                    </div>
                  </div>
                  <div className="mt-0.5 text-xs text-[var(--ink-secondary)] truncate">
                    {route.route_name}
                  </div>
                  <div className="mt-1 flex items-center justify-between text-[11px] text-[var(--ink-muted)]">
                    <span className="truncate">{route.carrier_name || "Без перевозчика в Реестре"}</span>
                    <span className="shrink-0 ml-2">{route.stops_count} ост.</span>
                  </div>
                </button>
              );
            })
          )}
        </div>
      </aside>

      {/* Центральная область карты + правая выдвижная карточка деталей маршрута/коридора */}
      <div className="relative flex-1 min-h-[380px]">
        <div ref={mapContainerRef} className="w-full h-full" />

        {/* Переключатель подложки карты (все бесплатные, без API-ключа) */}
        <div className="pointer-events-auto absolute top-3 left-14 z-[400] inline-flex rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] p-0.5 shadow-md">
          {(Object.keys(BASEMAPS) as BasemapId[]).map((id) => (
            <button
              key={id}
              type="button"
              onClick={() => setBasemap(id)}
              className={`px-2.5 py-1 rounded-md text-xs font-medium transition-colors cursor-pointer ${
                basemap === id
                  ? "bg-[var(--accent)] text-white"
                  : "text-[var(--ink-secondary)] hover:text-[var(--ink-primary)]"
              }`}
            >
              {BASEMAPS[id].label}
            </button>
          ))}
        </div>

        {/* Компактная легенда поверх карты */}
        <div className="pointer-events-auto absolute bottom-4 left-4 z-[400] rounded-lg border border-[var(--border-hairline)] bg-[var(--bg-surface)] px-3 py-2 shadow-md">
          <div className="flex flex-wrap items-center gap-x-3.5 gap-y-1 text-xs text-[var(--ink-secondary)]">
            {(
              ["violation_both", "violation_b", "violation_v", "borderline", "clean", "unassigned"] as RouteMapStatus[]
            ).map((st) => (
              <span key={st} className="inline-flex items-center gap-1.5">
                <span
                  className="w-2.5 h-2.5 rounded-full"
                  style={{ backgroundColor: ROUTE_STATUS_META[st].color }}
                />
                <span>{ROUTE_STATUS_META[st].shortLabel}</span>
              </span>
            ))}
          </div>
        </div>

        {/* Подробная карточка выбранного коридора и маршрута */}
        {activeCorridor && activeRoute && (
          <div className="absolute top-3 right-3 bottom-14 z-[450] w-[calc(100%-24px)] sm:w-[400px] rounded-xl border border-[var(--border-hairline)] bg-[var(--bg-surface)] shadow-xl flex flex-col overflow-hidden">
            {/* Шапка карточки */}
            <div className="p-4 border-b border-[var(--border-hairline)] flex items-start justify-between gap-2">
              <div className="min-w-0">
                <div className="flex items-center gap-2 flex-wrap">
                  <span className="text-sm font-bold text-[var(--ink-primary)] tabular-nums">
                    Маршрут № {activeRoute.route_number}
                  </span>
                  <RouteStatusBadge status={activeRoute.status} />
                </div>
                <h2 className="mt-1 text-sm font-medium text-[var(--ink-secondary)] leading-snug">
                  {activeRoute.route_name}
                </h2>
              </div>
              <button
                type="button"
                aria-label="Закрыть панель маршрута"
                onClick={() => {
                  setSelectedCorridorKey(null);
                  setSelectedRouteNum(null);
                }}
                className="p-1.5 rounded-md text-[var(--ink-muted)] hover:bg-[var(--bg-subtle)] hover:text-[var(--ink-primary)] cursor-pointer"
              >
                <X size={16} />
              </button>
            </div>

            {/* Переключатель перевозчиков, если на одном направлении несколько маршрутов (/1, /2, /3) */}
            {activeCorridor.routes.length > 1 && (
              <div className="px-4 py-2.5 border-b border-[var(--border-hairline)] bg-[var(--bg-subtle)]">
                <div className="text-[11px] font-medium text-[var(--ink-muted)] mb-1.5">
                  На этом направлении работают {activeCorridor.routes.length} маршрута — переключите для сравнения:
                </div>
                <div className="flex flex-wrap gap-1.5">
                  {activeCorridor.routes.map((r) => {
                    const selected = r.route_number === activeRoute.route_number;
                    const meta = ROUTE_STATUS_META[r.status];
                    return (
                      <button
                        key={r.route_number}
                        type="button"
                        onClick={() => setSelectedRouteNum(r.route_number)}
                        className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-md text-xs font-medium border transition-colors cursor-pointer ${
                          selected
                            ? "bg-[var(--bg-surface)] border-[var(--accent)] text-[var(--ink-primary)]"
                            : "bg-transparent border-[var(--border-hairline)] text-[var(--ink-secondary)] hover:bg-[var(--bg-surface)]"
                        }`}
                      >
                        <span
                          className="w-2 h-2 rounded-full"
                          style={{ backgroundColor: meta.color }}
                        />
                        <span>№ {r.route_number}</span>
                        <span className="text-[11px] text-[var(--ink-muted)] truncate max-w-[120px]">
                          {r.carrier_name || "Нет ИП"}
                        </span>
                      </button>
                    );
                  })}
                </div>
              </div>
            )}

            {/* Содержимое карточки */}
            <div className="flex-1 overflow-y-auto p-4 space-y-4">
              {/* Перевозчик и переход в дело */}
              <div className="rounded-lg border border-[var(--border-hairline)] p-3 space-y-2">
                <div className="flex items-start justify-between gap-2">
                  <div className="min-w-0">
                    <div className="text-xs text-[var(--ink-muted)]">Перевозчик (актуальный Реестр)</div>
                    <div className="text-sm font-semibold text-[var(--ink-primary)] mt-0.5">
                      {activeRoute.carrier_full_name || activeRoute.carrier_name || "Не назначен в Реестре"}
                    </div>
                    {activeRoute.carrier_inn && (
                      <div className="text-xs text-[var(--ink-muted)] tabular-nums mt-0.5">
                        ИНН {activeRoute.carrier_inn}
                        {activeRoute.task_number ? ` · Задание № ${activeRoute.task_number}` : ""}
                      </div>
                    )}
                  </div>
                  <RiskBadge level={activeRoute.risk_level} score={activeRoute.risk_score} />
                </div>

                <div className="flex items-center justify-between gap-2 pt-1">
                  <div className="flex flex-wrap items-center gap-x-2.5 gap-y-0.5 text-xs text-[var(--ink-muted)] tabular-nums">
                    {activeRoute.length_km && (
                      <span className="inline-flex items-center gap-1">
                        <RoadHorizon size={14} />
                        Реестр: {activeRoute.length_km} км
                      </span>
                    )}
                    {activeRoute.routed_distance_km && (
                      <span className="text-emerald-700 dark:text-emerald-400 font-medium">
                        По дорогам: {activeRoute.routed_distance_km} км
                      </span>
                    )}
                    {activeRoute.permit_valid_until && (
                      <span>Свид. до {fmtDateRu(activeRoute.permit_valid_until)}</span>
                    )}
                  </div>
                  {activeRoute.hitl_status && <HitlBadge status={activeRoute.hitl_status} />}
                </div>

                {activeRoute.case_id && (
                  <button
                    type="button"
                    onClick={() => onOpenCase(activeRoute.case_id!)}
                    className="w-full mt-1 inline-flex items-center justify-center gap-2 rounded-lg bg-[var(--accent)] hover:bg-[var(--accent-hover)] text-white px-3 py-2 text-xs font-semibold transition-colors cursor-pointer"
                  >
                    Открыть карточку и документы перевозчика
                    <ArrowRight size={14} weight="bold" />
                  </button>
                )}
              </div>

              {/* Показатели проверки КТУ */}
              {activeRoute.assessment ? (
                <div className="space-y-2.5">
                  <div className="text-xs font-semibold uppercase tracking-wide text-[var(--ink-muted)]">
                    Соблюдение ст. 12.3 ({mapData?.period_label})
                  </div>

                  <div className="grid grid-cols-3 gap-2 text-center">
                    <div className="rounded-lg bg-[var(--bg-subtle)] p-2">
                      <div className="text-[11px] text-[var(--ink-muted)]">План / Срыв</div>
                      <div className="text-sm font-bold tabular-nums mt-0.5">
                        {activeRoute.assessment.unfulfilled_effective}/{activeRoute.assessment.planned_total}
                      </div>
                    </div>
                    <div className="rounded-lg bg-[var(--bg-subtle)] p-2">
                      <div className="text-[11px] text-[var(--ink-muted)]">Срывы (пп. «б»)</div>
                      <div
                        className={`text-sm font-bold tabular-nums mt-0.5 ${
                          activeRoute.assessment.violation_b
                            ? "text-red-600 dark:text-red-400"
                            : activeRoute.assessment.is_borderline
                              ? "text-amber-600 dark:text-amber-400"
                              : "text-emerald-700 dark:text-emerald-400"
                        }`}
                      >
                        {fmtPct(activeRoute.assessment.q_fail_pct)}
                      </div>
                    </div>
                    <div className="rounded-lg bg-[var(--bg-subtle)] p-2">
                      <div className="text-[11px] text-[var(--ink-muted)]">ГЛОНАСС (пп. «в»)</div>
                      <div
                        className={`text-sm font-bold tabular-nums mt-0.5 ${
                          activeRoute.assessment.violation_v
                            ? "text-amber-700 dark:text-amber-400"
                            : "text-emerald-700 dark:text-emerald-400"
                        }`}
                      >
                        {activeRoute.assessment.glonass_missing_days_count > 0
                          ? `${activeRoute.assessment.glonass_missing_days_count} дн.`
                          : "0 дн."}
                      </div>
                    </div>
                  </div>

                  {/* Помесячная таблица */}
                  <table className="w-full text-xs border border-[var(--border-hairline)] rounded-lg overflow-hidden">
                    <thead>
                      <tr className="bg-[var(--bg-subtle)] text-[var(--ink-muted)]">
                        <th className="text-left px-2.5 py-1.5 font-medium">Месяц</th>
                        <th className="text-right px-2.5 py-1.5 font-medium">План</th>
                        <th className="text-right px-2.5 py-1.5 font-medium">Невып.</th>
                        <th className="text-right px-2.5 py-1.5 font-medium">%</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[var(--border-hairline)] tabular-nums">
                      {[
                        {
                          label: monthLabels[0] || "Месяц 1",
                          p: activeRoute.assessment.planned_m1,
                          u: activeRoute.assessment.unfulfilled_m1,
                        },
                        {
                          label: monthLabels[1] || "Месяц 2",
                          p: activeRoute.assessment.planned_m2,
                          u: activeRoute.assessment.unfulfilled_m2,
                        },
                        {
                          label: monthLabels[2] || "Месяц 3",
                          p: activeRoute.assessment.planned_m3,
                          u: activeRoute.assessment.unfulfilled_m3,
                        },
                      ]
                        .filter((row) => row.p > 0 || row.u > 0)
                        .map((row) => {
                          const pct = row.p > 0 ? (row.u / row.p) * 100 : 0;
                          return (
                            <tr key={row.label}>
                              <td className="px-2.5 py-1.5 text-[var(--ink-secondary)]">{row.label}</td>
                              <td className="px-2.5 py-1.5 text-right">{row.p}</td>
                              <td className="px-2.5 py-1.5 text-right font-medium">{row.u}</td>
                              <td className="px-2.5 py-1.5 text-right text-[var(--ink-muted)]">
                                {fmtPct(pct)}
                              </td>
                            </tr>
                          );
                        })}
                    </tbody>
                  </table>

                  {activeRoute.assessment.glonass_missing_days_list.length > 0 && (
                    <div className="rounded-lg bg-amber-50 dark:bg-amber-950/40 border border-amber-200 dark:border-amber-900 px-3 py-2 text-xs text-amber-900 dark:text-amber-200">
                      <span className="font-semibold">Дни без передачи ГЛОНАСС:</span>{" "}
                      <span className="tabular-nums">
                        {activeRoute.assessment.glonass_missing_days_list.join(", ")} числа
                      </span>
                    </div>
                  )}

                  {activeRoute.assessment.is_borderline && (
                    <div className="rounded-lg bg-yellow-50 dark:bg-yellow-950/40 border border-yellow-200 dark:border-yellow-900 px-3 py-2 text-xs text-yellow-900 dark:text-yellow-200 flex items-start gap-2">
                      <WarningCircle size={15} className="shrink-0 mt-0.5" weight="bold" />
                      <span>
                        Пограничная зона 9–11% — рекомендуется проверить уважительные причины (ЧС/ДТП) в карточке HITL.
                      </span>
                    </div>
                  )}
                </div>
              ) : (
                <div className="rounded-lg bg-[var(--bg-subtle)] p-3 text-xs text-[var(--ink-muted)]">
                  В текущем прогоне нет данных КТУ по этому маршруту. Загрузите квартальный прогон Q2/Q3 в верхней панели.
                </div>
              )}

              {/* Остановочные пункты из Реестра */}
              <div className="space-y-2">
                <div className="flex items-center justify-between">
                  <span className="text-xs font-semibold uppercase tracking-wide text-[var(--ink-muted)] inline-flex items-center gap-1.5">
                    <MapPin size={13} weight="bold" />
                    Остановки прямого направления ({activeRoute.stops_count})
                  </span>
                  {activeRoute.stops.length > 8 && (
                    <button
                      type="button"
                      onClick={() => setShowAllStops((v) => !v)}
                      className="text-xs font-medium text-[var(--accent)] hover:underline cursor-pointer"
                    >
                      {showAllStops ? "Свернуть" : `Показать все (${activeRoute.stops.length})`}
                    </button>
                  )}
                </div>
                {activeRoute.stops.length > 0 ? (
                  <ol className="space-y-1.5 pl-1">
                    {(showAllStops ? activeRoute.stops : activeRoute.stops.slice(0, 8)).map(
                      (stop, idx) => (
                        <li key={`${idx}-${stop}`} className="flex items-start gap-2 text-xs">
                          <span className="w-5 h-5 rounded-full bg-[var(--bg-subtle)] text-[var(--ink-muted)] flex items-center justify-center text-[10px] font-semibold shrink-0 tabular-nums mt-0.5">
                            {idx + 1}
                          </span>
                          <span className="text-[var(--ink-secondary)] leading-snug">{stop}</span>
                        </li>
                      ),
                    )}
                  </ol>
                ) : (
                  <div className="text-xs text-[var(--ink-muted)]">
                    Список остановок отсутствует — обновите Реестр (.xlsx).
                  </div>
                )}
              </div>

              {activeRoute.roads_raw && (
                <div className="space-y-1">
                  <div className="text-xs font-semibold uppercase tracking-wide text-[var(--ink-muted)] inline-flex items-center gap-1.5">
                    <PathIcon size={13} weight="bold" />
                    Трассы и улицы
                  </div>
                  <p className="text-xs text-[var(--ink-muted)] leading-relaxed line-clamp-5">
                    {activeRoute.roads_raw}
                  </p>
                </div>
              )}
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
