package com.example.model;


import lombok.AllArgsConstructor;
import lombok.Data;
import lombok.NoArgsConstructor;

import java.math.BigDecimal;
import java.time.LocalDate;
import cn.hutool.core.annotation.Alias;


/**
 * 达尔交期数据属性，对应 Excel 采购未交明细列。
 */
@Data
@NoArgsConstructor
@AllArgsConstructor
public class DaerOrder {

    @Alias("採購購單號")
    private String orderNo;

    @Alias("廠商簡稱")
    private String unitName;

    @Alias("品名規格")
    private String materialNo;

    @Alias("未進數量")
    private BigDecimal unfinishedQuantity;
    
    @Alias("单位")
    protected String unit;

    @Alias("預進日期")
    private LocalDate expectedArrivalDate;
    
    @Alias("工厂")
    protected String factory;

    @Alias("更新达尔交期回复")
    private LocalDate deliveryDateReply;
    
    @Alias("最新交期")
    protected LocalDate latestDeliveryDate;

    @Alias("备注")
    protected String remarks;

    @Alias("已進數量")
    private BigDecimal completedQuantity;

    @Alias("數量")
    private BigDecimal orderQuantity;

    @Alias("單價")
    private BigDecimal orderTaxIncludedUnitPrice;

    @Alias("未進金額")
    private BigDecimal unfinishedAmount;

    @Alias("分錄備註")
    private String customer;

}