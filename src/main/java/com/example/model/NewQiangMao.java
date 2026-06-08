package com.example.model;



import lombok.AllArgsConstructor;
import lombok.Data;
import lombok.NoArgsConstructor;

import java.math.BigDecimal;
import java.time.LocalDate;

import cn.hutool.core.annotation.Alias;


/**
 * 强茂交期数据属性，对应 Excel 采购未交明细列。
 */
@Data
@NoArgsConstructor
@AllArgsConstructor
public class NewQiangMao extends BaseOrder {

 
    @Alias("客户订单号")
    private String orderNo;

    @Alias("强茂料号")
    private String materialNo;

    @Alias("数量")
    private BigDecimal unfinishedQuantity;

    @Alias("订单日期")
    private LocalDate expectedArrivalDate;

    @Alias("未税单价")
    private BigDecimal orderTaxIncludedUnitPrice;

    @Alias("含税金额")
    private BigDecimal unfinishedAmount;

}