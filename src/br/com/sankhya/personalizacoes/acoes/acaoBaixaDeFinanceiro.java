package br.com.sankhya.personalizacoes.acoes;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.sql.ResultSet;
import java.sql.SQLException;
import java.sql.Timestamp;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.time.LocalDateTime;
import java.util.ArrayList;
import java.util.Date;
import java.util.HashMap;
import java.util.Iterator;
import java.util.List;
import java.util.Map;

import org.apache.poi.openxml4j.exceptions.InvalidFormatException;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.springframework.jdbc.support.JdbcUtils;

import br.com.sankhya.extensions.actionbutton.AcaoRotinaJava;
import br.com.sankhya.extensions.actionbutton.ContextoAcao;
import br.com.sankhya.jape.EntityFacade;
import br.com.sankhya.jape.core.JapeSession;
import br.com.sankhya.jape.core.JapeSession.SessionHandle;
import br.com.sankhya.jape.dao.EntityDAO;
import br.com.sankhya.jape.dao.JdbcWrapper;
import br.com.sankhya.jape.sql.NativeSql;
import br.com.sankhya.jape.vo.DynamicVO;
import br.com.sankhya.jape.wrapper.JapeFactory;
import br.com.sankhya.jape.wrapper.JapeWrapper;
import br.com.sankhya.jape.wrapper.fluid.FluidUpdateVO;
import br.com.sankhya.modelcore.MGEModelException;
import br.com.sankhya.modelcore.auth.AuthenticationInfo;
import br.com.sankhya.modelcore.financeiro.helper.BaixaHelper;
import br.com.sankhya.modelcore.financeiro.util.DadosBaixa;
import br.com.sankhya.modelcore.helper.CaixaHelper;
import br.com.sankhya.modelcore.util.DynamicEntityNames;
import br.com.sankhya.modelcore.util.EntityFacadeFactory;

public class acaoBaixaDeFinanceiro implements AcaoRotinaJava {

	@Override
	public void doAction(ContextoAcao ctx) throws Exception {

		JdbcWrapper jdbc = null;
		NativeSql sql = null;
		ResultSet rset = null;
		SessionHandle hnd = null;

		BigDecimal codtipoper = new BigDecimal("1750");
		BigDecimal nuimport = null;
		BigDecimal codUsu = BigDecimal.ZERO;
		Timestamp dhalter = null;
		byte[] arquivo = null;
		char[] log = "".toCharArray();

		nuimport = (BigDecimal) ctx.getLinhas()[0].getCampo("NUIMPORT");

		LocalDateTime dataHoraAtual = LocalDateTime.now();
		Timestamp timestampDataHoraAtual = Timestamp.valueOf(dataHoraAtual);

		try {
			hnd = JapeSession.open();
			hnd.setFindersMaxRows(-1);
			EntityFacade entity = EntityFacadeFactory.getDWFFacade();
			jdbc = entity.getJdbcWrapper();
			jdbc.openSession();

			sql = new NativeSql(jdbc);

			arquivo = obterArquivoImportador(jdbc, nuimport);

			dhalter = obterUltimaDataAlteracao(jdbc, codtipoper);

			AuthenticationInfo usuarioLogado = AuthenticationInfo.getCurrent();
			codUsu = usuarioLogado.getUserID();

			Iterator<Row> planilha = getPlanilha(arquivo);

			List<Map<String, Object>> dadosList = new ArrayList<>();

			Row headerRow = planilha.next();
			Map<String, Integer> headerMap = new HashMap<>();
			headerRow.forEach(cell -> headerMap.put(cell.getStringCellValue().trim(), cell.getColumnIndex()));

			Map<String, Object> linhaDadosHeader = new HashMap<>(headerMap);
			linhaDadosHeader.replaceAll((k, v) -> k);
			dadosList.add(linhaDadosHeader);

			List<String> erros = new ArrayList<>();

			while (planilha.hasNext()) {
				Row row = planilha.next();
				Map<String, Object> linhaDados = new HashMap<>();

				if (isRowEmpty(row)) {
					continue;
				}

				int numeroLinha = row.getRowNum() + 1;

				Integer nroNotaIndex = headerMap.get("Nro Nota");
				if (nroNotaIndex == null) {
					erros.add(
							"Erro: O cabeçalho 'Nro Nota' não foi encontrado na planilha. Certifique-se de que o cabeçalho está correto e tente novamente.");
				} else {
					Cell cellNumNota = row.getCell(nroNotaIndex);
					if (cellNumNota == null || cellNumNota.getCellType() == Cell.CELL_TYPE_BLANK) {
						erros.add("Erro na linha " + numeroLinha
								+ ": O campo 'Nro Nota' não pode estar em branco. Verifique a planilha.");
					} else {
						try {
							switch (cellNumNota.getCellType()) {
							case Cell.CELL_TYPE_NUMERIC:
								linhaDados.put("NUMNOTA", BigDecimal.valueOf(cellNumNota.getNumericCellValue()));
								break;
							case Cell.CELL_TYPE_STRING:
								String cellValue = cellNumNota.getStringCellValue().trim();
								if (!cellValue.matches("\\d+")) {
									erros.add("Erro na linha " + numeroLinha
											+ ": Valor do campo 'Nro Nota' não é numérico.");
								} else {
									linhaDados.put("NUMNOTA", new BigDecimal(cellValue).stripTrailingZeros());
								}
								break;
							default:
								erros.add("Erro na linha " + numeroLinha + ": Tipo de dado inválido para 'Nro Nota'.");
							}
						} catch (Exception e) {
							erros.add("Erro na linha " + numeroLinha + ": " + e.getMessage());
						}
					}
				}

				Integer empresaIndex = headerMap.get("Empresa");
				if (empresaIndex == null) {
					erros.add(
							"Erro: O cabeçalho 'Empresa' não foi encontrado na planilha. Certifique-se de que o cabeçalho está correto e tente novamente.");
				} else {
					Cell cellEmpresa = row.getCell(empresaIndex);
					if (cellEmpresa == null || cellEmpresa.getCellType() == Cell.CELL_TYPE_BLANK) {
						erros.add("Erro na linha " + numeroLinha
								+ ": O campo 'Empresa' não pode estar em branco. Verifique a planilha.");
					} else {
						try {
							switch (cellEmpresa.getCellType()) {
							case Cell.CELL_TYPE_NUMERIC:
								linhaDados.put("CODEMP", BigDecimal.valueOf(cellEmpresa.getNumericCellValue()));
								break;
							case Cell.CELL_TYPE_STRING:
								String cellValue = cellEmpresa.getStringCellValue().trim();
								if (!cellValue.matches("\\d+")) {
									erros.add("Erro na linha " + numeroLinha
											+ ": Valor do campo 'Empresa' não é numérico.");
								} else {
									linhaDados.put("CODEMP", new BigDecimal(cellValue).stripTrailingZeros());
								}
								break;
							default:
								erros.add("Erro na linha " + numeroLinha + ": Tipo de dado inválido para 'Empresa'.");
							}
						} catch (Exception e) {
							erros.add("Erro na linha " + numeroLinha + ": " + e.getMessage());
						}
					}
				}

				Integer contaBancariaIndex = headerMap.get("Conta Bancária");
				if (contaBancariaIndex == null) {
					erros.add(
							"Erro: O cabeçalho 'Conta Bancária' não foi encontrado na planilha. Certifique-se de que o cabeçalho está correto e tente novamente.");
				} else {
					Cell cellContaBancaria = row.getCell(contaBancariaIndex);
					if (cellContaBancaria == null || cellContaBancaria.getCellType() == Cell.CELL_TYPE_BLANK) {
						erros.add("Erro na linha " + numeroLinha
								+ ": O campo 'Conta Bancária' não pode estar em branco. Verifique a planilha.");
					} else {
						try {
							switch (cellContaBancaria.getCellType()) {
							case Cell.CELL_TYPE_NUMERIC:
								linhaDados.put("CONTABANCARIA",
										BigDecimal.valueOf(cellContaBancaria.getNumericCellValue()));
								break;
							case Cell.CELL_TYPE_STRING:
								String cellValue = cellContaBancaria.getStringCellValue().trim();
								if (!cellValue.matches("\\d+")) {
									erros.add("Erro na linha " + numeroLinha
											+ ": Valor do campo 'Conta Bancária' não é numérico.");
								} else {
									linhaDados.put("CONTABANCARIA", new BigDecimal(cellValue));
								}
								break;
							default:
								erros.add("Erro na linha " + numeroLinha
										+ ": Tipo de dado inválido para 'Conta Bancária'.");
							}
						} catch (Exception e) {
							erros.add("Erro na linha " + numeroLinha + ": " + e.getMessage());
						}
					}
				}

				/**
				 * Validação por CNPJ da empresa
				 * Integer cpfCnpjIndex = headerMap.get("CNPJ / CPF");
				if (cpfCnpjIndex == null) {
					erros.add(
							"Erro: O cabeçalho 'CNPJ / CPF' não foi encontrado na planilha. Certifique-se de que o cabeçalho está correto e tente novamente.");
				} else {
					Cell cellCnpj = row.getCell(cpfCnpjIndex);
					if (cellCnpj == null || cellCnpj.getCellType() == Cell.CELL_TYPE_BLANK) {
						erros.add("Erro na linha " + numeroLinha
								+ ": O campo 'CNPJ / CPF' não pode estar em branco. Verifique a planilha.");
					} else {
						try {
							if (cellCnpj.getCellType() == Cell.CELL_TYPE_STRING) {
								String cnpj = cellCnpj.getStringCellValue().trim();
								cnpj = cnpj.replaceAll("[^\\d]", "");

								JapeWrapper parceiroDAO = JapeFactory.dao(DynamicEntityNames.PARCEIRO);
								DynamicVO parceiro = parceiroDAO.findOne("CGC_CPF = ?", cnpj);
								if (parceiro != null) {
									linhaDados.put("CODPARC", parceiro.asBigDecimal("CODPARC"));
								} else {
									erros.add("Erro na linha " + numeroLinha + ": Parceiro com CNPJ " + cnpj
											+ " não encontrado no sistema!");
								}
							} else {
								erros.add(
										"Erro na linha " + numeroLinha + ": Tipo de dado inválido para 'CNPJ / CPF'.");
							}
						} catch (Exception e) {
							erros.add("Erro na linha " + numeroLinha + ": " + e.getMessage());
						}
					}
				}*/

				Integer vlrDescIndex = headerMap.get("Vlr Desconto");
				if (vlrDescIndex == null) {
					erros.add(
							"Erro: O cabeçalho 'Vlr Desconto' não foi encontrado na planilha. Certifique-se de que o cabeçalho está correto e tente novamente.");
				} else {
					Cell cellVlrDesc = row.getCell(vlrDescIndex);
					if (cellVlrDesc == null || cellVlrDesc.getCellType() == Cell.CELL_TYPE_BLANK) {
						erros.add("Erro na linha " + numeroLinha
								+ ": O campo 'Vlr Desconto' não pode estar em branco. Verifique a planilha.");
					} else {
						try {
							switch (cellVlrDesc.getCellType()) {
							case Cell.CELL_TYPE_NUMERIC:
								linhaDados.put("VLRDESC", cellVlrDesc.getNumericCellValue());
								break;
							case Cell.CELL_TYPE_STRING:
								String vlrDescValue = cellVlrDesc.getStringCellValue().trim();
								if (!vlrDescValue.matches("\\d+(\\.\\d+)?")) { // Verifica se é um valor numérico
									erros.add("Erro na linha " + numeroLinha
											+ ": Valor do campo 'Vlr Desconto' não é numérico.");
								} else {
									linhaDados.put("VLRDESC", Double.parseDouble(vlrDescValue));
								}
								break;
							default:
								erros.add("Erro na linha " + numeroLinha
										+ ": Tipo de dado inválido para 'Vlr Desconto'.");
							}
						} catch (Exception e) {
							erros.add("Erro na linha " + numeroLinha + ": " + e.getMessage());
						}
					}
				}

				Integer vlrFunruralIndex = headerMap.get("Vlr. Funrural");
				if (vlrFunruralIndex == null) {
					erros.add(
							"Erro: O cabeçalho 'Vlr. Funrural' não foi encontrado na planilha. Certifique-se de que o cabeçalho está correto e tente novamente.");
				} else {
					Cell cellVlrFunrural = row.getCell(vlrFunruralIndex);
					if (cellVlrFunrural == null || cellVlrFunrural.getCellType() == Cell.CELL_TYPE_BLANK) {
						erros.add("Erro na linha " + numeroLinha
								+ ": O campo 'Vlr. Funrural' não pode estar em branco. Verifique a planilha.");
					} else {
						try {
							switch (cellVlrFunrural.getCellType()) {
							case Cell.CELL_TYPE_NUMERIC:
								linhaDados.put("VLRFUNRURAL", cellVlrFunrural.getNumericCellValue());
								break;
							case Cell.CELL_TYPE_STRING:
								String vlrFunruralValue = cellVlrFunrural.getStringCellValue().trim();
								if (!vlrFunruralValue.matches("\\d+(\\.\\d+)?")) { // Verifica se é um valor numérico
									erros.add("Erro na linha " + numeroLinha
											+ ": Valor do campo 'Vlr. Funrural' não é numérico.");
								} else {
									linhaDados.put("VLRFUNRURAL", Double.parseDouble(vlrFunruralValue));
								}
								break;
							default:
								erros.add("Erro na linha " + numeroLinha
										+ ": Tipo de dado inválido para 'Vlr. Funrural'.");
							}
						} catch (Exception e) {
							erros.add("Erro na linha " + numeroLinha + ": " + e.getMessage());
						}
					}
				}
				
				Integer dataBaixaIndex = headerMap.get("Data Baixa");
				if (dataBaixaIndex == null) {
				    erros.add("Erro: O cabeçalho 'Data Baixa' não foi encontrado na planilha. Certifique-se de que o cabeçalho está correto e tente novamente.");
				} else {
				    Cell cellDataBaixa = row.getCell(dataBaixaIndex);
				    if (cellDataBaixa == null || cellDataBaixa.getCellType() == Cell.CELL_TYPE_BLANK) {
				        erros.add("Erro na linha " + numeroLinha + ": O campo 'Data Baixa' não pode estar em branco. Verifique a planilha.");
				    } else {
				        try {
				            Timestamp timestamp;
				            
				            if (cellDataBaixa.getCellType() == Cell.CELL_TYPE_NUMERIC && DateUtil.isCellDateFormatted(cellDataBaixa)) {
				                Date date = cellDataBaixa.getDateCellValue();
				                timestamp = new Timestamp(date.getTime());
				            } else if (cellDataBaixa.getCellType() == Cell.CELL_TYPE_STRING) {
				                String dataBaixaStr = cellDataBaixa.getStringCellValue().trim();
				                SimpleDateFormat sdfInput = new SimpleDateFormat("dd/MM/yyyy");
				                Date date = sdfInput.parse(dataBaixaStr);
				                timestamp = new Timestamp(date.getTime());
				            } else {
				                erros.add("Erro na linha " + numeroLinha + ": Tipo de dado inválido para 'Data Baixa'.");
				                return;
				            }
				            
				            linhaDados.put("DATA_BAIXA", timestamp);
				        } catch (Exception e) {
				            erros.add("Erro na linha " + numeroLinha + ": " + e.getMessage());
				        }
				    }
				}

				if (erros.isEmpty()) {
					dadosList.add(linhaDados);
				}
			}

			if (!erros.isEmpty()) {
				for (String erro : erros) {
					ctx.mostraErro(erro);
				}
			}

			// StringBuilder logBuilder = new StringBuilder();

			JapeWrapper logDao = JapeFactory.dao("AD_LOGDADOSIMPORTADOS");
			JapeWrapper financeiroDao = JapeFactory.dao(DynamicEntityNames.FINANCEIRO);

			for (Map<String, Object> dados : dadosList) {
				BigDecimal numnota = dados.get("NUMNOTA") != null
						? ((BigDecimal) dados.get("NUMNOTA")).setScale(0, RoundingMode.DOWN)
						: null;
				//BigDecimal codparc = dados.get("CODPARC") != null
						//? ((BigDecimal) dados.get("CODPARC")).setScale(0, RoundingMode.DOWN)
						//: null;
				BigDecimal codemp = dados.get("CODEMP") != null
						? ((BigDecimal) dados.get("CODEMP")).setScale(0, RoundingMode.DOWN)
						: null;
				BigDecimal contabancaria = dados.get("CONTABANCARIA") != null
						? ((BigDecimal) dados.get("CONTABANCARIA")).setScale(0, RoundingMode.DOWN)
						: null;
				Double vlrFunrural = (Double) dados.get("VLRFUNRURAL");
				Double vlrDesconto = (Double) dados.get("VLRDESC");
				Timestamp dtBaixa = (Timestamp) dados.get("DATA_BAIXA");

				if (numnota != null && codemp != null && vlrFunrural != null
						&& vlrDesconto != null) {

					DynamicVO finVO = financeiroDao.findOne(" NUMNOTA = ? AND CODEMP = ? AND RECDESP ='1'", numnota,
							codemp);
					
					if (finVO == null) {
						ctx.mostraErro("Financeiro com o Numero de Nota: " + numnota + "\n Empresa: " + codemp
								+ " não encontrado, verifique a planilha de importação e tente novamente");
						return;
					}

					BigDecimal vlrFunruralBD = dados.get("VLRFUNRURAL") != null 
					    ? BigDecimal.valueOf((Double) dados.get("VLRFUNRURAL")).stripTrailingZeros()
					    : BigDecimal.ZERO;

					BigDecimal vlrDescontoBD = dados.get("VLRDESC") != null 
					    ? BigDecimal.valueOf((Double) dados.get("VLRDESC")).stripTrailingZeros()
					    : BigDecimal.ZERO;

					FluidUpdateVO updateFin = financeiroDao.prepareToUpdateByPK(finVO.asBigDecimal("NUFIN"))
					    .set("DTALTER", new Timestamp(System.currentTimeMillis()));

					updateFin.set("AD_BAIXAIMPORTADA", "S")
					.update();
					
					try {
						BaixaHelper baixaHelper = new BaixaHelper(finVO.asBigDecimal("NUFIN"), codUsu);
						baixaHelper.setImprimirComprovanteCartao(false);

						if (finVO.asTimestamp("DHBAIXA") != null) {
							ctx.mostraErro(
									"O lançamento financeiro já foi baixado no sistema com os seguintes detalhes:"
											+ "<br><strong>Nota Fiscal:</strong> " + numnota
											+ "<br><strong>Empresa:</strong> " + codemp
											+ "<br>Por favor, verifique a planilha de importação e tente novamente.");
							return;
						}

						DadosBaixa dadosBaixa = new DadosBaixa(dtBaixa);

						dadosBaixa = baixaHelper.montaDadosBaixa(dtBaixa, false);

						dadosBaixa.getDadosAdicionais().setCodEmpresa(codemp);
						dadosBaixa.getDadosBancarios().setCodConta(contabancaria);
						dadosBaixa.getDadosAdicionais().setCodTipoOperacao(codtipoper);
						dadosBaixa.getDadosBancarios().setCodLancamento(BigDecimal.valueOf(1));
						dadosBaixa.getDadosBancarios().setNumDocumento(finVO.asBigDecimal("NUMNOTA"));
						dadosBaixa.getImpostos().setInssRetido(true);
						//dadosBaixa.getValoresBaixa().setVlrDesconto(vlrDesconto);
						//dadosBaixa.getImpostos().setVlrInss(vlrFunrural);
						dadosBaixa.getValoresBaixa()
								.setVlrTotal(BaixaHelper.calculaValorBaixa(dadosBaixa, finVO.asDouble("VLRDESDOB"),
										dadosBaixa.getImpostos().getOutrosImpostos(), finVO.asInt("CODMOEDA")));

						baixaHelper.baixar(dadosBaixa);

						DynamicVO finBaixadoVO = financeiroDao.findOne("NUFIN = ?", finVO.asBigDecimal("NUFIN"));

						if (finBaixadoVO.asTimestamp("DHBAIXA") == null) {
							ctx.mostraErro("Erro ao baixar financeiro com o Numero de Nota: " + numnota + "\n Empresa: "
									+ "\n verifique a planilha de importação e tente novamente");
						return;
						}

						DynamicVO newLog = logDao.create()
								.set("NUMNOTA", numnota)
								.set("CODEMP", codemp)
								.set("CODPARC", finVO.asBigDecimal("CODPARC"))						
								.set("NUMIMPORT", nuimport).save();
					} catch (Exception e) {
						ctx.mostraErro(e.getMessage());
					}
				}
			}

			ctx.setMensagemRetorno("Planilha importada com sucesso, verifique o log de importação");

		} catch (Exception e) {
			MGEModelException.throwMe(e);
		} finally {
			JdbcUtils.closeResultSet(rset);
			NativeSql.releaseResources(sql);
			JdbcWrapper.closeSession(jdbc);
			JapeSession.close(hnd);
		}
	}

	private byte[] getBytesFile(ResultSet rs, String colName) throws Exception {
		int length;
		InputStream in = rs.getBinaryStream(colName);
		ByteArrayOutputStream baos = new ByteArrayOutputStream();
		StringBuffer buf = new StringBuffer();
		byte[] b = new byte[2048];
		boolean hasFileInfo = false;
		boolean writeDirectly = false;
		int offset = 0;
		while ((length = in.read(b)) > 0) {
			if (writeDirectly) {
				baos.write(b, 0, length);
				continue;
			}
			offset = buf.length();
			buf.append(new String(b));
			if (!hasFileInfo && "__start_fileinformation__".equals(buf.substring(0, 25))) {
				hasFileInfo = true;
			}
			if (hasFileInfo) {
				int i = buf.indexOf("__end_fileinformation__");
				if (i <= -1)
					continue;
				i += 23;
				baos.write(b, i, length - (i -= offset));
				writeDirectly = true;
				continue;
			}
			baos.write(b, 0, length);
			writeDirectly = true;
		}
		baos.flush();
		in.close();
		return baos.toByteArray();
	}

	public Iterator<Row> getPlanilha(byte[] file) throws Exception {
		Iterator<Row> rowIterator = null;
		try {
			ByteArrayInputStream is = new ByteArrayInputStream(file);

			Workbook myWorkBook = WorkbookFactory.create(is);

			Sheet mySheet = myWorkBook.getSheetAt(0);

			rowIterator = mySheet.iterator();
		} catch (IOException | InvalidFormatException e) {
			e.printStackTrace();
		}

		return rowIterator;
	}

	public static Timestamp formatToTimestamp(String dateString) throws ParseException {
		SimpleDateFormat dateFormat = new SimpleDateFormat("yyyy-MM-dd");
		java.util.Date parsedDate = dateFormat.parse(dateString);
		return new Timestamp(parsedDate.getTime());
	}

	private byte[] obterArquivoImportador(JdbcWrapper jdbc, BigDecimal nuimport) throws SQLException {
		NativeSql sql = new NativeSql(jdbc);
		sql.appendSql("SELECT ARQUIVO FROM SANKHYA.AD_IMPORTADOR WHERE NUIMPORT = :NUIMPORT");
		sql.setNamedParameter("NUIMPORT", nuimport);

		ResultSet rset = null;
		try {
			rset = sql.executeQuery();
		} catch (Exception e) {
			// TODO Auto-generated catch block
			e.printStackTrace();
		}
		if (rset.next()) {
			try {
				return getBytesFile(rset, "ARQUIVO");
			} catch (Exception e) {
				// TODO Auto-generated catch block
				e.printStackTrace();
			}
		}
		return null;
	}

	private Timestamp obterUltimaDataAlteracao(JdbcWrapper jdbc, BigDecimal codtipoper) throws SQLException {
		NativeSql sql = new NativeSql(jdbc);
		sql.appendSql("SELECT MAX(DHALTER) AS DHALTER FROM SANKHYA.TGFTOP WHERE CODTIPOPER = :CODTIPOPER");
		sql.setNamedParameter("CODTIPOPER", codtipoper);

		ResultSet rset = null;
		try {
			rset = sql.executeQuery();
		} catch (Exception e) {
			// TODO Auto-generated catch block
			e.printStackTrace();
		}
		if (rset.next()) {
			return rset.getTimestamp("DHALTER");
		}
		return null;
	}

	private boolean isRowEmpty(Row row) {
		if (row == null) {
			return true;
		}

		for (int cellNum = 0; cellNum < row.getLastCellNum(); cellNum++) {
			Cell cell = row.getCell(cellNum);
			if (cell != null && cell.getCellType() != Cell.CELL_TYPE_BLANK) {
				if (cell.getCellType() == Cell.CELL_TYPE_STRING && !cell.getStringCellValue().trim().isEmpty()) {
					return false;
				}
				if (cell.getCellType() == Cell.CELL_TYPE_NUMERIC) {
					return false;
				}
			}
		}
		return true;
	}
}
